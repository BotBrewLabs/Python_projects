import requests
import sys
import os
import re
from typing import List, Dict, Optional

# Optional Excel support
try:
    from openpyxl import Workbook  # type: ignore
except Exception:  # pragma: no cover
    Workbook = None  # type: ignore


def extract_domain(messy_line: str) -> Optional[str]:
    """Extract a clean URL stem (scheme + host) from a messy configuration line.

    Supports inputs such as:
      - "Ltm::Virtual Server: HA_BB/example.gov_443"
      - "Ltm::Pool: HA_BB/example.gov_80"
      - "Ltm::Pool Member: HA_BB/host123:80"
      - Already-clean URLs like "https://example.gov/path"

    Returns a URL stem like "https://example.gov" or "http://example.gov",
    or None if no valid domain could be found.
    """
    text = messy_line.strip()

    # Primary pattern: after HA_BB/, capture a domain-like token, and optional port separated by '_' or ':'
    # Examples matched:
    #   HA_BB/example.gov_443  -> domain=example.gov, port=443
    #   HA_BB/example.gov_80   -> domain=example.gov, port=80
    #   HA_BB/host:80          -> domain=host, port=80 (will be ignored if domain lacks a dot)
    m = re.search(r"HA_BB/([A-Za-z0-9.-]+)(?:[_:](\d+))?", text)
    if m:
        domain = m.group(1)
        port = m.group(2)
        if "." in domain:
            # Decide protocol. Default to https if port unknown.
            if port == "80":
                protocol = "http://"
            else:
                protocol = "https://"
            return f"{protocol}{domain}"

    # Fallback: try to find a standard URL and strip to scheme://netloc
    m = re.search(r"(https?://[A-Za-z0-9.-]+)(?:/[\S]*)?", text)
    if m:
        return m.group(1)

    return None


essential_health_paths: List[str] = [
    "/alive.html",
    "/alive1.html",
    "/alive2.html",
]


def verify_urls(url_lines: List[str]) -> List[Dict[str, str]]:
    """Verify each input line by extracting a URL stem and probing health endpoints.

    Returns a list of result dicts with keys:
      - URL_Stem (original line)
      - Cleaned_URL_Stem (derived stem)
      - Health_Check_URL (tested URL)
      - Status (PASS/FAIL/SKIPPED)
      - Details (error/status code or reason)
    """
    results: List[Dict[str, str]] = []

    for line in url_lines:
        original = line
        stem = extract_domain(line)

        if not stem:
            results.append({
                "URL_Stem": original,
                "Cleaned_URL_Stem": "N/A",
                "Health_Check_URL": "N/A",
                "Status": "SKIPPED",
                "Details": "Could not extract valid URL stem from input",
            })
            continue

        passed_for_this_stem = False
        last_fail_for_this_stem: Optional[Dict[str, str]] = None

        for suffix in essential_health_paths:
            url = f"{stem}{suffix}"
            try:
                resp = requests.get(url, timeout=5)
                if resp.status_code == 200:
                    results.append({
                        "URL_Stem": original,
                        "Cleaned_URL_Stem": stem,
                        "Health_Check_URL": url,
                        "Status": "PASS",
                        "Details": "",
                    })
                    passed_for_this_stem = True
                    break
                else:
                    last_fail_for_this_stem = {
                        "URL_Stem": original,
                        "Cleaned_URL_Stem": stem,
                        "Health_Check_URL": url,
                        "Status": "FAIL",
                        "Details": f"Status Code: {resp.status_code}",
                    }
            except requests.exceptions.RequestException as e:
                last_fail_for_this_stem = {
                    "URL_Stem": original,
                    "Cleaned_URL_Stem": stem,
                    "Health_Check_URL": url,
                    "Status": "FAIL",
                    "Details": f"Error: {e}",
                }

        if not passed_for_this_stem and last_fail_for_this_stem is not None:
            # Record the last failure attempt for this stem
            results.append(last_fail_for_this_stem)

    # Ensure one row per original line, preferring PASS
    final_by_original: Dict[str, Dict[str, str]] = {}
    for r in results:
        key = r["URL_Stem"]
        if key not in final_by_original:
            final_by_original[key] = r
        else:
            if final_by_original[key]["Status"] != "PASS" and r["Status"] == "PASS":
                final_by_original[key] = r
            elif final_by_original[key]["Status"] == "FAIL" and r["Status"] == "FAIL":
                # Replace with latest fail
                final_by_original[key] = r

    return list(final_by_original.values())


def write_to_excel(data: List[Dict[str, str]], filename: str = "url_verification_results.xlsx") -> None:
    if Workbook is None:
        print("openpyxl is not installed. Skipping Excel output.")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "URL Verification Results"

    headers = ["Original Input", "Cleaned URL Stem", "Health Check URL", "Status", "Details"]
    ws.append(headers)

    for row in data:
        ws.append([
            row.get("URL_Stem", "N/A"),
            row.get("Cleaned_URL_Stem", "N/A"),
            row.get("Health_Check_URL", "N/A"),
            row.get("Status", "N/A"),
            row.get("Details", "N/A"),
        ])

    wb.save(filename)
    print(f"Results saved to {filename}")


def main(argv: List[str]) -> int:
    if len(argv) < 2:
        print("Usage: python url_verifier.py <application_list_url_or_file_path> [output_excel_filename]")
        return 1

    input_path = argv[1]
    output_excel_filename = argv[2] if len(argv) > 2 else None

    # Load input lines either from URL or local file
    url_lines: List[str] = []
    if input_path.startswith("http://") or input_path.startswith("https://"):
        try:
            resp = requests.get(input_path, timeout=10)
            resp.raise_for_status()
            url_lines = [ln.strip() for ln in resp.text.splitlines() if ln.strip()]
        except requests.exceptions.RequestException as e:
            print(f"Error fetching application list: {e}")
            return 1
    else:
        if not os.path.exists(input_path):
            print(f"Error: File not found at {input_path}")
            return 1
        with open(input_path, "r", encoding="utf-8") as f:
            url_lines = [ln.strip() for ln in f.readlines() if ln.strip()]

    results = verify_urls(url_lines)

    if output_excel_filename:
        write_to_excel(results, output_excel_filename)
    else:
        for r in results:
            status = r.get('Status', 'N/A')
            hc_url = r.get('Health_Check_URL', 'N/A')
            orig = r.get('URL_Stem', 'N/A')
            cleaned = r.get('Cleaned_URL_Stem', 'N/A')
            details = r.get('Details', '')
            print(f"[{status}] {hc_url} (Original: {orig}) (Cleaned: {cleaned}) ({details})")

    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))