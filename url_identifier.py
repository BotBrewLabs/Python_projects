import sys
import os
import re
import csv
from typing import List, Dict, Optional

import requests

# Optional Excel support
try:
    from openpyxl import Workbook  # type: ignore
except Exception:
    Workbook = None  # type: ignore


def extract_domain(messy_line: str) -> Optional[str]:
    text = messy_line.strip()

    m = re.search(r"HA_BB/([A-Za-z0-9.-]+)(?:[_:](\d+))?", text)
    if m:
        domain = m.group(1)
        port = m.group(2)
        if "." in domain:
            if port == "80":
                protocol = "http://"
            else:
                protocol = "https://"
            return f"{protocol}{domain}"

    m = re.search(r"(https?://[A-Za-z0-9.-]+)(?:/[\S]*)?", text)
    if m:
        return m.group(1)

    return None


def verify_urls(url_lines: List[str]) -> List[Dict[str, str]]:
    results: List[Dict[str, str]] = []
    health_paths = ["/alive.html", "/alive1.html", "/alive2.html"]

    for line in url_lines:
        original_line = line
        cleaned_stem = extract_domain(original_line)

        if not cleaned_stem:
            results.append({
                "URL_Stem": original_line,
                "Cleaned_URL_Stem": "N/A",
                "Health_Check_URL": "N/A",
                "Status": "SKIPPED",
                "Details": "Could not extract valid URL stem from input",
            })
            continue

        last_fail: Optional[Dict[str, str]] = None
        for suffix in health_paths:
            url = f"{cleaned_stem}{suffix}"
            try:
                resp = requests.get(url, timeout=5)
                if resp.status_code == 200:
                    results.append({
                        "URL_Stem": original_line,
                        "Cleaned_URL_Stem": cleaned_stem,
                        "Health_Check_URL": url,
                        "Status": "PASS",
                        "Details": "",
                    })
                    break
                else:
                    last_fail = {
                        "URL_Stem": original_line,
                        "Cleaned_URL_Stem": cleaned_stem,
                        "Health_Check_URL": url,
                        "Status": "FAIL",
                        "Details": f"Status Code: {resp.status_code}",
                    }
            except requests.exceptions.RequestException as e:
                last_fail = {
                    "URL_Stem": original_line,
                    "Cleaned_URL_Stem": cleaned_stem,
                    "Health_Check_URL": url,
                    "Status": "FAIL",
                    "Details": f"Error: {e}",
                }
        else:
            if last_fail is not None:
                results.append(last_fail)

    # One entry per original line, prefer PASS
    final: Dict[str, Dict[str, str]] = {}
    for r in results:
        key = r["URL_Stem"]
        if key not in final or (final[key]["Status"] != "PASS" and r["Status"] == "PASS"):
            final[key] = r
        elif final[key]["Status"] == "FAIL" and r["Status"] == "FAIL":
            final[key] = r  # latest fail

    return list(final.values())


def write_output(data: List[Dict[str, str]], output_path: str) -> None:
    if output_path.lower().endswith(".csv"):
        headers = ["Original Input", "Cleaned URL Stem", "Health Check URL", "Status", "Details"]
        with open(output_path, "w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(headers)
            for row in data:
                w.writerow([
                    row.get("URL_Stem", "N/A"),
                    row.get("Cleaned_URL_Stem", "N/A"),
                    row.get("Health_Check_URL", "N/A"),
                    row.get("Status", "N/A"),
                    row.get("Details", "N/A"),
                ])
        print(f"Results saved to {output_path}")
        return

    # Default to Excel if available
    if Workbook is not None:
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
        wb.save(output_path)
        print(f"Results saved to {output_path}")
    else:
        # Fallback to CSV if Excel not available
        csv_fallback = os.path.splitext(output_path)[0] + ".csv"
        write_output(data, csv_fallback)


def main(argv: List[str]) -> int:
    if len(argv) < 2:
        print("Usage: python url_identifier.py <application_list_url_or_file_path> [output_filename.csv|.xlsx]")
        return 1

    input_path = argv[1]
    output_path = argv[2] if len(argv) > 2 else None

    print(f"Input path: {input_path}")
    print(f"Output Excel filename: {output_path}")

    # Load entries from URL or file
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
        print(f"Checking if file exists: {input_path}")
        if not os.path.exists(input_path):
            print(f"Error: File not found at {input_path}")
            return 1
        with open(input_path, "r", encoding="utf-8") as f:
            content = f.read()
        url_lines = [ln.strip() for ln in content.splitlines() if ln.strip()]

    print(f"Extracted {len(url_lines)} URL Stems from local file.")

    results = verify_urls(url_lines)

    if output_path:
        write_output(results, output_path)
    else:
        for r in results:
            print(f"[{r.get('Status')}] {r.get('Health_Check_URL')} (Original: {r.get('URL_Stem')}) (Cleaned: {r.get('Cleaned_URL_Stem')}) ({r.get('Details')})")

    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))