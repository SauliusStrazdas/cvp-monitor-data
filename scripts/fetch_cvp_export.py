"""Daily download of CVP IS catering contracts for the monitored institutions.

For every legal entity code in config/target_scope.csv (the same 57
institutions as the Excel sheet REGISTRACIJA) the public CVP IS export
is requested separately (filter_jarcode, BVPZ 55, filter_proctype=2).
A single export of all Kaunas contracts times out on the CVP IS side
(HTTP 504 after 300 s), one institution takes about 2 seconds.

Writes sutartys_YYYY-MM-DD.csv (Lithuanian date), sutartys_latest.csv and
status.json into the folder given as the first argument. If any
institution cannot be downloaded after retries, nothing is written and
the script exits with code 1, so incomplete data never reaches Excel.
"""
import csv
import io
import json
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

BASE_URL = "https://eviesiejipirkimai.lt/index.php"
BASE_PARAMS = {
    "option": "com_vptpublic", "task": "export", "Itemid": "109",
    "filter_show": "1", "filter_limit": "10", "vpt_unite": "", "filter_tender": "",
    "filter_number": "", "filter_proctype": "2", "filter_dok_id": "",
    "filter_authority": "", "filter_jarcode": "", "filter_purchaseCode": "",
    "filter_cpv": "55", "filter_valuefrom": "", "filter_valueto": "",
    "filter_contractdate_from": "", "filter_contractdate_to": "",
    "filter_expirationdate_from": "", "filter_expirationdate_to": "",
    "filter_supplier": "", "filter_supplier_jarcode": "", "filter_agreement_type": "",
}
SCOPE_FILE = Path(__file__).resolve().parent.parent / "config" / "target_scope.csv"
HEADER_MARK = "Sutarties unikalus ID"
ATTEMPTS = 4
TIMEOUT_S = 120
PAUSE_S = 1.0
VILNIUS = ZoneInfo("Europe/Vilnius")


def load_codes() -> list:
    with open(SCOPE_FILE, encoding="utf-8-sig", newline="") as f:
        codes = [row["Juridinis_kodas"].strip() for row in csv.DictReader(f)]
    codes = [c for c in codes if c.isdigit()]
    if not codes:
        raise RuntimeError(f"No legal entity codes in {SCOPE_FILE}")
    return list(dict.fromkeys(codes))


def fetch_text(code: str) -> str:
    params = dict(BASE_PARAMS, filter_jarcode=code)
    url = BASE_URL + "?" + urllib.parse.urlencode(params)
    last = None
    for attempt in range(1, ATTEMPTS + 1):
        try:
            req = urllib.request.Request(url, headers={
                "User-Agent": "Mozilla/5.0 (cvp-monitor-data GitHub Actions)",
                "Accept": "text/csv,*/*",
            })
            with urllib.request.urlopen(req, timeout=TIMEOUT_S) as resp:
                data = resp.read()
            for enc in ("utf-8-sig", "cp1257"):
                try:
                    text = data.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
            else:
                raise RuntimeError("response is neither UTF-8 nor Windows-1257")
            if HEADER_MARK not in text:
                raise RuntimeError("CSV header not found: " + text[:200].replace("\n", " "))
            return text
        except Exception as exc:
            last = exc
            print(f"  {code}: attempt {attempt} failed: {exc}")
            if attempt < ATTEMPTS:
                time.sleep(10 * attempt)
    raise RuntimeError(f"{code}: failed after {ATTEMPTS} attempts: {last}")


def parse(text: str):
    start = text.index(HEADER_MARK)
    start = text.rfind("\n", 0, start) + 1  # beginning of the header line (drops PHP notices)
    rows = list(csv.reader(io.StringIO(text[start:]), delimiter=";"))
    rows = [r for r in rows if any(cell.strip() for cell in r)]
    return rows[0], rows[1:]


def main() -> int:
    out_dir = Path(sys.argv[1] if len(sys.argv) > 1 else "out")
    codes = load_codes()
    print(f"Institutions to fetch: {len(codes)}")
    header = None
    rows_by_id = {}
    per_code = {}
    failures = []
    for code in codes:
        try:
            h, rows = parse(fetch_text(code))
        except Exception as exc:
            failures.append(str(exc))
            print(f"FAILED {exc}")
            continue
        if header is None:
            header = h
        elif [c.strip() for c in h] != [c.strip() for c in header]:
            failures.append(f"{code}: different CSV header {h}")
            continue
        per_code[code] = len(rows)
        for r in rows:
            if r and r[0].strip():
                rows_by_id[r[0].strip()] = r
        print(f"  {code}: {len(rows)} contracts")
        time.sleep(PAUSE_S)
    if failures:
        print("ERROR: not all institutions were downloaded, nothing written:")
        for f in failures:
            print("  " + f)
        return 1
    if header is None or not rows_by_id:
        print("ERROR: no contracts downloaded")
        return 1
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";", lineterminator="\n")
    writer.writerow(header)
    writer.writerows(rows_by_id.values())
    payload = buf.getvalue().encode("utf-8")
    today = datetime.now(VILNIUS).date().isoformat()
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f"sutartys_{today}.csv").write_bytes(payload)
    (out_dir / "sutartys_latest.csv").write_bytes(payload)
    status = {
        "date": today,
        "file": f"sutartys_{today}.csv",
        "institutions": len(codes),
        "institutionsWithContracts": sum(1 for n in per_code.values() if n),
        "contracts": len(rows_by_id),
        "bytes": len(payload),
        "fetchedAt": datetime.now(VILNIUS).isoformat(timespec="seconds"),
    }
    (out_dir / "status.json").write_text(json.dumps(status, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(status, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
