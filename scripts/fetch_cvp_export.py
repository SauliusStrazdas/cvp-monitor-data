"""Daily download of the public CVP IS contract export (catering, Kaunas).

Writes sutartys_YYYY-MM-DD.csv (Lithuanian date) and sutartys_latest.csv
into the folder given as the first argument. Fails (exit code 1) and
writes nothing if the download is not a valid CVP contract CSV.
"""
import sys
import time
import json
import urllib.request
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

EXPORT_URL = (
    "https://eviesiejipirkimai.lt/index.php?option=com_vptpublic&task=export"
    "&Itemid=109&filter_show=1&filter_limit=10&vpt_unite=&filter_tender="
    "&filter_number=&filter_proctype=2&filter_dok_id=&filter_authority=Kauno"
    "&filter_jarcode=&filter_purchaseCode=&filter_cpv=55&filter_valuefrom="
    "&filter_valueto=&filter_contractdate_from=&filter_contractdate_to="
    "&filter_expirationdate_from=&filter_expirationdate_to=&filter_supplier="
    "&filter_supplier_jarcode=&filter_agreement_type="
)
HEADER_MARK = "Sutarties unikalus ID"
MIN_ROWS = 100
ATTEMPTS = 3
TIMEOUT_S = 900


def download() -> bytes:
    last = None
    for attempt in range(1, ATTEMPTS + 1):
        try:
            req = urllib.request.Request(EXPORT_URL, headers={
                "User-Agent": "Mozilla/5.0 (cvp-monitor-data GitHub Actions)",
                "Accept": "text/csv,*/*",
            })
            started = time.time()
            with urllib.request.urlopen(req, timeout=TIMEOUT_S) as resp:
                data = resp.read()
            print(f"Attempt {attempt}: HTTP {resp.status}, {len(data)} bytes, {time.time() - started:.0f} s")
            return data
        except Exception as exc:  # network errors, timeouts
            last = exc
            print(f"Attempt {attempt} failed: {exc}")
            if attempt < ATTEMPTS:
                time.sleep(60 * attempt)
    raise RuntimeError(f"CVP IS export failed after {ATTEMPTS} attempts: {last}")


def decode(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp1257"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    raise RuntimeError("CVP IS export is neither UTF-8 nor Windows-1257 text")


def main() -> int:
    out_dir = Path(sys.argv[1] if len(sys.argv) > 1 else "out")
    text = decode(download())
    lines = text.splitlines()
    header_index = next((i for i, line in enumerate(lines) if HEADER_MARK in line), -1)
    if header_index < 0:
        print("ERROR: CSV header not found. First 300 chars:\n" + text[:300])
        return 1
    data_rows = [l for l in lines[header_index + 1:] if l.strip()]
    if len(data_rows) < MIN_ROWS:
        print(f"ERROR: only {len(data_rows)} data rows (expected at least {MIN_ROWS})")
        return 1
    today = datetime.now(ZoneInfo("Europe/Vilnius")).date().isoformat()
    out_dir.mkdir(parents=True, exist_ok=True)
    payload = text.encode("utf-8")
    (out_dir / f"sutartys_{today}.csv").write_bytes(payload)
    (out_dir / "sutartys_latest.csv").write_bytes(payload)
    status = {
        "date": today,
        "file": f"sutartys_{today}.csv",
        "dataRows": len(data_rows),
        "bytes": len(payload),
        "fetchedAt": datetime.now(ZoneInfo("Europe/Vilnius")).isoformat(timespec="seconds"),
    }
    (out_dir / "status.json").write_text(json.dumps(status, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(status, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
