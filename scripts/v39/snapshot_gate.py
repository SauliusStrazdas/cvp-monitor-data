"""Offline gate: verifies evidence packages, never attests source authenticity or publishes."""
import hashlib, json, re, csv, io
from datetime import date
from pathlib import Path
from upstream.verified_snapshot import BASE, REQUIRED, ID, ORG, EDIT, parse, validate_snapshot
def sha(data): return hashlib.sha256(data).hexdigest()
def fail(msg): raise ValueError(msg)
def verify_capture(root, codes, today, baseline=None):
    root=Path(root)
    if len(codes)!=57 or len(set(codes))!=57 or any(not re.fullmatch(r"[0-9]{9}",c) for c in codes): fail("scope: exactly 57 codes")
    m=json.loads((root/"capture.json").read_text(encoding="utf-8"))
    if m.get("schemaVersion")!=1 or m.get("source")!=BASE or m.get("captureDate")!=today or m.get("mode")!="TEST":
        fail("only explicit synthetic TEST captures accepted; source/date/schema mismatch")
    date.fromisoformat(today)
    entries=m.get("entries",[])
    if len(entries)!=57 or {e.get("code") for e in entries}!=set(codes): fail("missing/duplicate institutions")
    responses={}
    for e in entries:
        code=e["code"]
        if e.get("file")!=code+".csv" or e.get("httpStatus")!=200 or e.get("complete") is not True:
            fail("unverified response "+code)
        path=root/e["file"]
        if path.is_symlink() or not path.is_file() or path.stat().st_size>20_000_000: fail("unsafe input")
        raw=path.read_bytes()
        if sha(raw)!=e.get("sha256"): fail("hash mismatch "+code)
        t=raw.decode("utf-8-sig")
        if re.search(r"(?im)^\s*(?:Notice|Warning|Deprecated|Fatal error):|<\s*(?:!doctype|html|body|br\b)",t): fail("PHP/HTML response "+code)
        h,rows=parse(t,code)
        count=e.get("reportedRows")
        if type(count) is not int or count!=len(rows) or e.get("evidence")!="SYNTHETIC_TEST": fail("count/evidence mismatch "+code)
        for row in rows:
            for field,value in row.items():
                if field!=REQUIRED[9] and value!="-" and re.match(r"^[=+@-]",value): fail("formula-like input "+code)
            if row[EDIT]>today: fail("future edit date "+code)
        responses[code]=t
    payload,stats=validate_snapshot(codes,responses,baseline)
    stats.update({"date":today,"status":"TEST_ONLY","sourceCompleteness":"synthetic evidence only","safeToPublish":False,"captureSha256":sha((root/"capture.json").read_bytes())})
    return payload,stats
def read_baseline(payload):
    rows=csv.DictReader(io.StringIO(payload.decode()),delimiter=";")
    return {r[ID]:r for r in rows}
def select_latest(paths,today):
    """Select by encoded ISO date, reject future/conflicting candidates, no mtime."""
    matches={}
    for p in map(Path,paths):
        m=re.fullmatch(r"sutartys_(\d{4}-\d{2}-\d{2})\.csv",p.name)
        if not m: continue
        d=date.fromisoformat(m[1]).isoformat()
        if d>today: fail("future source filename")
        digest=sha(p.read_bytes())
        if d in matches and matches[d][0]!=digest: fail("same-date file conflict")
        matches[d]=(digest,p)
    if not matches or max(matches)!=today: fail("no current-date source")
    return matches[max(matches)][1]
