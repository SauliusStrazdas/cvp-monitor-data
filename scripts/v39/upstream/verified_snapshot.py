"""CVP Monitor: validated staging snapshot. Never publishes or modifies production files.
Official CSV export only; no bypass of HTTP access restrictions.
"""
from __future__ import annotations
import csv, hashlib, io, json, re, sys, time, urllib.error, urllib.parse, urllib.request
from datetime import datetime, date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zoneinfo import ZoneInfo
VILNIUS=ZoneInfo("Europe/Vilnius")
BASE="https://eviesiejipirkimai.lt/index.php"
REQUIRED=("Sutarties unikalus ID","Sutarties numeris","Sutarties objektas","Pirkimo numeris","BVPŽ kodas","Perkančioji organizacija","Perkančiosios organizacijos kodas","Tiekėjas (-ai)","Tiekėjo kodas","Vertė","Sudarymo data","Galiojimo data","Paskelbimo data","Paskutinio redagavimo data","Tipas","Dokumentai")
ID,CPV,ORG,EDIT=REQUIRED[0],REQUIRED[4],REQUIRED[6],REQUIRED[13]
def scope_codes(path:Path)->list[str]:
    with path.open(encoding="utf-8-sig",newline="") as f:
        codes=[r["Juridinis_kodas"].strip() for r in csv.DictReader(f)]
    if len(codes)!=57 or len(set(codes))!=57 or any(not re.fullmatch(r"\d{9}",c) for c in codes):raise ValueError("Scope must contain 57 distinct, exact 9-digit codes")
    return codes
def cpvs(s:str)->list[str]:
    codes=[v for v in re.split(r"[,;|\s]+",s.strip()) if v]
    if not codes or any(not re.fullmatch(r"\d{8}(?:-\d)?",x) for x in codes):raise ValueError("Invalid BVPŽ")
    return sorted(set(codes))
def validate_date(s:str,label:str,required:bool=False):
    if not s and not required:return
    try:
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}",s):raise ValueError(s)
        date.fromisoformat(s)
    except ValueError as exc:raise ValueError(f"{label}: invalid date") from exc
def parse(text:str,code:str):
    # Only skip actual PHP notices, never an arbitrary HTML/login response.
    lines=text.lstrip("\ufeff").splitlines(keepends=True)
    while lines and (not lines[0].strip() or re.match(r"^\s*(?:Notice|Warning|Deprecated):",lines[0])):
        lines.pop(0)
    if not lines:raise ValueError("Missing header")
    rows=csv.reader(io.StringIO("".join(lines)),delimiter=";",strict=True)
    header=[h.strip() for h in next(rows)]
    if len(header)!=len(set(header)) or not set(REQUIRED)<=set(header):raise ValueError("Missing or repeated required header")
    out=[]
    for raw in rows:
        if not raw or not any(v.strip() for v in raw):continue
        if len(raw)!=len(header):raise ValueError("Wrong number of fields")
        row=dict(zip(header,(v.strip() for v in raw)))
        if not re.fullmatch(r"\d+",row[ID]) or row[ORG]!=code:raise ValueError("Invalid or other institution ID")
        codes=cpvs(row[CPV])
        if not any(x.startswith("55") for x in codes):raise ValueError("Non-food CPV returned by filtered source")
        row[CPV]=";".join(codes)
        for label in (REQUIRED[10],REQUIRED[11],REQUIRED[12],EDIT):
            validate_date(row[label],label,label in (REQUIRED[11],EDIT))
        try:
            v=Decimal(row[REQUIRED[9]].replace(" ","").replace("\u00a0","").replace(",","."))
            if not v.is_finite():raise InvalidOperation
        except InvalidOperation as exc:raise ValueError("Invalid contract value") from exc
        out.append(row)
    return header,out
def merge(prior:dict,row:dict)->dict:
    if prior[ORG]!=row[ORG]:raise ValueError("Same contract ID used by different legal entities")
    if row[EDIT]>prior[EDIT]:return row
    if row[EDIT]<prior[EDIT]:return prior
    if any(prior[k]!=row[k] for k in prior if k!=CPV):raise ValueError("Conflicting same-date contract ID")
    return {**prior,CPV:";".join(sorted(set(cpvs(prior[CPV])+cpvs(row[CPV]))))}
def validate_snapshot(codes:list[str], responses:dict[str,str], baseline:dict[str,dict]|None=None):
    if set(responses)!=set(codes):raise ValueError("Some requested institutions missing")
    header=None; indexed={}; counts={}
    for code in codes:
        h,rows=parse(responses[code],code)
        if header is None:header=h
        elif header!=h:raise ValueError("Different CSV schema")
        counts[code]=len(rows)
        for row in rows:
            key=row[ID]
            indexed[key]=merge(indexed[key],row) if key in indexed else row
    if not indexed:raise ValueError("No contracts returned")
    if baseline:
        for key,prev in baseline.items():
            current=indexed.get(key)
            if current is None:raise ValueError("Previously verified ID missing: "+key)
            if current[ORG]!=prev[ORG] or current[EDIT]<prev[EDIT]:raise ValueError("Earlier or inconsistent version: "+key)
            if current[EDIT]==prev[EDIT]:merge(prev,current)  # rejects conflict
    buf=io.StringIO(newline="")
    writer=csv.DictWriter(buf,fieldnames=header,delimiter=";",lineterminator="\n")
    writer.writeheader()
    for key in sorted(indexed):writer.writerow(indexed[key])
    payload=buf.getvalue().encode("utf-8")
    return payload,{"institutions":len(codes),"perCode":counts,"uniqueContracts":len(indexed),"sha256":hashlib.sha256(payload).hexdigest(),"bytes":len(payload),"source":BASE,"coverage":"responses_validated_not_source_completeness","safeToPublish":False}
def fetch(code:str)->str:
    params={"option":"com_vptpublic","task":"export","Itemid":"109","filter_show":"1","filter_limit":"10","filter_proctype":"2","filter_jarcode":code,"filter_cpv":"55","vpt_unite":"","filter_tender":"","filter_number":"","filter_dok_id":"","filter_authority":"","filter_purchaseCode":"","filter_valuefrom":"","filter_valueto":"","filter_contractdate_from":"","filter_contractdate_to":"","filter_expirationdate_from":"","filter_expirationdate_to":"","filter_supplier":"","filter_supplier_jarcode":"","filter_agreement_type":""}
    req=urllib.request.Request(BASE+"?"+urllib.parse.urlencode(params),headers={"User-Agent":"cvp-monitor-data/1.0","Accept":"text/csv,*/*"})
    # No retries for access-denied codes; stop rather than circumvent.
    with urllib.request.urlopen(req,timeout=60) as resp:
        if urllib.parse.urlparse(resp.geturl()).hostname!="eviesiejipirkimai.lt":raise ValueError("Unexpected redirect")
        raw=resp.read(20_000_001)
        if len(raw)>20_000_000:raise ValueError("Unexpected export size")
        if resp.headers.get("Content-Type","").lower().startswith("text/html"):raise ValueError("HTML response, not CSV")
    try:return raw.decode("utf-8-sig")
    except UnicodeDecodeError:return raw.decode("cp1257")
def main():
    root=Path(__file__).resolve().parent.parent
    codes=scope_codes(root/"config/target_scope.csv")
    if "--probe" in sys.argv:
        try:
            h,rows=parse(fetch(codes[0]),codes[0])
            print(json.dumps({"http":"success","validRows":len(rows),"published":False}))
            return 0
        except urllib.error.HTTPError as e:
            print(json.dumps({"http":e.code,"published":False}));return 2
        except Exception as e:
            print(json.dumps({"error":type(e).__name__,"published":False}));return 2
    if len(sys.argv)!=2:raise SystemExit("Pass staging output directory or --probe")
    output=Path(sys.argv[1])
    if output.exists():raise ValueError("Staging directory must not already exist")
    responses={}
    for code in codes:
        responses[code]=fetch(code)
        time.sleep(1)
    payload,manifest=validate_snapshot(codes,responses)
    now=datetime.now(VILNIUS)
    manifest.update({"fetchedAt":now.isoformat(timespec="seconds"),"date":now.date().isoformat(),"status":"STAGED_REQUIRES_APPROVAL"})
    output.mkdir(parents=True)
    (output/"candidate.csv").write_bytes(payload)
    (output/"manifest.json").write_text(json.dumps(manifest,ensure_ascii=False,indent=2),encoding="utf-8")
    print(json.dumps(manifest,ensure_ascii=False))
if __name__=="__main__":sys.exit(main())
