"""Read-only, bounded VDA sample for three target codes. Never publishes CSV/Excel."""
from __future__ import annotations
import json,re,sys,time,urllib.request,urllib.parse,urllib.error
from datetime import date,datetime
from zoneinfo import ZoneInfo
BASE="https://get.data.gov.lt/datasets/gov/lsd/vpt/cvpp/"
CODES=("191634816","191846114","290983050")
LIMIT=25
BATCH=10
PARTY_FIELDS=("dok_id","salies_kodas","ar_salis_tiekejas")
CONTRACT_FIELDS=("dok_id","dok_sut_obj_pav","cpv_codes","dok_sut_galiojimo_data","dok_sut_verte")
def query(model:str,expr:str,fields:tuple[str,...],limit:int):
    return BASE+model+"/:format/json?"+urllib.parse.quote(expr,safe="()=,|&")+ "&select("+",".join(fields)+")&limit("+str(limit)+")"
def rows_from(payload):
    if not isinstance(payload,dict) or not isinstance(payload.get("_data"),list):
        raise ValueError("Unexpected Spinta JSON envelope")
    rows=payload["_data"]
    if any(not isinstance(v,dict) for v in rows):raise ValueError("Non-object row")
    return rows
def request(url):
    req=urllib.request.Request(url,headers={"Accept":"application/json","User-Agent":"CVP-Monitor-V39-read-only-validation"})
    with urllib.request.urlopen(req,timeout=40) as response:
        if urllib.parse.urlparse(response.geturl()).hostname!="get.data.gov.lt":
            raise ValueError("Unexpected redirect")
        if response.status!=200:raise ValueError("HTTP "+str(response.status))
        data=response.read(2_000_001)
        if len(data)>2_000_000:raise ValueError("Response too large")
        if "json" not in response.headers.get("Content-Type","").lower():raise ValueError("Expected JSON")
        return rows_from(json.loads(data)),response.status
def ids_from(rows,code):
    ids=set()
    for r in rows:
        if set(PARTY_FIELDS)-r.keys():raise ValueError("Missing party fields")
        if str(r["salies_kodas"])!=code:raise ValueError("Unexpected buyer code")
        if not isinstance(r["ar_salis_tiekejas"],bool):raise ValueError("Unknown party role")
        if r["ar_salis_tiekejas"]:continue
        id=str(r["dok_id"])
        if not re.fullmatch(r"[0-9]+",id):raise ValueError("Invalid contract ID")
        ids.add(id)
    return sorted(ids)
def classify(rows,ids,today):
    matched={}; unknown=[]; conflicts=[]; active=[]; expired=[]; non55=0
    for row in rows:
        if set(CONTRACT_FIELDS)-row.keys():raise ValueError("Missing contract fields")
        id=str(row["dok_id"])
        if id not in ids:raise ValueError("Unexpected contract ID")
        if id in matched:
            if matched[id]!=row:conflicts.append(id)
            continue
        matched[id]=row
    for id,row in matched.items():
        if id in conflicts:continue
        raw=row["cpv_codes"]
        if not isinstance(raw,str) or not raw.strip():unknown.append(id);continue
        parts=[p for p in re.split(r"[,;|\s]+",raw.strip()) if p]
        if not parts or any(not re.fullmatch(r"\d{8}(?:-\d)?",p) for p in parts):
            unknown.append(id);continue
        if not any(p.startswith("55") for p in parts):non55+=1;continue
        try: end=date.fromisoformat(str(row["dok_sut_galiojimo_data"]))
        except (ValueError,TypeError):unknown.append(id);continue
        rec={"id":id,"cpv":parts,"end":str(end),"object":row["dok_sut_obj_pav"],"value":row["dok_sut_verte"]}
        (active if end>=today else expired).append(rec)
    return {"foundContracts":len(matched),"missingContractIDs":sorted(set(ids)-matched.keys()),"conflictingIDs":sorted(set(conflicts)),"unknownCPVOrDate":sorted(unknown),"non55":non55,"active55ByEndDate":active,"expired55ByEndDate":expired}
def probe(code,today,reader=request):
    party_url=query("Salis",f'salies_kodas="{code}"',PARTY_FIELDS,LIMIT)
    parties,http=reader(party_url)
    if len(parties)>LIMIT:raise ValueError("Unexpected response size")
    ids=ids_from(parties,code)
    allrows=[];http_codes=[http]
    for i in range(0,len(ids),BATCH):
        batch=ids[i:i+BATCH]
        pred="("+"|".join(f'dok_id="{id}"' for id in batch)+")"
        rows,http=reader(query("Sutartis",pred,CONTRACT_FIELDS,len(batch)+1))
        if len(rows)>len(batch)+1:raise ValueError("Unexpected response size")
        allrows.extend(rows);http_codes.append(http)
    return {"code":code,"partyRows":len(parties),"buyerIDs":len(ids),"http":http_codes,"sampleLimit":LIMIT,"sourceCoverage":"UNVERIFIED_SAMPLE_ONLY","safeToPublish":False,**classify(allrows,ids,today)}
def main():
    today=datetime.now(ZoneInfo("Europe/Vilnius")).date()
    print(json.dumps({"date":str(today),"source":BASE,"scope":CODES,"mode":"read_only_sample","safeToPublish":False}),flush=True)
    failed=False
    for code in CODES:
        try:
            print(json.dumps(probe(code,today),ensure_ascii=False),flush=True)
        except urllib.error.HTTPError as e:
            print(json.dumps({"code":code,"status":"UNVERIFIED","http":e.code}),flush=True)
            failed=True
            if e.code in (401,403,429):break
        except (TimeoutError,urllib.error.URLError,ValueError) as e:
            print(json.dumps({"code":code,"status":"UNVERIFIED","error":type(e).__name__,"detail":str(e)[:160]}),flush=True);failed=True
        time.sleep(1)
    return int(failed)
if __name__=="__main__":sys.exit(main())
