"""Independent, read-only reconciliation of a simulated Excel result."""
from collections import Counter
from decimal import Decimal
import csv,io,re,json,unicodedata
from datetime import date,timedelta
def records(t):
    headers=[h.strip() for h in t["headers"]]
    if len(set(headers))!=len(headers): raise ValueError("ambiguous headers")
    if any(len(r)!=len(headers) for r in t["rows"]): raise ValueError("bad row width")
    return [dict(zip(headers,row)) for row in t["rows"]]
def key(v):return str(v).strip()
def datekey(v):
    if isinstance(v,(int,float)) and not isinstance(v,bool):return (date(1899,12,30)+timedelta(days=int(v))).isoformat()
    return str(v)[:10]
def norm_address(v):
    s=unicodedata.normalize("NFD",key(v).lower())
    s="".join(c for c in s if not unicodedata.combining(c))
    return " ".join(re.sub(r"[^a-z0-9]+"," ",s).split()).removeprefix("kaunas ").removesuffix(" kaunas").strip()
def rows(t,n):return records(t[n])
def audit(before,after,payload,today,*,simple_oracle=False):
    errors=[]
    def check(ok,msg):
        if not ok: errors.append(msg)
    reg=rows(after,"tblRegistracija"); prior=rows(before,"tblRegistracija")
    scope={key(r["Juridinis_kodas"]):r for r in reg}
    check(len(reg)==len(scope)==57 and all(re.fullmatch(r"[0-9]{9}",c) for c in scope),"57 unique 9-digit scope")
    for r in prior:
        a=scope.get(key(r["Juridinis_kodas"]),{})
        for f in ("Tikrinti","Pastabos"):check(a.get(f)==r[f],"manual field changed: "+key(r["Juridinis_kodas"])+" "+f)
    current=rows(after,"tblAktuali")
    archive=rows(after,"tblCVP_Archyvas")
    ids={key(r["Sutarties_ID"]):r for r in current}
    check(len(ids)==len(current),"duplicate current contract IDs")
    check(all(key(v)!="" for r in current for v in r.values()),"current contains missing fields")
    latest={}
    for a in archive:
        k=key(a["Sutarties_ID"])
        if k not in latest or str(a["Paskutinio_redagavimo_data"])>=str(latest[k]["Paskutinio_redagavimo_data"]): latest[k]=a
    for k,r in ids.items():
        code=key(r["Juridinis_kodas"]); a=latest.get(k)
        check(code in scope and scope.get(code,{}).get("Tikrinti")=="TAIP","current scope: "+k)
        check(bool(a),"current without archive: "+k)
        check(datekey(r["Galioja_iki"])>=today,"expired current: "+k)
        if a:
            check(any(x.startswith("55") for x in re.findall(r"\d{8}(?:-\d)?",str(a["BVPZ_kodas"]))),"current non-55: "+k)
            for f in ("Juridinis_kodas","Tiekejas","Objektas","Verte","Galioja_iki"):
                check(key(a[f])==key(r[f]),"current differs from latest archive: "+k+" "+f)
    # Preserve historical versions (status and archive dates included in snapshot).
    for n in ("tblCVP_Archyvas","tblIstorija","tblCVPRysiuIstorija"):
        def counter(t):return Counter(json.dumps(r,sort_keys=True,ensure_ascii=False) for r in rows(t,n))
        check(not (counter(before)-counter(after)), "historical rows lost: "+n)
    places={key(r["Vietos_raktas"]):r for r in rows(after,"tblCVPVietos")}
    for r in rows(after,"tblPadaliniai"):
        c=key(r["Tikslinis_kodas"]); a=norm_address(r["Adresas"])
        places[c+"|"+a]={"Juridinis_kodas":c,"Padalinio_ID":r["Padalinio_ID"]}
    links=rows(after,"tblSutartysPadaliniai")
    pair=[(key(r["Sutarties_ID"]),key(r["Vietos_raktas"])) for r in links]
    check(len(pair)==len(set(pair)),"duplicate place links")
    check(set(k for k,_ in pair)==set(ids),"missing/orphan place links")
    for r in links:
        k=key(r["Sutarties_ID"]); v=key(r["Vietos_raktas"]); c=key(r["Juridinis_kodas"])
        check(k in ids and key(ids[k]["Juridinis_kodas"])==c,"link wrong institution: "+k)
        if r["Ryšio_būsena"]!="VIETA_NENUSTATYTA":
            check(v in places and key(places[v]["Juridinis_kodas"])==c,"unverified/foreign place: "+v)
    docs=rows(after,"tblSutartiesDokumentai")
    check(all(key(r["Sutarties_ID"]) in latest for r in docs),"orphan document")
    if simple_oracle:
        # Only for explicit synthetic contracts without termination or amendments.
        expected={}
        for r in csv.DictReader(io.StringIO(payload.decode()),delimiter=";"):
            c=r["Perkančiosios organizacijos kodas"]
            if r["Tipas"]!="S":raise ValueError("simple oracle supports only S")
            if c in scope and scope[c]["Tikrinti"]=="TAIP" and r["Galiojimo data"]>=today:
                expected[r["Sutarties unikalus ID"]]=Decimal(r["Vertė"].replace(" ","").replace(",","."))
        check(set(ids)==set(expected),"independent expected current IDs mismatch")
        for k,r in ids.items():
            check(k in expected and Decimal(str(r["Verte"]))==expected[k],"independent value mismatch: "+k)
    result={"errors":errors,"institutions":len(scope),"activeContracts":len(ids),"activeValue":str(sum((Decimal(str(r["Verte"])) for r in ids.values()),Decimal(0))),"archiveRows":len(archive),"placeLinks":len(links),"unknownPlaceLinks":sum(r["Ryšio_būsena"]=="VIETA_NENUSTATYTA" for r in links),"documents":len(docs),"guaranteeMissingDates":sum("garant" in str(r["Dokumento_tipas"]).lower() and not r["Garantinio_rasto_data"] for r in docs)}
    return result
