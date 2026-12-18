"""Secondary official dataset cross-check, never an import source.
Use offline JSON snapshots of the documented Sutartis/Salis models only.
No substitution of DM date, CVP document URL or publication date.
"""
from collections import defaultdict
from decimal import Decimal
from upstream.verified_snapshot import cpvs
def compare(contracts,parties,scope,verified):
    # 'verified' maps legacy dok_id -> known latest CSV row. Preserve all matches as evidence.
    joined=defaultdict(list)
    for p in parties:
        if p.get("dok_id") is not None:joined[str(p["dok_id"])].append(p)
    result=[]
    seen=set()
    for c in contracts:
        id=str(c.get("dok_id") or "")
        if not id:continue
        buyers={str(p.get("salies_kodas","")) for p in joined[id] if p.get("ar_salis_tiekejas") is False}
        if not buyers.intersection(scope):continue
        try:codes=cpvs(str(c.get("cpv_codes") or ""))
        except ValueError:
            result.append({"id":id,"status":"UNVERIFIED_CPV"});continue
        if not any(x.startswith("55") for x in codes):continue
        if id in seen:
            result.append({"id":id,"status":"MULTIPLE_VDA_ROWS"});continue
        seen.add(id)
        prev=verified.get(id)
        record={"id":id,"buyerCodes":sorted(buyers),"supplierCount":sum(p.get("ar_salis_tiekejas") is True for p in joined[id]),"cpvs":codes,"vdaDM":c.get("dm"),"source":"VDA Sutartis/Salis","status":"REFERENCE_ONLY"}
        if len(buyers)!=1:record["status"]="AMBIGUOUS_BUYER"
        elif not prev:record["status"]="NOT_IN_REFERENCE"
        else:
            diffs=[]
            if prev["Perkančiosios organizacijos kodas"] not in buyers:diffs.append("buyer")
            for vda,ref in [("dok_sut_numeris","Sutarties numeris"),("dok_sut_obj_pav","Sutarties objektas"),("dok_sudarymo_data","Sudarymo data"),("dok_sut_galiojimo_data","Galiojimo data")]:
                if c.get(vda) is None or str(c[vda]).strip()!=str(prev[ref]).strip():diffs.append(ref)
            try:
                if Decimal(str(c["dok_sut_verte"]))!=Decimal(prev["Vertė"].replace(" ","").replace(",",".")):diffs.append("value")
            except Exception:diffs.append("value_unknown")
            record["differences"]=diffs;record["status"]="DIFFERENT_OR_MISSING" if diffs else "CHECKED_FIELDS_MATCH"
        result.append(record)
    return {"results":result,"missingReferenceIds":sorted(set(verified)-seen),"safeToPublish":False,"sourceCompleteness":"not established","missingRequiredSemantics":["CVP original document URL","verified publication date","verified edit date","termination status","guarantee evidence"]}
