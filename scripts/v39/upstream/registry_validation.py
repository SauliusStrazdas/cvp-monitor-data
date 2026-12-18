"""Fail-closed matching for public education registry rows. Does not publish files."""
import re
def valid_code(v):return str(v or "").strip() if re.fullmatch(r"\d{9}",str(v or "").strip()) else ""
def index_targets(rows):
    codes=[valid_code(r.get("Juridinis_kodas")) for r in rows]
    if len(codes)!=57 or len(set(codes))!=57 or "" in codes:raise ValueError("Expected 57 distinct legal codes")
    return dict(zip(codes,rows))
def match_row(jar1,jar2,by_code):
    codes={valid_code(jar1),valid_code(jar2)}-{""}
    hits=codes.intersection(by_code)
    if len(hits)>1:raise ValueError("Source row matches two distinct target institutions")
    if not hits:return None
    target=next(iter(hits))
    return target, valid_code(jar1) or valid_code(jar2)
def validate_units(found,targets,previous_ids=()):
    if set(found)!=set(targets) or any(not found[c] for c in targets):raise ValueError("Missing target institution in source")
    ids=set(); result=[]
    for code,rows in found.items():
        by_id={}
        for row in rows:
            uid=str(row.get("unit_id","")).strip()
            if not uid or not str(row.get("address","")).strip():raise ValueError("Missing unit ID/address")
            if uid in by_id:
                if row!=by_id[uid]:raise ValueError("Conflicting unit ID")
                continue
            if uid in ids:raise ValueError("Unit ID shared by distinct target institutions")
            ids.add(uid);by_id[uid]=row;result.append((code,row))
    if not set(previous_ids)<=ids:raise ValueError("Previously verified location disappeared")
    return result
