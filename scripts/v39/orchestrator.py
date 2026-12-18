"""Private, isolated virtual run. No production write or publication API."""
import json, tempfile, subprocess, os
from pathlib import Path
from snapshot_gate import verify_capture,read_baseline,sha
from audit_tables import audit,rows,key
HERE=Path(__file__).resolve().parent
def run(capture,fixture,output,today,previous=None):
    output=Path(output)
    if output.exists(): raise ValueError("output already exists")
    fixture=Path(fixture); original=fixture.read_bytes(); before=json.loads(original)
    codes=[key(r["Juridinis_kodas"]) for r in rows(before,"tblRegistracija")]
    baseline=None
    if previous:
        previous=Path(previous)
        prior_manifest=json.loads((previous/"manifest.json").read_text())
        prior_payload=(previous/"candidate.csv").read_bytes()
        if prior_manifest["status"]!="TEST_PASS" or sha(prior_payload)!=prior_manifest["sha256"]:raise ValueError("invalid prior snapshot")
        if sha(original)!=prior_manifest["tablesSha256"]:raise ValueError("fixture differs from previous verified state")
        baseline=read_baseline(prior_payload)
    payload,manifest=verify_capture(capture,codes,today,baseline)
    output.parent.mkdir(parents=True,exist_ok=True)
    # Exclusive directory lock; no overwriting previously staged snapshots.
    lock=output.with_name(output.name+".lock")
    lock.mkdir()
    try:
        with tempfile.TemporaryDirectory(dir=output.parent) as tmp:
            tmp=Path(tmp); stage=tmp/"result";stage.mkdir()
            (stage/"candidate.csv").write_bytes(payload)
            subprocess.run(["node",str(HERE/"run_candidate.cjs"),str(fixture.resolve()),str(stage/"candidate.csv"),today,"sutartys_"+today+".csv",str(stage/"output.json")],check=True,capture_output=True,text=True,timeout=120)
            result=json.loads((stage/"output.json").read_text())
            r=result["result"]
            if r.get("status")!="OK" or r.get("postError") or any((r.get("post") or {}).get(k) for k in ("termError","purchasesError","registrasError")) or r.get("processedRows")!=manifest["uniqueContracts"] or r.get("skippedMalformed")!=0:raise ValueError("script errors: "+str(r))
            independent=audit(before,result["tables"],payload,today,simple_oracle=True)
            if independent["errors"]:raise ValueError("independent audit: "+str(independent["errors"]))
            (stage/"tables.json").write_text(json.dumps(result["tables"],ensure_ascii=False,indent=2),encoding="utf-8")
            manifest.update({"status":"TEST_PASS","audit":independent,"script":r,"inputTablesSha256":sha(original),"tablesSha256":sha((stage/"tables.json").read_bytes())})
            (stage/"manifest.json").write_text(json.dumps(manifest,ensure_ascii=False,indent=2),encoding="utf-8")
            if fixture.read_bytes()!=original:raise ValueError("input changed")
            if output.exists():raise ValueError("output collision")
            os.rename(stage,output)
            return manifest
    finally:lock.rmdir()
