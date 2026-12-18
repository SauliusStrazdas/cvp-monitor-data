import unittest,tempfile,json,copy,csv,io,os
from pathlib import Path
from orchestrator import run
from snapshot_gate import sha,verify_capture,select_latest
from upstream.verified_snapshot import BASE,REQUIRED
from audit_tables import rows,key,audit
HERE=Path(__file__).resolve().parent
TODAY="2026-12-18"
class TestIntegration(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
        self.fixture=self.root/"fixture.json"
        # Full project schema, but all generated data are synthetic.
        t=json.loads((HERE/"fixture.json").read_text())
        for i,r in enumerate(t["tblRegistracija"]["rows"]):
            c=str(190000000+i);r[:]=[i+1,c,"TEST "+str(i),"TEST","TEST","TEST "+str(i)+" g. 1","TAIP","Aktyvi","TEST","2026-12-08",""]
        for i,r in enumerate(t["tblPadaliniai"]["rows"]):
            c=str(190000000+i);r[:]=[c,"TEST "+str(i),"TEST "+str(i)+" g. 1","TEST","TEST",str(80000000000+i),c,"TEST "+str(i),"2026-12-08"]
        t["tblCVPVietos"]["rows"]=[["190000000|testo g 11","190000000","","Testo g. 11","TEST A","Registras","TEST A"],["190000000|bandymo g 28","190000000","","Bandymo g. 28","TEST B","Registras","TEST B"]]
        t["tblRegistracija"]["rows"][1][6]="NE"; t["tblRegistracija"]["rows"][1][10]="RANKINĖ"
        self.t=t; self.fixture.write_text(json.dumps(t),encoding="utf-8")
        self.codes=[str(190000000+i) for i in range(57)]
    def capture(self,name="capture",today=TODAY,modify=None):
        root=self.root/name;root.mkdir(); entries=[]
        for i,c in enumerate(self.codes):
            r=[str(9900000001+i),"TEST-"+str(i),"Maitinimas Testo g. 11 ir Bandymo g. 28" if i==0 else "Maitinimas","P-01","55500000-5;71220000-6","TEST",c,"TEST tiekėjas","123456789","15000,00","2026-01-01","2027-12-31","2026-01-02","2026-12-10","S","100::Sutartis.pdf ;; 101::Garantinis rastas.pdf"]
            data=[r] if i<4 else []
            if modify: data=modify(i,data)
            buf=io.StringIO();w=csv.writer(buf,delimiter=";");w.writerow(REQUIRED);w.writerows(data)
            raw=buf.getvalue().encode();(root/(c+".csv")).write_bytes(raw)
            entries.append({"code":c,"file":c+".csv","httpStatus":200,"complete":True,"reportedRows":len(data),"sha256":sha(raw),"evidence":"SYNTHETIC_TEST"})
        (root/"capture.json").write_text(json.dumps({"schemaVersion":1,"source":BASE,"captureDate":today,"mode":"TEST","entries":entries}))
        return root
    def edit(self,p,fn):
        f=p/"capture.json"; m=json.loads(f.read_text());fn(m);f.write_text(json.dumps(m))
    def gate(self,p):return verify_capture(p,self.codes,TODAY)
    def test_end_to_end_and_next_day(self):
        c=self.capture(); out=self.root/"run1"; m=run(c,self.fixture,out,TODAY)
        self.assertEqual(m["audit"]["activeContracts"],3);self.assertEqual(m["audit"]["activeValue"],"45000")
        self.assertEqual(m["audit"]["placeLinks"],4);self.assertFalse(m["safeToPublish"])
        def changed(i,data):
            if i==0: data[0][9]="17000,00";data[0][13]="2026-12-19";data[0][2]="Maitinimas Testo g. 11"
            if i==2: data[0][11]="2026-12-18";data[0][13]="2026-12-19"
            return data
        c2=self.capture("c2","2026-12-19",changed);out2=self.root/"run2"
        m2=run(c2,out/"tables.json",out2,"2026-12-19",out)
        self.assertEqual(m2["audit"]["activeContracts"],2);self.assertEqual(m2["audit"]["activeValue"],"32000")
        self.assertEqual(m2["audit"]["archiveRows"],5)
        c3=self.capture("c3","2026-12-19",changed);m3=run(c3,out2/"tables.json",self.root/"run3","2026-12-19",out2)
        self.assertEqual(m3["audit"]["archiveRows"],5)
        self.assertEqual(m3["audit"]["activeValue"],"32000")
    def test_403(self):
        p=self.capture();self.edit(p,lambda m:m["entries"][0].update(httpStatus=403));self.assertRaises(ValueError,self.gate,p)
    def test_incomplete(self):
        p=self.capture();self.edit(p,lambda m:m["entries"][0].update(complete=False));self.assertRaises(ValueError,self.gate,p)
    def test_count(self):
        p=self.capture();self.edit(p,lambda m:m["entries"][0].update(reportedRows=2));self.assertRaises(ValueError,self.gate,p)
    def test_duplicate_scope(self):
        p=self.capture();self.edit(p,lambda m:m["entries"].__setitem__(1,m["entries"][0]));self.assertRaises(ValueError,self.gate,p)
    def test_hash(self):
        p=self.capture();(p/(self.codes[0]+".csv")).write_text("bad");self.assertRaises(ValueError,self.gate,p)
    def test_production_denied(self):
        p=self.capture();self.edit(p,lambda m:m.update(mode="PRODUCTION"));self.assertRaises(ValueError,self.gate,p)
    def test_path(self):
        p=self.capture();self.edit(p,lambda m:m["entries"][0].update(file="../a.csv"));self.assertRaises(ValueError,self.gate,p)
    def test_formula(self):
        def mod(i,data):
            if i==0:data[0][2]="=2+2"
            return data
        self.assertRaises(ValueError,self.gate,self.capture(modify=mod))
    def test_future_edit(self):
        def mod(i,data):
            if i==0:data[0][13]="2026-12-19"
            return data
        self.assertRaises(ValueError,self.gate,self.capture(modify=mod))
    def test_php(self):
        p=self.capture();f=p/(self.codes[0]+".csv");f.write_bytes(b"Notice: TEST\n"+f.read_bytes());self.edit(p,lambda m:m["entries"][0].update(sha256=sha(f.read_bytes())));self.assertRaises(ValueError,self.gate,p)
    def test_file_name_date(self):
        a=self.root/"sutartys_2026-12-17.csv";b=self.root/"sutartys_2026-12-18.csv";a.write_text("a");b.write_text("b");os.utime(a,(2000000000,2000000000));self.assertEqual(select_latest([a,b],TODAY),b)
    def test_conflict_file(self):
        p=self.root/"a";p.mkdir();q=self.root/"b";q.mkdir();a=p/"sutartys_2026-12-18.csv";b=q/a.name;a.write_text("a");b.write_text("b");self.assertRaises(ValueError,select_latest,[a,b],TODAY)
    def test_stale(self):
        a=self.root/"sutartys_2026-12-17.csv";a.write_text("a");self.assertRaises(ValueError,select_latest,[a],TODAY)
    def test_blocked_keeps_source(self):
        p=self.capture();self.edit(p,lambda m:m["entries"][0].update(complete=False));original=self.fixture.read_bytes();out=self.root/"out";self.assertRaises(ValueError,run,p,self.fixture,out,TODAY);self.assertEqual(original,self.fixture.read_bytes());self.assertFalse(out.exists())
    def test_lock(self):
        p=self.capture();out=self.root/"out";(self.root/"out.lock").mkdir();self.assertRaises(FileExistsError,run,p,self.fixture,out,TODAY);self.assertFalse(out.exists())
    def test_independent_mutation_rejected(self):
        p=self.capture();out=self.root/"out";run(p,self.fixture,out,TODAY);after=json.loads((out/"tables.json").read_text());after["tblAktuali"]["rows"][0][4]=99999
        a=audit(self.t,after,(out/"candidate.csv").read_bytes(),TODAY,simple_oracle=True)
        self.assertTrue(a["errors"])
if __name__=="__main__":unittest.main(verbosity=2)
