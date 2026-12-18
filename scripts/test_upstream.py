import csv,io,unittest,hashlib
from pathlib import Path
from verified_snapshot import *
from registry_validation import *
CODES=[str(190000000+i) for i in range(57)]
HDR=list(REQUIRED)
def row(code=CODES[0],id="999001",edit="2026-12-17",cpv="55500000-5",value="1000,00"):
    return [id,"TEST","Maitinimas","P001",cpv,"TEST",code,"TEST supplier","123456789",value,"2026-01-01","2027-01-01","2026-01-01",edit,"S","100::test.pdf"]
def csvtext(rows,h=HDR):
    o=io.StringIO();w=csv.writer(o,delimiter=";");w.writerow(h);w.writerows(rows);return o.getvalue()
def responses():
    return {c:csvtext([row(c,str(999001+i))]) for i,c in enumerate(CODES)}
class TestSnapshot(unittest.TestCase):
    def test_complete(self):
        p,m=validate_snapshot(CODES,responses());self.assertEqual(m["sha256"],hashlib.sha256(p).hexdigest());self.assertEqual(m["uniqueContracts"],57);self.assertFalse(m["safeToPublish"])
    def test_missing(self):
        d=responses();d.pop(CODES[0]);self.assertRaises(ValueError,validate_snapshot,CODES,d)
    def test_cross_code(self):self.assertRaises(ValueError,parse,csvtext([row(CODES[1])]),CODES[0])
    def test_html(self):self.assertRaises(ValueError,parse,"<html>login</html>",CODES[0])
    def test_php_notice(self):self.assertEqual(len(parse("Notice: example\n"+csvtext([row()]),CODES[0])[1]),1)
    def test_bad_columns(self):self.assertRaises(ValueError,parse,csvtext([row()[:-1]]),CODES[0])
    def test_bad_quote(self):self.assertRaises(csv.Error,parse,csvtext([])+'"x',CODES[0])
    def test_bad_date(self):self.assertRaises(ValueError,parse,csvtext([row(edit="2026-12-32")]),CODES[0])
    def test_invalid_cpv(self):self.assertRaises(ValueError,parse,csvtext([row(cpv="71200000-0")]),CODES[0])
    def test_bad_value(self):self.assertRaises(ValueError,parse,csvtext([row(value="NaN")]),CODES[0])
    def test_conflict(self):
        d=responses();d[CODES[0]]=csvtext([row(),row(value="9999")]);self.assertRaises(ValueError,validate_snapshot,CODES,d)
    def test_newest(self):
        d=responses();d[CODES[0]]=csvtext([row(value="2"),row(edit="2026-12-18",value="3"),row(edit="2026-12-16",value="1")]);p,m=validate_snapshot(CODES,d);self.assertEqual(m["uniqueContracts"],57);self.assertIn(b";3;",p)
    def test_missing_baseline(self):
        _,rr=parse(csvtext([row(id="999999")]),CODES[0]);self.assertRaises(ValueError,validate_snapshot,CODES,responses(),{"999999":rr[0]})
    def test_old_baseline(self):
        _,rr=parse(csvtext([row(edit="2026-12-18")]),CODES[0]);self.assertRaises(ValueError,validate_snapshot,CODES,responses(),{"999001":rr[0]})
    def test_merged_cpv(self):
        d=responses();d[CODES[0]]=csvtext([row(),row(cpv="55300000-3")]);p,m=validate_snapshot(CODES,d);self.assertIn(b"55300000-3;55500000-5",p)
    def test_cross_entity_id(self):
        d=responses();d[CODES[1]]=csvtext([row(CODES[1])]);self.assertRaises(ValueError,validate_snapshot,CODES,d)
class TestRegistry(unittest.TestCase):
    def setUp(self):self.targets=index_targets([{"Juridinis_kodas":c} for c in CODES]);self.found={c:[{"unit_id":str(i),"address":"TEST"}] for i,c in enumerate(CODES)}
    def test_distinct_57(self):self.assertEqual(len(self.targets),57)
    def test_duplicate_code(self):self.assertRaises(ValueError,index_targets,[{"Juridinis_kodas":CODES[0]}]*57)
    def test_no_name_fallback(self):self.assertIsNone(match_row("999999999","",self.targets))
    def test_two_targets(self):self.assertRaises(ValueError,match_row,CODES[0],CODES[1],self.targets)
    def test_second_jar(self):self.assertEqual(match_row("999999999",CODES[0],self.targets),(CODES[0],"999999999"))
    def test_missing(self):self.found[CODES[0]]=[];self.assertRaises(ValueError,validate_units,self.found,self.targets)
    def test_extra_unit(self):self.found[CODES[0]].append({"unit_id":"extra","address":"TEST 2"});self.assertEqual(len(validate_units(self.found,self.targets)),58)
    def test_missing_previous(self):self.assertRaises(ValueError,validate_units,self.found,self.targets,["previous"])
    def test_collision(self):self.found[CODES[1]][0]["unit_id"]="0";self.assertRaises(ValueError,validate_units,self.found,self.targets)
if __name__=="__main__":unittest.main(verbosity=2)
