import unittest
from vda_compare import compare
C={"dok_id":"1","dok_sut_numeris":"N","dok_sut_obj_pav":"TEST","cpv_codes":"55500000-5;71200000-0","dok_sudarymo_data":"2026-01-01","dok_sut_galiojimo_data":"2027-01-01","dok_sut_verte":100,"dm":"2026-12-18T10:00"}
P=[{"dok_id":"1","salies_kodas":"190000000","ar_salis_tiekejas":False},{"dok_id":"1","salies_kodas":"123456789","ar_salis_tiekejas":True}]
R={"1":{"Perkančiosios organizacijos kodas":"190000000","Sutarties numeris":"N","Sutarties objektas":"TEST","Sudarymo data":"2026-01-01","Galiojimo data":"2027-01-01","Vertė":"100,00"}}
class TestVDA(unittest.TestCase):
 def run_compare(self,c=None,p=None):return compare([C] if c is None else c,P if p is None else p,{"190000000"},R)
 def test_reference_match(self):
  r=self.run_compare();self.assertEqual(r["results"][0]["status"],"CHECKED_FIELDS_MATCH");self.assertFalse(r["safeToPublish"])
 def test_stale_value(self):
  r=self.run_compare([{**C,"dok_sut_verte":50}]);self.assertIn("value",r["results"][0]["differences"])
 def test_supplier_not_buyer(self):
  r=self.run_compare(p=[{**P[0],"ar_salis_tiekejas":True}]);self.assertEqual(r["missingReferenceIds"],["1"])
 def test_missing_party(self):self.assertEqual(self.run_compare(p=[])["missingReferenceIds"],["1"])
 def test_ambiguous_buyers(self):self.assertEqual(self.run_compare(p=P+[{**P[0],"salies_kodas":"190000001"}])["results"][0]["status"],"AMBIGUOUS_BUYER")
 def test_no_cpv(self):self.assertEqual(self.run_compare([{**C,"cpv_codes":None}])["results"][0]["status"],"UNVERIFIED_CPV")
 def test_duplicate(self):self.assertEqual(self.run_compare([C,C])["results"][1]["status"],"MULTIPLE_VDA_ROWS")
 def test_not_food(self):self.assertEqual(self.run_compare([{**C,"cpv_codes":"71200000-0"}])["missingReferenceIds"],["1"])
 def test_no_fake_dates(self):self.assertIn("verified edit date",self.run_compare()["missingRequiredSemantics"])
if __name__=="__main__":unittest.main(verbosity=2)
