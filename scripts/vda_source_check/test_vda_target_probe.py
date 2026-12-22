import unittest
from datetime import date
from vda_target_probe import *
class Tests(unittest.TestCase):
    def row(self,id="1",cpv="55523100-3",end="2027-01-01"):
        return dict(zip(CONTRACT_FIELDS,(id,"Maitinimas",cpv,end,100)))
    def test_multi_code(self):
        r=classify([self.row(cpv="14000000-1;55523100-3")],["1"],date(2026,12,22))
        self.assertEqual(len(r["active55ByEndDate"]),1)
    def test_expired(self):
        self.assertEqual(len(classify([self.row(end="2026-12-21")],["1"],date(2026,12,22))["expired55ByEndDate"]),1)
    def test_end_inclusive(self):
        self.assertEqual(len(classify([self.row(end="2026-12-22")],["1"],date(2026,12,22))["active55ByEndDate"]),1)
    def test_unknown(self):
        self.assertEqual(classify([self.row(cpv="")],["1"],date(2026,12,22))["unknownCPVOrDate"],["1"])
    def test_conflict(self):
        self.assertEqual(classify([self.row(),self.row(end="2028-01-01")],["1"],date(2026,12,22))["conflictingIDs"],["1"])
    def test_missing(self):
        self.assertEqual(classify([],["1"],date(2026,12,22))["missingContractIDs"],["1"])
    def test_foreign_code(self):
        with self.assertRaises(ValueError):ids_from([{"dok_id":"1","salies_kodas":"191846114","ar_salis_tiekejas":False}],"191634816")
    def test_supplier_excluded(self):
        self.assertEqual(ids_from([{"dok_id":"1","salies_kodas":"191634816","ar_salis_tiekejas":True}],"191634816"),[])
    def test_bad_envelope(self):
        with self.assertRaises(ValueError):rows_from({"error":"bad"})
    def test_sample_never_verified(self):
        data=[([{"dok_id":"1","salies_kodas":"191634816","ar_salis_tiekejas":False}],200),([self.row()],200)]
        r=probe("191634816",date(2026,12,22),lambda url:data.pop(0))
        self.assertFalse(r["safeToPublish"]);self.assertEqual(r["sourceCoverage"],"UNVERIFIED_SAMPLE_ONLY")
        self.assertEqual(len(r["active55ByEndDate"]),1)
if __name__=="__main__": unittest.main()
