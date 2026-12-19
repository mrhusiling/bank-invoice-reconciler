import tempfile
import unittest
from pathlib import Path

from reconcile import export_reconciliation, load_csv, reconcile


class TestBankReconciler(unittest.TestCase):
    def test_reconcile_matched_mismatch_and_unmatched(self) -> None:
        base = Path(__file__).resolve().parent.parent / "sample_data"
        res = reconcile(load_csv(base / "bank_statement.csv"), load_csv(base / "vendor_invoices.csv"))
        self.assertEqual(len(res["matched"]), 2)
        self.assertEqual(len(res["mismatches"]), 1)
        self.assertEqual(res["mismatches"][0]["delta_usd"], -15.0)
        self.assertEqual(len(res["unmatched"]), 2)

    def test_export_three_tab_workbook(self) -> None:
        base = Path(__file__).resolve().parent.parent / "sample_data"
        res = reconcile(load_csv(base / "bank_statement.csv"), load_csv(base / "vendor_invoices.csv"))
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "rep.xlsx"
            js = Path(tmp) / "rep.json"
            export_reconciliation(res, xlsx, js)
            self.assertTrue(xlsx.exists())
            self.assertTrue(js.exists())


if __name__ == "__main__":
    unittest.main()
