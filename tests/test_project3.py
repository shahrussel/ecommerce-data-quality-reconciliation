#!/usr/bin/env python3
"""Unit tests for Olist Data Quality & Reconciliation Pipeline."""
import sqlite3
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DB = ROOT / "data" / "processed" / "olist_audit.sqlite"
XLSX = ROOT / "reports" / "audit_reconciliation_workbook.xlsx"


class TestOlistAuditPipeline(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        assert DB.exists(), f"Missing DB: {DB}"
        cls.conn = sqlite3.connect(DB)

    @classmethod
    def tearDownClass(cls):
        cls.conn.close()

    def s(self, sql):
        return self.conn.execute(sql).fetchone()[0]

    def test_order_volume_and_pk_unique(self):
        cnt = self.s("SELECT COUNT(*) FROM orders")
        uniq = self.s("SELECT COUNT(DISTINCT order_id) FROM orders")
        self.assertEqual(cnt, 99441)
        self.assertEqual(cnt, uniq)

    def test_zero_orphan_items_and_payments(self):
        self.assertEqual(self.s("SELECT COUNT(*) FROM order_items i LEFT JOIN orders o ON i.order_id=o.order_id WHERE o.order_id IS NULL"), 0)
        self.assertEqual(self.s("SELECT COUNT(*) FROM order_payments p LEFT JOIN orders o ON p.order_id=o.order_id WHERE o.order_id IS NULL"), 0)

    def test_excel_workbook_and_provenance_exist(self):
        self.assertTrue(XLSX.exists())
        self.assertGreater(XLSX.stat().st_size, 10_000)
        ds = (ROOT / "DATA_SOURCE.md").read_text()
        self.assertIn("SHA-256", ds)
        self.assertIn("CC BY-NC-SA 4.0", ds)

    def test_reconciliation_accounts_for_all_orders(self):
        import json
        sm = json.loads((ROOT / "reports" / "summary_metrics.json").read_text(encoding="utf-8"))
        total_bucketed = sum(r["orders"] for r in sm["recon"])
        self.assertEqual(total_bucketed, 99441)

    def test_financial_recovery_triage_buckets_and_fx(self):
        import json
        sm = json.loads((ROOT / "reports" / "summary_metrics.json").read_text(encoding="utf-8"))
        self.assertIn("triage_summary", sm)
        self.assertIn("triage_items", sm)
        fx = sm["fx_rate_brl_per_eur"]
        self.assertGreater(fx, 0)

        buckets = {r["recovery_bucket"]: r for r in sm["triage_summary"]}
        self.assertEqual(set(buckets.keys()), {"Finance Review", "Auto-Reconcile", "Engineering Bug"})

        # Verify EUR conversion math and deduplicated direct exposure rollup
        for item in sm["triage_items"]:
            self.assertIn(item["recovery_bucket"], {"Finance Review", "Auto-Reconcile", "Engineering Bug"})
            self.assertAlmostEqual(item["exposure_eur"], round(item["exposure_brl"] / fx, 2), places=2)

        direct_sum = round(buckets["Finance Review"]["exposure_brl"] + buckets["Auto-Reconcile"]["exposure_brl"], 2)
        self.assertAlmostEqual(sm["kpis"]["total_direct_exposure_brl"], direct_sum, places=2)
        self.assertGreater(buckets["Finance Review"]["exposure_brl"], 250_000.0)
        self.assertGreater(buckets["Engineering Bug"]["exposure_brl"], 150_000.0)

    def test_excel_contains_recovery_triage_sheet(self):
        import zipfile
        # Verify sheet names directly from xl/workbook.xml (no external openpyxl dependency required in stdlib test)
        with zipfile.ZipFile(XLSX, "r") as zf:
            wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        self.assertIn("Recovery Triage", wb_xml)
        self.assertIn("Executive Summary", wb_xml)
        self.assertIn("Control Results", wb_xml)


if __name__ == "__main__":
    unittest.main(verbosity=2)
