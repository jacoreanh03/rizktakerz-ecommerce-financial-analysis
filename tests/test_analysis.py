import unittest
from src.analysis import analyze

class RizkAnalysisTests(unittest.TestCase):
    def test_resume_metrics_reconcile(self):
        orders, sku, stock, aging, summary = analyze()
        self.assertEqual(summary["orders"], 391)
        self.assertAlmostEqual(summary["gross_revenue"], 27300, places=2)
        self.assertAlmostEqual(summary["conversion_rate"], 0.018, delta=0.00005)
        self.assertEqual(orders["order_id"].nunique(), 391)
        self.assertTrue((sku["gross_profit"] >= 0).all())
        self.assertEqual(summary["vendors"], 4)
        self.assertTrue((stock["suggested_reorder_qty"] >= 0).all())
        self.assertTrue(stock["reorder_flag"].any())

if __name__ == "__main__":
    unittest.main()
