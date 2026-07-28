import unittest

import pandas as pd

from main import downstream_metrics, prepare_tables


class MissingProductCostTests(unittest.TestCase):
    def setUp(self):
        self.tables = {
            "ad_performance": pd.DataFrame(
                [
                    {
                        "date": "2026-06-01",
                        "spend": 10,
                        "impressions": 100,
                        "clicks": 10,
                        "conversions": 2,
                        "attributed_revenue": 300,
                    }
                ]
            ),
            "products": pd.DataFrame(
                [
                    {"product_id": "known", "price": 100, "cost": 40},
                    {"product_id": "missing", "price": 200, "cost": None},
                ]
            ),
            "orders": pd.DataFrame(
                [
                    {
                        "order_id": "O1",
                        "product_id": "known",
                        "order_date": "2026-06-01",
                        "quantity": 1,
                        "amount": 100,
                        "order_status": "completed",
                    },
                    {
                        "order_id": "O2",
                        "product_id": "missing",
                        "order_date": "2026-06-01",
                        "quantity": 1,
                        "amount": 200,
                        "order_status": "completed",
                    },
                ]
            ),
        }

    def test_prepare_tables_preserves_missing_product_cost(self):
        prepared = prepare_tables(self.tables)

        self.assertTrue(pd.isna(prepared["products"].loc[1, "cost"]))

    def test_downstream_metrics_exclude_orders_with_missing_cost(self):
        prepared = prepare_tables(self.tables)

        metrics, _ = downstream_metrics(
            prepared,
            pd.Timestamp("2026-06-01"),
            pd.Timestamp("2026-06-01"),
        )

        self.assertEqual(metrics["theoretical_margin"], 60)
        self.assertAlmostEqual(metrics["margin_cost_coverage"], 1 / 3)


if __name__ == "__main__":
    unittest.main()
