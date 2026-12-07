import hashlib
import unittest
from unittest.mock import Mock
from inventory_receipt import import_workbook, record_import
from io import BytesIO
import pandas as pd


class ImportReceiptTests(unittest.TestCase):
    def test_submits_filename_counts_and_digest_with_rows(self):
        client = Mock()
        digest = hashlib.sha256(b"export bytes").hexdigest()
        client.rpc.return_value.execute.return_value.data = {"file_digest": digest}
        rows = [{"sku": "0001", "open_stock": 5}]
        record_import(client, "/downloads/Friday.xlsx", b"export bytes", 4, 2, rows)
        client.rpc.assert_called_once_with("apply_toppenish_export", {
            "file_digest": digest, "source_name": "Friday.xlsx", "rows_read": 4,
            "marker_rows": 2, "records": rows, "rejection": None,
        })

    def run_export(self, extra_rows):
        rows = [
            ["Toppenish", "99999", 1, 1],
            ["Yakima", "9999", 0, 0],
        ] + extra_rows
        book = BytesIO()
        pd.DataFrame(rows, columns=["Product Name", "SKU", "Total Stock", "Open Stock"]).to_excel(book, index=False)
        client = Mock()
        client.rpc.return_value.execute.return_value.data = {
            "file_digest": hashlib.sha256(book.getvalue()).hexdigest()
        }
        import_workbook(client, "Friday.xlsx", book.getvalue())
        return client.rpc.call_args.args[1]

    def test_normal_export_preserves_sku_and_counts_marker_and_blank_rows(self):
        payload = self.run_export([["Paint", "0012", 5, 3], ["Missing SKU", None, 2, 1]])
        self.assertEqual(payload["rows_read"], 4)
        self.assertEqual(payload["marker_rows"], 2)
        self.assertEqual([(r["sku"], r["open_stock"]) for r in payload["records"]], [("0012", 3)])
        self.assertIsNone(payload["rejection"])

    def test_conflicting_normalized_skus_reject_the_entire_export(self):
        payload = self.run_export([["One", "abc", 1, 1], ["Two", "ABC", 2, 2]])
        self.assertEqual(payload["records"], [])
        self.assertIn("same SKU", payload["rejection"])

    def test_does_not_report_success_without_matching_receipt(self):
        client = Mock()
        client.rpc.return_value.execute.return_value.data = {}
        with self.assertRaisesRegex(RuntimeError, "not confirmed"):
            record_import(client, "file.xlsx", b"export bytes", 1, 0, [], "Wrong store")


if __name__ == "__main__":
    unittest.main()
