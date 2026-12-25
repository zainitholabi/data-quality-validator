import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import validate  # noqa: E402

RULES = {
    "columns": {
        "transaction_id": {"required": True, "non_empty": True, "unique": True},
        "transaction_date": {"required": True, "non_empty": True,
                             "type": "date", "format": "%Y-%m-%d"},
        "channel": {"required": True, "non_empty": True,
                    "allowed_values": ["QRIS", "Cash"]},
        "gross_amount": {"required": True, "non_empty": True,
                         "type": "number", "min": 0},
        "net_amount": {"required": True, "non_empty": True,
                       "type": "number", "min": 0},
    },
    "cross_field": [{"name": "net_lte_gross", "left": "net_amount",
                     "operator": "<=", "right": "gross_amount"}],
}
HEADER = "transaction_id,transaction_date,channel,gross_amount,net_amount\n"
CLEAN = HEADER + "TRX-1,2026-12-01,QRIS,100000,99300\nTRX-2,2026-12-02,Cash,50000,50000\n"


class ValidateCliTest(unittest.TestCase):
    def run_cli(self, csv_text, rules=RULES):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        (base / "in.csv").write_text(csv_text)
        (base / "rules.json").write_text(json.dumps(rules))
        code = validate.main(["--input", str(base / "in.csv"),
                              "--rules", str(base / "rules.json"),
                              "--output", str(base / "out.xlsx")])
        return code, base / "out.xlsx"

    def test_clean_file_exits_0_and_writes_report(self):
        code, report = self.run_cli(CLEAN)
        self.assertEqual(code, 0)
        self.assertTrue(report.exists())

    def test_violations_exit_1(self):
        dirty = HEADER + "TRX-1,2026-12-01,Crypto,-5,10\n"
        code, _ = self.run_cli(dirty)
        self.assertEqual(code, 1)

    def test_missing_required_column_exits_2(self):
        code, report = self.run_cli("transaction_id,channel\nTRX-1,QRIS\n")
        self.assertEqual(code, 2)
        self.assertFalse(report.exists())

    def test_invalid_rules_exit_2(self):
        code, _ = self.run_cli(CLEAN, rules={"columns": {"x": {"type": "uuid"}}})
        self.assertEqual(code, 2)

    def test_duplicate_and_cross_field_detected(self):
        rows = [
            {"transaction_id": "TRX-1", "transaction_date": "2026-12-01",
             "channel": "QRIS", "gross_amount": "100", "net_amount": "150"},
            {"transaction_id": "TRX-1", "transaction_date": "2026-12-01",
             "channel": "QRIS", "gross_amount": "100", "net_amount": "90"},
        ]
        violations, _ = validate.validate(rows, RULES)
        rules_hit = {v["rule"] for v in violations}
        self.assertIn("transaction_id.unique", rules_hit)
        self.assertIn("net_lte_gross", rules_hit)

    def test_empty_cell_flagged_once_not_per_check(self):
        rows = [{"transaction_id": "", "transaction_date": "2026-12-01",
                 "channel": "QRIS", "gross_amount": "100", "net_amount": "90"}]
        violations, _ = validate.validate(rows, RULES)
        self.assertEqual([v["rule"] for v in violations],
                         ["transaction_id.non_empty"])

    def test_report_has_three_sheets(self):
        from openpyxl import load_workbook
        _, report = self.run_cli(CLEAN)
        self.assertEqual(load_workbook(report).sheetnames,
                         ["Summary", "Exceptions", "Audit_Log"])


if __name__ == "__main__":
    unittest.main()
