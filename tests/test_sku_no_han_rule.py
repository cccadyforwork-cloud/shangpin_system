import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook

from app.batch_fast_prelisting import _child_sku, _parent_sku
from app.sku_rules import contains_han, generated_child_sku, require_sku_without_han
from app.template_validator import FIELD_NAMES, validate_template_file
from app.template_writer import prepare_variation_rows
from app.validator import validate_intake
from app.workbook_io import write_intake_workbook


class SkuNoHanRuleTest(unittest.TestCase):
    def test_only_han_is_forbidden(self):
        self.assertFalse(contains_han("CA-Café+Snowman_2P"))
        self.assertEqual(require_sku_without_han("CA-Café+Snowman_2P"), "CA-Café+Snowman_2P")
        for sku in ("CA-桌旗-01", "CA-𠀀-01"):
            with self.subTest(sku=sku), self.assertRaisesRegex(ValueError, "不能包含汉字"):
                require_sku_without_han(sku)
        with self.assertRaisesRegex(ValueError, "Parent SKU 不能包含汉字"):
            generated_child_sku("CA-桌旗", color="Red")

    def test_explicit_skus_are_checked_in_both_routes(self):
        self.assertEqual(_parent_sku({"parent_sku": "CA-Café+Set"}), "CA-Café+Set")
        self.assertEqual(_child_sku({"child_sku": "CA-Blue+2P"}, {}, 1), "CA-Blue+2P")
        with self.assertRaisesRegex(ValueError, "Parent SKU 不能包含汉字"):
            _parent_sku({"parent_sku": "CA-桌旗-Set"})
        with self.assertRaisesRegex(ValueError, "SKU 不能包含汉字"):
            _child_sku({"child_sku": "CA-桌旗-01"}, {}, 1)
        with self.assertRaisesRegex(ValueError, "Parent SKU 不能包含汉字"):
            prepare_variation_rows([{"sku": "CA-01", "parent_sku": "CA-桌旗"}], Path("/tmp/item"))

    def test_intake_and_upload_template_report_han_in_both_sku_fields(self):
        with TemporaryDirectory() as temp_dir:
            intake_path = Path(temp_dir) / "intake.xlsx"
            write_intake_workbook(intake_path, [{"sku": "CA-桌旗-01", "parent_sku": "CA-桌旗"}])
            intake_findings = validate_intake(intake_path)
            self.assertTrue({"sku", "parent_sku"}.issubset({
                item["field"] for item in intake_findings if item["severity"] == "error"
            }))

            template_path = Path(temp_dir) / "upload.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Template"
            ws.cell(5, 1).value = FIELD_NAMES["sku"]
            ws.cell(5, 2).value = FIELD_NAMES["parent_sku"]
            ws.cell(7, 1).value = "CA-桌旗-01"
            ws.cell(7, 2).value = "CA-桌旗"
            wb.save(template_path)
            findings, _ = validate_template_file(template_path)
            self.assertTrue({"SKU", "Parent SKU"}.issubset({
                item["field"] for item in findings if item["severity"] == "error"
            }))


if __name__ == "__main__":
    unittest.main()
