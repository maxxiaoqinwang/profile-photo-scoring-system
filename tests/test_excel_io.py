import tempfile
import unittest
from pathlib import Path

import openpyxl

from profile_scoring.config import SOURCE_WORKBOOK
from profile_scoring.config import ANSWER_COLUMN, IMAGE_ID_COLUMN, IMAGE_NAME_COLUMN
from profile_scoring.excel_io import build_manifest, create_template_workbook, export_scores


class ExcelIoTests(unittest.TestCase):
    @unittest.skipUnless(SOURCE_WORKBOOK.exists(), "source workbook not present")
    def test_manifest_excludes_example_and_preserves_ids(self):
        with tempfile.TemporaryDirectory() as tmp:
            manifest = build_manifest(SOURCE_WORKBOOK, Path(tmp) / "images")
            self.assertGreater(len(manifest), 700)
            self.assertNotIn("Example", {row["image_id"] for row in manifest})
            self.assertTrue(Path(manifest[0]["image_file"]).exists())
            self.assertIsInstance(manifest[0]["excel_row"], int)

    @unittest.skipUnless(SOURCE_WORKBOOK.exists(), "source workbook not present")
    def test_export_writes_scored_rows_and_keeps_unscored_blank(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            manifest = build_manifest(SOURCE_WORKBOOK, tmp_path / "images")
            output = tmp_path / "out.xlsx"
            first = manifest[0]
            export_scores(SOURCE_WORKBOOK, output, manifest, {first["record_id"]: 7})
            wb = openpyxl.load_workbook(output, data_only=False)
            ws = wb["Sample1"]
            self.assertEqual(ws.cell(row=first["excel_row"], column=4).value, 7)
            second = manifest[1]
            self.assertIsNone(ws.cell(row=second["excel_row"], column=4).value)

    def test_template_workbook_uses_expected_scoring_layout(self):
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "template.xlsx"
            create_template_workbook(output)

            wb = openpyxl.load_workbook(output)
            ws = wb["Sample1"]
            headers = [cell.value for cell in ws[2][:4]]

            self.assertEqual(headers, [IMAGE_NAME_COLUMN, IMAGE_ID_COLUMN, "Image", ANSWER_COLUMN])
            self.assertIn("keep this header row", ws["A1"].value)
            self.assertEqual(ws["A3"].value, "example_profile.jpg")
            self.assertEqual(ws["B3"].value, "Example")
            self.assertIsNone(ws["D3"].value)


if __name__ == "__main__":
    unittest.main()
