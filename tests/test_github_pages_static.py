import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class GithubPagesStaticTests(unittest.TestCase):
    def test_static_app_has_upload_scoring_export_and_distribution_controls(self):
        html = (ROOT / "github-pages" / "index.html").read_text(encoding="utf-8")
        self.assertIn('id="workbook-input"', html)
        self.assertIn('id="score-buttons"', html)
        self.assertIn('id="previous-button"', html)
        self.assertIn('id="next-button"', html)
        self.assertIn('id="export-button"', html)
        self.assertIn('id="reset-button"', html)
        self.assertIn('id="distribution-bars"', html)

    def test_static_app_uses_browser_excel_processing_without_server_api(self):
        js = (ROOT / "github-pages" / "app.js").read_text(encoding="utf-8")
        self.assertIn("JSZip", js)
        self.assertIn("parseWorkbook", js)
        self.assertIn("exportWorkbook", js)
        self.assertIn("localStorage", js)
        self.assertNotIn("/api/", js)
        self.assertNotIn("fetch(", js)

    def test_static_app_keeps_click_only_scoring(self):
        js = (ROOT / "github-pages" / "app.js").read_text(encoding="utf-8")
        self.assertNotIn("keydown", js)
        self.assertNotIn("keyup", js)


if __name__ == "__main__":
    unittest.main()
