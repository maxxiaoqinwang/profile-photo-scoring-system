import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class GithubPagesStaticTests(unittest.TestCase):
    def test_static_app_has_upload_scoring_export_and_distribution_controls(self):
        html = (ROOT / "github-pages" / "index.html").read_text(encoding="utf-8")
        self.assertIn('id="workbook-input"', html)
        self.assertIn('id="template-button"', html)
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
        self.assertIn("createTemplateWorkbook", js)
        self.assertIn("downloadTemplateWorkbook", js)
        self.assertIn("localStorage", js)
        self.assertNotIn("/api/", js)
        self.assertNotIn("fetch(", js)

    def test_static_app_handles_template_workbooks_without_shared_strings(self):
        js = (ROOT / "github-pages" / "app.js").read_text(encoding="utf-8")
        self.assertIn('zip.file("xl/sharedStrings.xml")', js)
        self.assertIn('cell.getAttribute("t") === "inlineStr"', js)

    def test_static_app_keeps_click_only_scoring(self):
        js = (ROOT / "github-pages" / "app.js").read_text(encoding="utf-8")
        self.assertNotIn("keydown", js)
        self.assertNotIn("keyup", js)

    def test_static_distribution_is_rendered_as_histogram(self):
        js = (ROOT / "github-pages" / "app.js").read_text(encoding="utf-8")
        css = (ROOT / "github-pages" / "styles.css").read_text(encoding="utf-8")
        self.assertIn("distribution-histogram-bar", js)
        self.assertIn(".distribution-histogram", css)
        self.assertIn(".distribution-histogram-bar", css)
        self.assertNotIn(".distribution-track", css)
        self.assertNotIn(".distribution-fill", css)


if __name__ == "__main__":
    unittest.main()
