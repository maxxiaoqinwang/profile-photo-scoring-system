import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class FrontendStaticTests(unittest.TestCase):
    def test_scoring_shell_has_required_controls(self):
        html = (ROOT / "web" / "index.html").read_text(encoding="utf-8")
        self.assertIn('id="score-buttons"', html)
        self.assertIn('id="previous-button"', html)
        self.assertIn('id="next-button"', html)
        self.assertIn('id="export-button"', html)
        self.assertIn('id="template-button"', html)
        self.assertIn('id="distribution-bars"', html)
        self.assertIn('id="distribution-total"', html)

    def test_app_js_does_not_register_keyboard_shortcuts(self):
        js = (ROOT / "web" / "app.js").read_text(encoding="utf-8")
        self.assertNotIn("keydown", js)
        self.assertNotIn("keyup", js)

    def test_app_js_renders_live_score_distribution(self):
        js = (ROOT / "web" / "app.js").read_text(encoding="utf-8")
        self.assertIn("function scoreDistribution()", js)
        self.assertIn("function renderDistribution()", js)
        self.assertIn("distribution-histogram-bar", js)

    def test_local_app_has_template_download_handler(self):
        js = (ROOT / "web" / "app.js").read_text(encoding="utf-8")
        self.assertIn("downloadTemplateWorkbook", js)
        self.assertIn("/api/template", js)

    def test_distribution_is_rendered_as_histogram(self):
        css = (ROOT / "web" / "styles.css").read_text(encoding="utf-8")
        self.assertIn(".distribution-histogram", css)
        self.assertIn(".distribution-histogram-bar", css)
        self.assertNotIn(".distribution-track", css)
        self.assertNotIn(".distribution-fill", css)


if __name__ == "__main__":
    unittest.main()
