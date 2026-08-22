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

    def test_app_js_does_not_register_keyboard_shortcuts(self):
        js = (ROOT / "web" / "app.js").read_text(encoding="utf-8")
        self.assertNotIn("keydown", js)
        self.assertNotIn("keyup", js)


if __name__ == "__main__":
    unittest.main()
