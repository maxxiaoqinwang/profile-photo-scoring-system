import tempfile
import unittest
from pathlib import Path

from profile_scoring.state import create_progress, load_progress, set_score


class StateTests(unittest.TestCase):
    def test_create_progress_keeps_fixed_random_order(self):
        records = [{"record_id": "r1"}, {"record_id": "r2"}, {"record_id": "r3"}]
        progress = create_progress(records, seed=7)
        self.assertEqual(sorted(progress["random_order"]), ["r1", "r2", "r3"])
        self.assertEqual(progress["scores"], {})

    def test_set_score_saves_integer_and_current_index(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "progress.json"
            progress = create_progress([{"record_id": "r1"}, {"record_id": "r2"}], seed=1)
            set_score(progress, "r1", 8, current_index=0, path=path)
            loaded = load_progress(path)
            self.assertEqual(loaded["scores"]["r1"], 8)
            self.assertEqual(loaded["current_index"], 1)

    def test_rejects_invalid_scores(self):
        progress = create_progress([{"record_id": "r1"}], seed=1)
        with self.assertRaises(ValueError):
            set_score(progress, "r1", 0, current_index=0)
        with self.assertRaises(ValueError):
            set_score(progress, "r1", 11, current_index=0)


if __name__ == "__main__":
    unittest.main()
