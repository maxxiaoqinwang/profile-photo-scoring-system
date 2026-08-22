import unittest

from profile_scoring.server import clamp_index, export_filename, parse_score_payload, template_filename


class ServerHelperTests(unittest.TestCase):
    def test_parse_score_payload_accepts_valid_click_score(self):
        record_id, score, current_index = parse_score_payload(
            {"record_id": "row-4", "score": 10, "current_index": 3}
        )
        self.assertEqual(record_id, "row-4")
        self.assertEqual(score, 10)
        self.assertEqual(current_index, 3)

    def test_parse_score_payload_rejects_invalid_score(self):
        with self.assertRaises(ValueError):
            parse_score_payload({"record_id": "row-4", "score": 0, "current_index": 3})
        with self.assertRaises(ValueError):
            parse_score_payload({"record_id": "row-4", "score": "10", "current_index": 3})

    def test_clamp_index_stays_in_random_order_bounds(self):
        self.assertEqual(clamp_index(-2, total=10), 0)
        self.assertEqual(clamp_index(12, total=10), 9)
        self.assertEqual(clamp_index(4, total=10), 4)
        self.assertEqual(clamp_index(4, total=0), 0)

    def test_export_filename_contains_progress_counts_and_timestamp(self):
        name = export_filename(scored=100, total=800, timestamp="20260822-1530")
        self.assertEqual(name, "scored-progress-100-of-800-20260822-1530.xlsx")

    def test_template_filename_is_stable(self):
        self.assertEqual(template_filename(), "profile-photo-scoring-template.xlsx")


if __name__ == "__main__":
    unittest.main()
