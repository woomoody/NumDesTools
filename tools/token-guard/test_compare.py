import json
import unittest

import compare


SAMPLE = {
    "result": "第 500 行是 TOKEN_ANCHOR_42",
    "num_turns": 3,
    "usage": {
        "input_tokens": 10,
        "output_tokens": 20,
        "cache_read_input_tokens": 300,
        "cache_creation_input_tokens": 40,
    },
}


class ParseResultTest(unittest.TestCase):
    def test_total_tokens_sums_all_usage_fields(self):
        r = compare.parse_result(json.dumps(SAMPLE))
        self.assertEqual(r["total_tokens"], 370)

    def test_turns_taken_from_num_turns(self):
        r = compare.parse_result(json.dumps(SAMPLE))
        self.assertEqual(r["turns"], 3)

    def test_correct_when_expected_answer_in_result(self):
        r = compare.parse_result(json.dumps(SAMPLE), expected="TOKEN_ANCHOR_42")
        self.assertTrue(r["correct"])

    def test_incorrect_when_expected_answer_missing(self):
        r = compare.parse_result(json.dumps(SAMPLE), expected="TOKEN_ANCHOR_99")
        self.assertFalse(r["correct"])

    def test_missing_usage_counts_as_zero(self):
        r = compare.parse_result(json.dumps({"result": "x", "num_turns": 1}))
        self.assertEqual(r["total_tokens"], 0)

    def test_bad_json_raises(self):
        with self.assertRaises(ValueError):
            compare.parse_result("not json")


class RunnerModeTest(unittest.TestCase):
    def test_mode_env_is_passed_to_claude(self):
        import os
        from unittest import mock
        import run_compare

        captured = {}

        def fake_run(args, **kwargs):
            captured["env"] = kwargs.get("env")
            return mock.Mock(stdout=json.dumps({"result": "x", "num_turns": 1, "usage": {}}))

        with mock.patch("run_compare.subprocess.run", side_effect=fake_run):
            with mock.patch.dict(os.environ, {}):
                run_compare.run_once("p", None, mode="advise")
        self.assertEqual(captured["env"]["TOKEN_GUARD_MODE"], "advise")


class SummarizeTest(unittest.TestCase):
    def test_mean_tokens_and_correct_rate(self):
        runs = [
            {"total_tokens": 100, "turns": 2, "correct": True},
            {"total_tokens": 300, "turns": 4, "correct": True},
            {"total_tokens": 200, "turns": 3, "correct": False},
        ]
        s = compare.summarize(runs)
        self.assertEqual(s["mean_tokens"], 200)
        self.assertEqual(s["mean_turns"], 3)
        self.assertAlmostEqual(s["correct_rate"], 2 / 3)


if __name__ == "__main__":
    unittest.main()
