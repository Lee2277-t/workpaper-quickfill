import io
import json
import unittest
from contextlib import redirect_stdout
from unittest import mock

from workpaper_quickfill import cli


FILL_ARGS = ["fill", "--template", "t.docx", "--data", "d.xlsx", "--out", "out"]


class CliCompactTests(unittest.TestCase):
    def _run(self, argv, payload, code=0):
        with mock.patch.object(cli, "dispatch", return_value=(payload, code)):
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                rc = cli.main(argv)
        return rc, stdout.getvalue()

    def test_compact_drops_steps_and_minifies(self):
        payload = {
            "command": "fill",
            "passed": True,
            "fill": {"attempted": True},
            "assessment": {
                "schema": "wqf.assessment.v1",
                "status": "clean",
                "steps": [{"id": "step-1", "detail": "x" * 1000}],
                "counts": {"passed": 1},
            },
        }
        rc, text = self._run([*FILL_ARGS, "--compact"], payload)
        self.assertEqual(rc, 0)
        parsed = json.loads(text)
        self.assertNotIn("steps", parsed["assessment"])
        self.assertEqual(parsed["assessment"]["status"], "clean")
        self.assertEqual(parsed["assessment"]["counts"], {"passed": 1})
        self.assertEqual(parsed["fill"], {"attempted": True})
        self.assertEqual(text.count("\n"), 1)
        self.assertTrue(text.endswith("\n"))

    def test_batch_summary_preserves_exit_code_and_failure(self):
        payload = {"command": "fill-batch", "passed": False, "exitCode": 1,
                   "total": 1, "passedCount": 0, "failedCount": 1,
                   "results": [{"passed": False, "exitCode": 1,
                                "failures": [{"type": "excel_verification_failed"}],
                                "verificationCommand": ["private-path"]}]}
        args = ["fill-batch", "--manifest", "jobs.json"]
        for flags in (["--summary"], ["--summary", "--compact"]):
            rc, output = self._run(args + flags, payload, code=1)
            self.assertEqual(rc, 1)
            self.assertEqual(len(output.splitlines()), 1)
            self.assertIn("excel_verification_failed", output)
            self.assertNotIn("private-path", output)
            self.assertFalse(json.loads(output)["passed"])
        _, full = self._run(args, payload, code=1)
        self.assertEqual(json.loads(full), payload)
        self.assertIn("private-path", full)

    def test_subjects_compact_preserves_all_fields(self):
        payload = {"command": "subjects", "acceptance": {"status": "blocked"},
                   "blankRecalcErrors": {"表 !C3": "#REF!"}, "tables": {"表 ": {}}}
        for args in (["subjects"], ["subjects", "--template", "a.xlsx"]):
            rc, text = self._run([*args, "--compact"], payload)
            self.assertEqual(rc, 0)
            self.assertEqual(json.loads(text), payload)
            self.assertEqual(text.count("\n"), 1)

    def test_default_keeps_steps_and_pretty_prints(self):
        payload = {"command": "fill", "assessment": {"status": "clean", "steps": [{"id": "step-1"}]}}
        rc, text = self._run(FILL_ARGS, payload)
        self.assertEqual(rc, 0)
        parsed = json.loads(text)
        self.assertEqual(parsed["assessment"]["steps"], [{"id": "step-1"}])
        self.assertIn('\n  "command"', text)

    def test_compact_preserves_exit_code_and_does_not_mutate_payload(self):
        original = {"passed": False, "assessment": {"steps": [{"id": "step-1"}]}}
        rc, text = self._run([*FILL_ARGS, "--compact"], original, code=1)
        self.assertEqual(rc, 1)
        self.assertEqual(json.loads(text)["assessment"], {})
        self.assertEqual(original["assessment"]["steps"], [{"id": "step-1"}])


if __name__ == "__main__":
    unittest.main()
