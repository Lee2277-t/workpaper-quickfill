"""Regression tests for the read-only 107-template remediation checklist."""

from __future__ import annotations

import importlib.util
import json
import os
import re
import subprocess
import sys
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "render_remediation_checklist.py"
CHECKLIST = ROOT / "docs" / "template-remediation-checklist.md"
ACCEPTANCE = ROOT / "workpaper_quickfill" / "subject_acceptance.json"


def _load_module():
    spec = importlib.util.spec_from_file_location("render_remediation_checklist", SCRIPT)
    if spec is None or spec.loader is None:
        raise RuntimeError("无法加载 render_remediation_checklist.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class RemediationChecklistTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.module = _load_module()
        cls.model = cls.module.build_model()
        cls.document = cls.module.render_document(cls.model)

    def _run_script(self, *args):
        return subprocess.run(
            [sys.executable, "-B", str(SCRIPT), *args],
            cwd=ROOT,
            env={
                **os.environ,
                "PYTHONIOENCODING": "utf-8",
                "PYTHONUTF8": "1",
            },
            capture_output=True,
            text=True,
            encoding="utf-8",
        )

    def test_check_exits_zero(self):
        result = self._run_script("check")
        self.assertEqual(result.returncode, 0, msg=result.stdout + result.stderr)

    def test_bucket_counts_are_exact_and_mutually_exclusive(self):
        self.assertEqual(
            self.model["bucket_counts"],
            {"P1": 0, "P2": 49, "P3": 2, "P4": 2, "P5": 5, "P6": 49},
        )
        self.assertEqual(sum(self.model["bucket_counts"].values()), 107)
        self.assertEqual(sum(self.model["bucket_error_cells"].values()), 1145)
        self.assertEqual(
            self.model["r3_counts"],
            {"P1": 5, "P2": 49, "P3": 2, "P4": 2, "P5": 5, "P6": 49},
        )
        self.assertEqual(
            {
                key: self.model["r3_counts"][key]
                - (len(self.model["promoted_p1"]) if key == "P1" else 0)
                for key in self.model["bucket_counts"]
            },
            self.model["bucket_counts"],
        )
        records = [
            record
            for bucket in self.model["buckets"].values()
            for record in bucket
        ]
        self.assertEqual(len(records), sum(self.model["bucket_counts"].values()))

    def test_blocked_template_ids_match_acceptance(self):
        acceptance = json.loads(ACCEPTANCE.read_text(encoding="utf-8"))
        templates = acceptance["templates"]
        blocked_ids = {
            template["templateId"]
            for template in templates.values()
            if template["status"] == "blocked"
        }
        full_passed_ids = {
            template["templateId"]
            for template in templates.values()
            if template["status"] == "full-passed"
        }
        records = [
            record
            for bucket in self.model["buckets"].values()
            for record in bucket
        ]
        ids = [record["templateId"] for record in records]
        self.assertEqual(len(ids), 107)
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(set(ids), blocked_ids)
        self.assertFalse(set(ids) & full_passed_ids)
        self.assertTrue(all(record["status"] == "blocked" for record in records))
        self.assertEqual(
            {record["sha256"] for record in records},
            {
                sha
                for sha, template in templates.items()
                if template["status"] == "blocked"
            },
        )

    def test_named_bucket_members(self):
        codes = {
            bucket: {record["code"] for record in records}
            for bucket, records in self.model["buckets"].items()
        }
        self.assertEqual(codes["P1"], set())
        self.assertEqual(
            {record["name"] for record in self.model["promoted_p1"]},
            {
                "I 现金流量表.xlsx",
                "EF 应收利息（新准则）.xlsx",
                "EF 应收利息（旧准则）.xlsx",
                "EG-应收股利（新准则）.xlsx",
                "EG. 应收股利（旧准则）.xlsx",
            },
        )
        self.assertTrue(
            all(record["status"] == "full-passed"
                for record in self.model["promoted_p1"])
        )
        self.assertEqual(codes["P3"], {"HI"})
        self.assertEqual(codes["P4"], {"HN", "JE"})
        self.assertEqual(codes["P5"], {"EU", "FU", "HD", "HG"})

    def test_p2_has_49_templates_and_57_error_cells(self):
        p2 = self.model["buckets"]["P2"]
        self.assertEqual(len(p2), 49)
        self.assertEqual(sum(record["errorCount"] for record in p2), 57)
        self.assertEqual(self.model["bucket_error_cells"]["P2"], 57)
        self.assertEqual(len(self.model["quote_review"]), 49)
        self.assertEqual(
            sum(row["count"] for row in self.model["quote_review"].values()),
            57,
        )
        self.assertTrue(
            all(set(record["errors"].values()) == {"#NAME?"} for record in p2)
        )

    def test_generated_text_has_no_local_absolute_paths_or_customer_data(self):
        patterns = (
            r"[A-Za-z]:\\",
            r"/Users/",
            r"/home/",
            r"\\\\Users\\\\",
        )
        for pattern in patterns:
            self.assertNotRegex(self.document, pattern)
        self.assertNotIn("ExampleUser", self.document)
        self.assertEqual(
            self.document,
            self.module.render_document(self.model),
        )

    def test_repeated_generation_is_byte_identical(self):
        first = self.module.render_document(self.module.build_model()).encode("utf-8")
        second = self.module.render_document(self.module.build_model()).encode("utf-8")
        self.assertEqual(first, second)

        first_build = self._run_script("build")
        self.assertEqual(
            first_build.returncode, 0, msg=first_build.stdout + first_build.stderr
        )
        first_bytes = CHECKLIST.read_bytes()
        second_build = self._run_script("build")
        self.assertEqual(
            second_build.returncode, 0, msg=second_build.stdout + second_build.stderr
        )
        second_bytes = CHECKLIST.read_bytes()
        self.assertEqual(first_bytes, second_bytes)
        self.assertEqual(first_bytes, first)

    def test_document_marks_p1_promotion_and_blocked_total(self):
        self.assertIn("107 份受阻模板", self.document)
        self.assertIn("0 份受阻；原 5 份已于 R11 晋升", self.document)
        self.assertIn("R11", self.document)
        self.assertIn("移出受阻清单", self.document)
        self.assertNotIn("# 112 份受阻模板", self.document)


if __name__ == "__main__":
    unittest.main()
