"""Regression tests for the read-only template-maintainer defect pack."""

from __future__ import annotations

import importlib.util
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "render_maintainer_pack.py"
PACK = ROOT / "docs" / "maintainer-defect-pack.md"
EVIDENCE = ROOT / "docs" / "maintainer-defects-evidence.json"
REVIEW = ROOT / "docs" / "broken-ref-review.md"
BLANK_ERRORS = ROOT / "workpaper_quickfill" / "blank_errors.json"
ACCEPTANCE = ROOT / "workpaper_quickfill" / "subject_acceptance.json"
LAYOUTS = ROOT / "workpaper_quickfill" / "subject_layouts.json"


def _load_module():
    spec = importlib.util.spec_from_file_location("render_maintainer_pack", SCRIPT)
    if spec is None or spec.loader is None:
        raise RuntimeError("无法加载 render_maintainer_pack.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class MaintainerPackTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.module = _load_module()
        cls.model = cls.module.build_model()
        cls.document = cls.module.render_document(cls.model)
        cls.blank_errors = json.loads(BLANK_ERRORS.read_text(encoding="utf-8"))
        cls.acceptance = json.loads(ACCEPTANCE.read_text(encoding="utf-8"))
        cls.layouts = json.loads(LAYOUTS.read_text(encoding="utf-8"))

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

    def _errors_for(self, template_id):
        for sha, mapping in self.blank_errors.items():
            if sha.startswith(template_id):
                return mapping
        return {}

    def _tampered(self, mutate):
        evidence = json.loads(EVIDENCE.read_text(encoding="utf-8"))
        mutate(evidence)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "evidence.json"
            path.write_text(json.dumps(evidence, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError):
                self.module.build_model(evidence_path=path)

    def _cluster(self, evidence, cluster_id):
        for cluster in evidence["forensicDiagnoses"]["clusters"]:
            if cluster["id"] == cluster_id:
                return cluster
        raise AssertionError(cluster_id)

    def test_check_exits_zero_and_document_is_current(self):
        result = self._run_script("check")
        self.assertEqual(result.returncode, 0, msg=result.stdout + result.stderr)
        self.assertIn("[maintainer-pack] check OK", result.stdout)

    def test_broken_refs_close_to_review_34_77_57_20(self):
        review = self.module.parse_broken_ref_review(REVIEW.read_text(encoding="utf-8"))
        self.assertEqual(review["templates"], 34)
        self.assertEqual(review["locations"], 77)
        self.assertEqual(review["actual"], 57)
        self.assertEqual(review["latent"], 20)
        summary = self.model["brokenRefPatterns"]["summary"]
        self.assertEqual(
            summary,
            {
                "templates": 34,
                "locations": 77,
                "actual": 57,
                "latent": 20,
                "formulaRefTokens": 94,
            },
        )
        counts = [
            (pattern["id"], pattern["count"], pattern["actual"], pattern["latent"])
            for pattern in self.model["brokenRefPatterns"]["patterns"]
        ]
        self.assertEqual(
            counts,
            [
                ("confirmation-control-d38", 19, 19, 0),
                ("directory-index-other", 13, 13, 0),
                ("alternative-key-test-c28", 7, 7, 0),
                ("bad-debt-reversal", 7, 7, 0),
                ("disclosure-trial-balance", 22, 10, 12),
                ("je-program-h35-h38", 4, 0, 4),
                ("construction-contract-d80-g80", 4, 0, 4),
                ("aging-analysis-o24", 1, 1, 0),
            ],
        )
        self.assertEqual(sum(item[1] for item in counts), 77)
        self.assertEqual(sum(item[2] for item in counts), 57)
        self.assertEqual(sum(item[3] for item in counts), 20)

    def test_actual_refs_and_vlookup_refs_reproduce_in_blank_errors(self):
        actual_locations = []
        latent_locations = []
        for pattern in self.model["brokenRefPatterns"]["patterns"]:
            for cell in pattern["cells"]:
                errors = self._errors_for(cell["templateId"])
                if cell["classification"] == "actual":
                    actual_locations.append(cell["location"])
                    self.assertEqual(errors.get(cell["location"]), "#REF!", cell["location"])
                else:
                    latent_locations.append(cell["location"])
                    self.assertNotEqual(errors.get(cell["location"]), "#REF!", cell["location"])
        self.assertEqual(len(actual_locations), 57)
        self.assertEqual(len(latent_locations), 20)

        vlookup_locations = []
        for item in self.model["vlookupOutOfBounds"]["templates"]:
            errors = self._errors_for(item["templateId"])
            for cell in item["cells"]:
                vlookup_locations.append(cell["location"])
                self.assertEqual(errors.get(cell["location"]), "#REF!", cell["location"])
                self.assertIn("VLOOKUP(", cell["formula"].upper())
        self.assertEqual(len(vlookup_locations), 26)
        self.assertEqual(
            {
                item["code"]: len(item["cells"])
                for item in self.model["vlookupOutOfBounds"]["templates"]
            },
            {"FF": 14, "HK": 5, "HO": 7},
        )

    def test_sum_range_and_xll_notes_are_complete(self):
        live = self.model["sumRangeTruncated"]["liveTemplates"]
        self.assertEqual(
            {item["code"]: item["count"] for item in live},
            {
                "FB": 9,
                "FG": 2,
                "HL": 4,
                "KK": 10,
                "HQ": 1,
                "EH": 6,
                "EQ": 4,
                "EU": 2,
                "KJ": 4,
                "KF": 4,
                "EI3": 16,
            },
        )
        self.assertEqual(sum(item["count"] for item in live), 62)
        self.assertEqual(len(live), 11)
        for item in live:
            self.assertEqual(item["evidenceBatch"] in (
                "r12_p2_49_live_results.json",
                "r12_tier1_8_live_proof.json",
                "r13_live_results.json",
            ), True)
            keys = []
            for finding in item["findings"]:
                self.assertRegex(finding["sumRange"], r"^[A-Z]+\d+:[A-Z]+\d+$")
                self.assertTrue(finding["missedRows"])
                keys.append((finding["location"], finding["sumRange"]))
            self.assertEqual(len(keys), len(set(keys)), item["code"])
            self.assertEqual(item["count"], len(keys), item["code"])
        by_code = {item["code"]: item for item in live}
        # FB is a real failed live record: checks.sumRanges=false and
        # passed=false.  The old note claiming passed=true was wrong and must
        # not reappear in the rendered document.
        fb = by_code["FB"]
        self.assertIs(fb["passed"], False)
        self.assertEqual(fb["exitCode"], 1)
        self.assertIs(fb["checks"]["sumRanges"], False)
        self.assertEqual(fb["count"], 9)
        self.assertNotIn("FB 在实测记录中", self.document)
        self.assertNotIn("`passed=true` 且 `checks.sumRanges=true`", self.document)
        # One cell carrying two different SUM ranges must keep both findings.
        for code, location, sum_ranges in (
            ("KF", "调整分录汇总!F37", {"F35:F35", "G35:G35"}),
            ("KF", "调整分录汇总!H37", {"H35:H35", "I35:I35"}),
            ("EI3", "调整分录汇总!F10", {"F13:F34", "G13:G34"}),
            ("EI3", "调整分录汇总!H10", {"H13:H34", "I13:I34"}),
        ):
            matched = [
                finding
                for finding in by_code[code]["findings"]
                if finding["location"] == location
            ]
            self.assertEqual({finding["sumRange"] for finding in matched}, sum_ranges, location)
        for code, batch in (
            ("EU", "r13_live_results.json"),
            ("KJ", "r13_live_results.json"),
            ("KF", "r13_live_results.json"),
            ("EI3", "r13_live_results.json"),
        ):
            self.assertEqual(by_code[code]["evidenceBatch"], batch)
            self.assertIs(by_code[code]["passed"], False)
            self.assertIs(by_code[code]["checks"]["sumRanges"], False)
        historical = self.model["sumRangeTruncated"]["historicalKnown"]
        self.assertEqual(
            [(item["code"], item["count"]) for item in historical],
            [("HN", 2)],
        )
        self.assertEqual(
            [finding["location"] for finding in historical[0]["findings"]],
            ["基本每股收益!C29", "基本每股收益!D29"],
        )

        note = self.model["xllDownstreamNotes"]["notes"][0]
        self.assertEqual(note["code"], "HJ")
        self.assertEqual(note["upstreamFunction"], "_xll.cw_mapdesc")
        self.assertEqual(note["upstreamRange"], "D38:D46,D49")
        self.assertEqual(note["derivedRange"], "B38:B46,B49")
        self.assertEqual(len(note["lookupCells"]), 5)
        self.assertEqual(len(note["upstreamCells"]), 10)
        self.assertEqual(len(note["derivedCells"]), 10)
        errors = self._errors_for(note["templateId"])
        for cell in note["lookupCells"]:
            self.assertEqual(errors.get(cell["location"]), "#N/A")
        for cell in note["upstreamCells"]:
            self.assertEqual(errors.get(cell["location"]), "#NAME?")
            self.assertIn("_xll.cw_mapdesc", cell["formula"])

    def test_template_ids_resolve_against_acceptance_and_layouts(self):
        acceptance_by_tid = {
            record["templateId"]: (sha, record)
            for sha, record in self.acceptance["templates"].items()
        }
        template_metas = []
        for pattern in self.model["brokenRefPatterns"]["patterns"]:
            template_metas.extend(pattern["cells"])
        template_metas.extend(self.model["brokenRefPatterns"]["templates"])
        template_metas.extend(self.model["vlookupOutOfBounds"]["templates"])
        template_metas.extend(self.model["sumRangeTruncated"]["liveTemplates"])
        template_metas.extend(self.model["sumRangeTruncated"]["historicalKnown"])
        template_metas.extend(self.model["xllDownstreamNotes"]["notes"])
        for cluster in self.model["forensicDiagnoses"]["clusters"]:
            template_metas.extend(cluster["templates"])
            template_metas.extend(cluster.get("healthySiblingExamples", []))
        checked = set()
        for meta in template_metas:
            tid = meta["templateId"]
            self.assertIn(tid, acceptance_by_tid)
            sha, record = acceptance_by_tid[tid]
            self.assertEqual(record["code"], meta["code"])
            self.assertEqual(record["name"], meta["name"])
            self.assertIn(sha, self.layouts)
            self.assertEqual(self.layouts[sha]["code"], meta["code"])
            self.assertEqual(self.layouts[sha]["name"], meta["name"])
            checked.add(tid)
        # 50 templates from the original four defect sections plus EA 新 from the
        # D38 healthy-sibling examples; EC 新 / ED 新 / HJ were already checked.
        self.assertEqual(len(checked), 51)

    def test_forensic_diagnoses_close_to_registered_patterns_and_vlookup(self):
        clusters = self.model["forensicDiagnoses"]["clusters"]
        self.assertEqual(
            [cluster["id"] for cluster in clusters],
            [
                "c28-merged-slave-ghost",
                "d38-confirmation-index-label",
                "eb-ki-custody-index-label",
                "vlookup-deleted-mapping-col",
            ],
        )
        self.assertEqual(
            self.model["forensicDiagnoses"]["summary"],
            {"clusters": 4, "templates": 28, "templateEntries": 32},
        )
        by_id = {cluster["id"]: cluster for cluster in clusters}
        patterns = {
            pattern["id"]: pattern
            for pattern in self.model["brokenRefPatterns"]["patterns"]
        }

        def pattern_ids(pattern_id):
            return {cell["templateId"] for cell in patterns[pattern_id]["cells"]}

        c28 = by_id["c28-merged-slave-ghost"]
        self.assertEqual((c28["count"], c28["locationCount"]), (7, 7))
        self.assertEqual(
            {item["templateId"] for item in c28["templates"]},
            pattern_ids("alternative-key-test-c28"),
        )
        d38 = by_id["d38-confirmation-index-label"]
        self.assertEqual((d38["count"], d38["locationCount"]), (19, 19))
        self.assertEqual(
            {item["templateId"] for item in d38["templates"]},
            pattern_ids("confirmation-control-d38"),
        )
        ebki = by_id["eb-ki-custody-index-label"]
        self.assertEqual((ebki["count"], ebki["locationCount"]), (3, 3))
        self.assertEqual(
            {item["templateId"] for item in ebki["templates"]},
            {"31ad68ad2114", "8d89a0fc3bd3", "a9cb8320bf22"},
        )
        single_counts = {
            item["templateId"]: item["count"]
            for item in self.model["brokenRefPatterns"]["templates"]
        }
        directory_ids = pattern_ids("directory-index-other")
        for item in ebki["templates"]:
            self.assertIn(item["templateId"], directory_ids)
            self.assertEqual(single_counts[item["templateId"]], 1)
        vlookup = by_id["vlookup-deleted-mapping-col"]
        self.assertEqual((vlookup["count"], vlookup["locationCount"]), (3, 26))
        vlookup_source = {
            item["templateId"]: item
            for item in self.model["vlookupOutOfBounds"]["templates"]
        }
        self.assertEqual(
            {item["templateId"] for item in vlookup["templates"]},
            set(vlookup_source),
        )
        for item in vlookup["templates"]:
            source = vlookup_source[item["templateId"]]
            self.assertEqual(item["count"], source["count"])
            self.assertEqual(item["count"], len(source["cells"]))
            self.assertEqual(item["locations"], source["locations"])
            self.assertEqual(item["tableArrayColumns"], 1)
            self.assertEqual(item["colIndexNum"], 2)

    def test_forensic_facts_and_healthy_siblings(self):
        clusters = {
            cluster["id"]: cluster
            for cluster in self.model["forensicDiagnoses"]["clusters"]
        }
        merged = {"5798edc01132", "2c4ce1df20b2"}
        for item in clusters["c28-merged-slave-ghost"]["templates"]:
            self.assertEqual(item["mergedRange"], "A28:C28")
            self.assertEqual(
                (item["masterCell"], item["masterLabel"]), ("A28", "四、期末余额")
            )
            self.assertEqual(
                (item["ghostCell"], item["ghostFormula"]), ("C28", "=C5+#REF!-#REF!")
            )
            self.assertEqual(item["intactVisibleCell"], "D28")
            if item["templateId"] in merged:
                self.assertEqual(item["intactVisibleFormula"], "=D5-D6+D16")
                self.assertEqual(item["intactMergedRange"], "D28:E28")
            else:
                self.assertEqual(item["intactVisibleFormula"], "=D5+D6-D16")
                self.assertIsNone(item["intactMergedRange"])

        d38 = clusters["d38-confirmation-index-label"]
        healthy = {
            item["templateId"]: item for item in d38["healthySiblingExamples"]
        }
        self.assertEqual(
            {tid: item["indexValue"] for tid, item in healthy.items()},
            {
                "40514c3e6e3b": "EA3-1-3",
                "a5b068510087": "EC5-4",
                "79cb972762db": "ED3-4",
            },
        )
        for item in healthy.values():
            self.assertEqual(
                (item["indexKind"], item["directorySheet"], item["directoryEntry"]),
                ("纯文本索引号", "目录", "发函情况表"),
            )
            self.assertNotEqual(
                self._errors_for(item["templateId"]).get(item["location"]), "#REF!"
            )

        vlookup_healthy = clusters["vlookup-deleted-mapping-col"][
            "healthySiblingExamples"
        ][0]
        self.assertEqual(vlookup_healthy["templateId"], "9769a3f7c95a")
        self.assertEqual(
            (
                vlookup_healthy["tableArray"],
                vlookup_healthy["tableArrayColumns"],
                vlookup_healthy["colIndexNum"],
            ),
            ("$B$38:$C$50", 2, 2),
        )
        self.assertEqual(
            (vlookup_healthy["mappingColumn"], vlookup_healthy["mappingColumnLabel"]),
            ("C", "映射号"),
        )

        ebki = clusters["eb-ki-custody-index-label"]
        self.assertIn("(6) 对在外保管的…应查阅有关保管的文件", ebki["procedureText"])
        nearby = {
            "31ad68ad2114": ("F31:F32", "=目录!$D$44", "EB7"),
            "8d89a0fc3bd3": ("F30:F31", "=目录!$D$41", "EB.7"),
            "a9cb8320bf22": ("F31:F32", "=目录!$D$43", "KI7"),
        }
        for item in ebki["templates"]:
            self.assertEqual(item["lowerPlainTextIndex"], "AC10-3")
            self.assertEqual(
                (
                    item["upperIndexRange"],
                    item["upperIndexFormula"],
                    item["upperIndexTarget"],
                ),
                nearby[item["templateId"]],
            )

    def test_single_point_high_leverage_groups_cover_count_one_templates(self):
        groups = self.module.single_point_high_leverage_groups(self.model)
        expected = {
            item["templateId"]
            for item in self.model["brokenRefPatterns"]["templates"]
            if item["count"] == 1
        }
        flattened = [
            entry["templateId"] for group in groups for entry in group["templates"]
        ]
        self.assertEqual(len(flattened), len(set(flattened)))
        self.assertEqual(set(flattened), expected)
        self.assertEqual(len(flattened), 22)
        self.assertEqual(
            {group["id"]: len(group["templates"]) for group in groups},
            {
                "c28-merged-slave-ghost": 1,
                "d38-confirmation-index-label": 14,
                "eb-ki-custody-index-label": 3,
                "directory-index-other": 3,
                "bad-debt-reversal": 1,
            },
        )
        section = self.document.split("### 5.2", 1)[1].split("### 5.3", 1)[0]
        for template_id in expected:
            self.assertIn(template_id, section)
        self.assertIn("单点模板合计：22 份", section)
        self.assertIn("改1格即可清零该模板全部 #REF!", section)

    def test_section_5_forensic_diagnosis_rendering(self):
        self.assertIn("## 5. 精确法医诊断与高杠杆源头修复指引", self.document)
        self.assertIn("### 5.1 四大聚类精确根因表", self.document)
        self.assertIn(
            "### 5.2 单点 #REF! 高杠杆优先修复清单（改1格即可清零该模板全部 #REF!）",
            self.document,
        )
        self.assertIn("### 5.3 修复与复验纪律", self.document)
        self.assertIn("## 6. 生成与校验", self.document)
        for cluster_id in (
            "c28-merged-slave-ghost",
            "d38-confirmation-index-label",
            "eb-ki-custody-index-label",
            "vlookup-deleted-mapping-col",
        ):
            self.assertIn(cluster_id, self.document)
        for text in (
            "A28:C28",
            "四、期末余额",
            "=C5+#REF!-#REF!",
            "=D5+D6-D16",
            "=D5-D6+D16",
            "D28:E28",
            "EA3-1-3",
            "EC5-4",
            "ED3-4",
            "发函情况表",
            "AC10-3",
            "映射号",
            "不自动删改公式",
            "不自动猜行",
            "严禁为通过而降低审核门禁",
        ):
            self.assertIn(text, self.document)

    def test_repeated_generation_is_byte_identical(self):
        first = self.module.render_document(self.module.build_model()).encode("utf-8")
        second = self.module.render_document(self.module.build_model()).encode("utf-8")
        self.assertEqual(first, second)

        first_build = self._run_script("build")
        self.assertEqual(
            first_build.returncode, 0, msg=first_build.stdout + first_build.stderr
        )
        first_bytes = PACK.read_bytes()
        second_build = self._run_script("build")
        self.assertEqual(
            second_build.returncode, 0, msg=second_build.stdout + second_build.stderr
        )
        self.assertEqual(first_bytes, PACK.read_bytes())
        self.assertEqual(first_bytes, first)

    def test_tampered_evidence_fails_validation(self):
        cases = [
            ("schema version", lambda data: data.__setitem__("schemaVersion", 2)),
            (
                "broken summary",
                lambda data: data["brokenRefPatterns"]["summary"].__setitem__("locations", 76),
            ),
            (
                "pattern count",
                lambda data: data["brokenRefPatterns"]["patterns"][0].__setitem__("count", 18),
            ),
            (
                "pattern cell classification",
                lambda data: data["brokenRefPatterns"]["patterns"][0]["cells"][0].__setitem__(
                    "classification", "latent"
                ),
            ),
            (
                "template id",
                lambda data: data["vlookupOutOfBounds"]["templates"][0].__setitem__(
                    "templateId", "000000000000"
                ),
            ),
            (
                "vlookup location",
                lambda data: data["vlookupOutOfBounds"]["templates"][0]["cells"][0].__setitem__(
                    "location", "审定表!A1"
                ),
            ),
            (
                "xll lookup location",
                lambda data: data["xllDownstreamNotes"]["notes"][0]["lookupCells"][0].__setitem__(
                    "location", "审定表!A1"
                ),
            ),
            (
                "duplicate sum range key",
                lambda data: data["sumRangeTruncated"]["liveTemplates"][0]["findings"].__setitem__(
                    1, dict(data["sumRangeTruncated"]["liveTemplates"][0]["findings"][0])
                ),
            ),
        ]
        for name, mutate in cases:
            with self.subTest(name=name):
                self._tampered(mutate)

    def test_tampered_forensic_diagnoses_fails_validation(self):
        cases = [
            (
                "delete one c28 template",
                lambda data: self._cluster(data, "c28-merged-slave-ghost")[
                    "templates"
                ].pop(),
            ),
            (
                "c28 count",
                lambda data: self._cluster(data, "c28-merged-slave-ghost").__setitem__(
                    "count", 6
                ),
            ),
            (
                "c28 ghost formula",
                lambda data: self._cluster(data, "c28-merged-slave-ghost")["templates"][
                    0
                ].__setitem__("ghostFormula", "=C5"),
            ),
            (
                "c28 intact visible formula",
                lambda data: self._cluster(data, "c28-merged-slave-ghost")["templates"][
                    0
                ].__setitem__("intactVisibleFormula", "=D5-D6+D16"),
            ),
            (
                "d38 healthy index value",
                lambda data: self._cluster(data, "d38-confirmation-index-label")[
                    "healthySiblingExamples"
                ][0].__setitem__("indexValue", "EA3-1-4"),
            ),
            (
                "d38 healthy template id",
                lambda data: self._cluster(data, "d38-confirmation-index-label")[
                    "healthySiblingExamples"
                ][0].__setitem__("templateId", "9516606c7898"),
            ),
            (
                "d38 broken template removed",
                lambda data: self._cluster(data, "d38-confirmation-index-label")[
                    "templates"
                ].pop(),
            ),
            (
                "d38 template classification",
                lambda data: self._cluster(data, "d38-confirmation-index-label")[
                    "templates"
                ][0].__setitem__("classification", "latent"),
            ),
            (
                "ebki upper index target",
                lambda data: self._cluster(data, "eb-ki-custody-index-label")[
                    "templates"
                ][0].__setitem__("upperIndexTarget", "EB8"),
            ),
            (
                "ebki procedure text",
                lambda data: self._cluster(data, "eb-ki-custody-index-label").__setitem__(
                    "procedureText", "其他条文"
                ),
            ),
            (
                "vlookup count",
                lambda data: self._cluster(data, "vlookup-deleted-mapping-col")[
                    "templates"
                ][0].__setitem__("count", 13),
            ),
            (
                "vlookup healthy table array",
                lambda data: self._cluster(data, "vlookup-deleted-mapping-col")[
                    "healthySiblingExamples"
                ][0].__setitem__("tableArray", "$B$38:$B$50"),
            ),
            (
                "forensic summary",
                lambda data: data["forensicDiagnoses"]["summary"].__setitem__(
                    "templates", 27
                ),
            ),
        ]
        for name, mutate in cases:
            with self.subTest(name=name):
                self._tampered(mutate)

    def test_no_absolute_paths_or_external_path_dependencies(self):
        # Build these guard markers at runtime so this test file itself does
        # not contain a literal local path or client identifier.
        patterns = (
            "[A-Za-z]" + ":" + "\\\\",
            "/" + "Users" + "/",
            "/" + "home" + "/",
            "wqf-" + "agy-orders",
            "立" + "信",
        )
        for pattern in patterns:
            self.assertNotRegex(self.document, pattern)
            self.assertNotRegex(EVIDENCE.read_text(encoding="utf-8"), pattern)
        self.assertNotIn("李" + "家" + "杰", self.document)
        source = SCRIPT.read_text(encoding="utf-8")
        for forbidden in (
            "D" + ":\\",
            "/" + "Users" + "/",
            "/" + "home" + "/",
            "wqf-" + "agy-orders",
            "立" + "信",
            "openpyxl",
            "win32com",
        ):
            self.assertNotIn(forbidden, source)
        for name in (
            "EVIDENCE_PATH",
            "BROKEN_REF_REVIEW_PATH",
            "BLANK_ERRORS_PATH",
            "ACCEPTANCE_PATH",
            "LAYOUTS_PATH",
            "PACK_PATH",
        ):
            path = getattr(self.module, name)
            self.assertTrue(path.resolve().is_relative_to(ROOT.resolve()), name)

    def test_document_has_four_defect_sections_and_fence(self):
        self.assertIn("## 1. 公式级 `#REF!` 共享模式", self.document)
        self.assertIn("## 2. VLOOKUP 列序号越界 `#REF!`", self.document)
        self.assertIn("## 3. 求和范围截断", self.document)
        self.assertIn("## 4. `_xll` 下游 VLOOKUP `#N/A` 说明", self.document)
        self.assertIn("57 实际 + 20 潜在", self.document)
        self.assertIn(
            "FB / FG / HL / KK / HQ / EH 新 / EQ / EU / KJ / KF / EI3",
            self.document,
        )
        self.assertIn("11 份 / 62 处", self.document)
        self.assertNotIn("FB 在实测记录中", self.document)
        self.assertIn("D38:D46,D49", self.document)
        self.assertIn("严禁", self.document)


if __name__ == "__main__":
    unittest.main()
