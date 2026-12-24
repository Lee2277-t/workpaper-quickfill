import io
import json
import struct
import tempfile
import unittest
import zlib
from contextlib import redirect_stdout
from pathlib import Path

import openpyxl

from test_batch_fill import VERIFIER
from workpaper_quickfill import cli


def _png_bytes(rgb: tuple[int, int, int]) -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    idat = zlib.compress(b"\x00" + bytes(rgb))
    raw = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")
    return raw


@unittest.skipUnless((VERIFIER / "eq_scans.py").is_file(), "需要含 eq_scans.py 的快速审核工具")
class TestDraftEqEvidence(unittest.TestCase):
    def _setup_case(self, root: Path, *, o6=None, l7=None, drop_xsz=False, dup_eq3=False):
        xlsx = root / "template.xlsx"
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "固定资产增加细节测试"
        ws1["B4"], ws1["O4"], ws1["B6"] = "凭证编号", "备注", "合成编号"
        if o6 is not None:
            ws1["O6"] = o6
        ws2 = wb.create_sheet("车辆权证查验记录")
        ws2["A5"], ws2["L5"], ws2["A7"] = "车辆品牌/型号规格", "权证复印件索引", "合成型号"
        ws2["A8"] = None
        if l7 is not None:
            ws2["L7"] = l7
        wb.save(xlsx)

        scans = root / "scans"
        scans.mkdir()
        files = {
            "EQ3-1 固定资产增加.png": _png_bytes((1, 0, 0)),
            "EQ7-2-1 登记证.png": _png_bytes((0, 1, 0)),
        }
        if not drop_xsz:
            files["EQ7-2-1行驶证.png"] = _png_bytes((0, 0, 1))
        if dup_eq3:
            files["EQ3-1 重复.png"] = _png_bytes((1, 1, 0))
        for name, data in files.items():
            (scans / name).write_bytes(data)

        out = root / "profile.json"
        snap = {p: p.read_bytes() for p in [xlsx, *scans.iterdir()]}
        return xlsx, scans, out, snap

    def _run_cli(self, xlsx: Path, scans: Path, out: Path) -> tuple[int, dict]:
        buf = io.StringIO()
        args = [
            "draft-eq-evidence",
            "--template", str(xlsx),
            "--scans", str(scans),
            "--bind", "EQ3-1=6",
            "--bind", "EQ7-2-1=7",
            "--profile-out", str(out),
            "--compact",
        ]
        with redirect_stdout(buf):
            rc = cli.main(args)
        return rc, json.loads(buf.getvalue())

    def test_draft_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx, scans, out, snap = self._setup_case(Path(tmp))
            rc, res = self._run_cli(xlsx, scans, out)
            self.assertEqual(rc, 0)
            self.assertIs(res["passed"], True)
            self.assertTrue(out.exists())

            profile_text = out.read_text(encoding="utf-8")
            profile = json.loads(profile_text)
            self.assertEqual(profile["kind"], "cells")
            fixed = profile["fixed"]
            targets = {(item["sheet"], item["cell"]): item for item in fixed}
            self.assertEqual(set(targets), {("固定资产增加细节测试", "O6"), ("车辆权证查验记录", "L7")})
            for item in fixed:
                self.assertIsNone(item["previous"])
                self.assertIsInstance(item["value"], str)
                self.assertNotIn(".png", item["value"])
            self.assertTrue(targets[("固定资产增加细节测试", "O6")]["value"].startswith("EQ3-1"))
            self.assertTrue(targets[("车辆权证查验记录", "L7")]["value"].startswith("EQ7-2-1"))

            self.assertNotIn(str(scans), profile_text)
            self.assertNotIn(str(xlsx), profile_text)
            self.assertNotIn(".png", profile_text)
            for p, raw in snap.items():
                self.assertEqual(p.read_bytes(), raw)

    def test_template_dry_run_and_no_profile_overwrite(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx, scans, out, snap = self._setup_case(Path(tmp))
            code, payload = self._run_cli(xlsx, scans, out)
            self.assertEqual(code, 0, payload)
            deliver = Path(tmp) / "delivered.xlsx"
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = cli.main(["fill", "--template", str(xlsx), "--data", str(xlsx),
                               "--out", str(deliver), "--profile", str(out), "--dry-run"])
            self.assertEqual(rc, 0, buf.getvalue())
            self.assertEqual(json.loads(buf.getvalue())["fill"]["plannedCells"], 2)
            self.assertFalse(deliver.exists())
            self.assertEqual(xlsx.read_bytes(), snap[xlsx])
            out.write_text("existing", encoding="utf8")
            self.assertEqual(self._run_cli(xlsx, scans, out)[0], 2)
            self.assertEqual(out.read_text(encoding="utf8"), "existing")

    def test_existing_ref_elsewhere_and_merged_target(self):
        for case in ("existing", "merged", "empty"):
            with self.subTest(case=case), tempfile.TemporaryDirectory() as tmp:
                xlsx, scans, out, _ = self._setup_case(Path(tmp))
                wb = openpyxl.load_workbook(xlsx)
                if case == "existing":
                    wb.active["O9"] = "EQ3-1"
                elif case == "merged":
                    wb.active.merge_cells("O6:P6")
                else:
                    wb.active["B6"].value = None
                wb.save(xlsx)
                wb.close()
                self.assertEqual(self._run_cli(xlsx, scans, out)[0], 2)
                self.assertFalse(out.exists())

    def _assert_fail(self, **kwargs):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx, scans, out, snap = self._setup_case(Path(tmp), **kwargs)
            rc, res = self._run_cli(xlsx, scans, out)
            self.assertNotEqual(rc, 0)
            self.assertIs(res["passed"], False)
            self.assertFalse(out.exists())
            for p, raw in snap.items():
                self.assertEqual(p.read_bytes(), raw)

    def test_duplicate_index(self):
        self._assert_fail(dup_eq3=True)

    def test_filled_target(self):
        self._assert_fail(o6="已有索引")

    def test_formula_target(self):
        self._assert_fail(l7="=A7")

    def test_missing_paired_driving_license(self):
        self._assert_fail(drop_xsz=True)

    def test_extract_mode_never_auto_writes_unconfirmed_values_and_blocks_conflicts(self):
        from unittest.mock import patch

        with tempfile.TemporaryDirectory() as tmp:
            xlsx, scans, out, snap = self._setup_case(Path(tmp))
            clean_inv = {
                "files": 3,
                "unindexed": 0,
                "items": {
                    "EQ3-1": {"sheet": "固定资产增加细节测试", "column": "O", "headerRow": 4, "header": "备注"},
                    "EQ7-2-1": {"sheet": "车辆权证查验记录", "column": "L", "headerRow": 5, "header": "权证复印件索引"},
                },
                "failures": [],
                "photoChecks": [],
                "evidenceCandidates": [
                    {"ref": "EQ3-1", "fileId": "F001", "page": 1, "field": "amount",
                     "confidence": "high", "confirmed": False, "valueHash": "abcdef123456"},
                    {"ref": "EQ3-1", "fileId": "F001", "page": 1, "field": "date",
                     "confidence": "high", "confirmed": False, "valueHash": "123456abcdef"},
                ],
                "evidenceReview": {
                    "conflicts": [], "duplicates": [], "missingPages": [], "lowConfidence": [],
                },
            }
            buf = io.StringIO()
            args = [
                "draft-eq-evidence", "--template", str(xlsx), "--scans", str(scans),
                "--bind", "EQ3-1=6", "--bind", "EQ7-2-1=7", "--extract",
                "--profile-out", str(out), "--compact",
            ]
            with patch("workpaper_quickfill.eq_draft._inventory", return_value=clean_inv), redirect_stdout(buf):
                rc = cli.main(args)
            self.assertEqual(rc, 0, buf.getvalue())
            res = json.loads(buf.getvalue())
            self.assertTrue(res["passed"])
            self.assertEqual(len(res["evidenceCandidates"]), 2)
            self.assertTrue(all(c["confirmed"] is False for c in res["evidenceCandidates"]))
            # Unconfirmed extracted candidates must NEVER be auto-written to profile.fixed.
            profile = json.loads(out.read_text(encoding="utf-8"))
            self.assertEqual(len(profile["fixed"]), 2)
            self.assertEqual({item["value"] for item in profile["fixed"]}, {"EQ3-1", "EQ7-2-1"})

            # Now inject a wrong-doc-type conflict in evidenceReview -> must block binding.
            out_blocked = Path(tmp) / "blocked.json"
            bad_inv = {
                **clean_inv,
                "evidenceReview": {
                    "conflicts": [{"type": "eq_evidence_wrong_doc_type", "ref": "EQ7-2-1", "fileId": "F003"}],
                    "duplicates": [], "missingPages": [], "lowConfidence": [],
                },
            }
            buf2 = io.StringIO()
            args_blocked = [
                "draft-eq-evidence", "--template", str(xlsx), "--scans", str(scans),
                "--bind", "EQ3-1=6", "--bind", "EQ7-2-1=7", "--extract",
                "--profile-out", str(out_blocked), "--compact",
            ]
            with patch("workpaper_quickfill.eq_draft._inventory", return_value=bad_inv), redirect_stdout(buf2):
                rc2 = cli.main(args_blocked)
            self.assertEqual(rc2, 2)
            self.assertFalse(out_blocked.exists())


if __name__ == "__main__":
    unittest.main()
