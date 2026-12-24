from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from _expense_fixture import build_hd_fixture, build_he_fixture
from workpaper_quickfill.batch_fill import fill_excel_batch
from workpaper_quickfill.expense_fill import _resolve_expense_home, _resolve_node
from workpaper_quickfill.runner import run_process


def _node_ready() -> bool:
    try:
        return bool(_resolve_node() and _resolve_expense_home())
    except Exception:
        return False


@unittest.skipUnless(_node_ready(), "需要 Node.js 与底稿填充助手目录（expense-core.js）")
class ExpenseAdapterBatchTests(unittest.TestCase):
    def test_batch_mode_single_node_cache_hit_and_failure_isolation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for sub in ("he1", "he2", "hd_bad"):
                (root / sub).mkdir()
            he1 = build_he_fixture(root / "he1", clean=True)
            he2 = build_he_fixture(root / "he2", clean=True)
            # Share the exact same journal workbook across both HE jobs -> 1 cache hit.
            he2_data = he1["current"]
            hd_bad = build_hd_fixture(root / "hd_bad")
            # Mismatch profile subject (6602 vs HD 6601) -> fails only this job.
            hd_bad["profile"].write_text(
                hd_bad["profile"].read_text(encoding="utf-8").replace("6601", "6602"),
                encoding="utf-8",
            )
            jobs = [
                {
                    "template": str(he1["template"]),
                    "data": str(he1["current"]),
                    "profile": str(he1["profile"]),
                    "out": str(root / "out_he1.xlsx"),
                },
                {
                    "template": str(he2["template"]),
                    "data": str(he2_data),
                    "profile": str(he2["profile"]),
                    "out": str(root / "out_he2.xlsx"),
                },
                {
                    "template": str(hd_bad["template"]),
                    "data": str(hd_bad["current"]),
                    "profile": str(hd_bad["profile"]),
                    "out": str(root / "out_hd_bad.xlsx"),
                },
            ]
            payload = fill_excel_batch(jobs, dry_run=True)
            self.assertFalse(payload["passed"])
            self.assertEqual(payload["expenseAdapterCalls"], 1)
            self.assertEqual(payload["expenseJournalCacheHits"], 1)
            self.assertEqual(payload["passedCount"], 2)
            self.assertEqual(payload["failedCount"], 1)
            self.assertTrue(payload["results"][0]["passed"], payload["results"][0]["failures"])
            self.assertTrue(payload["results"][1]["passed"], payload["results"][1]["failures"])
            self.assertEqual(
                payload["results"][0]["plan"]["cellCount"],
                payload["results"][1]["plan"]["cellCount"],
            )
            self.assertFalse(payload["results"][2]["passed"])
            self.assertEqual(
                payload["results"][2]["failures"][0]["type"],
                "excel_expense_plan_failed",
            )

    def test_single_vs_batch_parity_and_shared_journal_cache_hit(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for sub in ("he", "hd"):
                (root / sub).mkdir()
            he = build_he_fixture(root / "he", clean=True)
            hd = build_hd_fixture(root / "hd")
            node_exe = _resolve_node()
            exp_home = _resolve_expense_home()
            adapter = Path(__file__).resolve().parents[1] / "workpaper_quickfill" / "js" / "expense_adapter.cjs"
            # Verify cache key explicitly includes sheetStubs flag.
            self.assertIn("(sheetStubs ? '1' : '0')", adapter.read_text(encoding="utf-8"))
            breq = root / "breq.json"
            bplan = root / "bplan.json"
            req_base = {
                "currentPath": str(he["current"]),
                "expenseCorePath": str(exp_home / "expense-core.js"),
                "xlsxPath": str(exp_home / "vendor" / "xlsx.full.min.js"),
                "toc": {"company": "合成", "periodEnd": "2024/12/31"},
                "overrides": {},
            }
            breq.write_text(
                json.dumps({
                    "requests": [
                        {**req_base, "templatePath": str(he["template"]), "expectedSubject": "6602"},
                        {**req_base, "templatePath": str(hd["template"]), "expectedSubject": "6601"},
                    ]
                }, ensure_ascii=False),
                encoding="utf-8",
            )
            proc = run_process([node_exe, str(adapter), "--batch-request", str(breq), "--batch-plan", str(bplan)])
            self.assertEqual(proc.returncode, 0, proc.stderr)
            out = json.loads(bplan.read_text(encoding="utf-8"))
            self.assertTrue(out["ok"])
            # HE (6602) and HD (6601) both use sheetStubs=false -> safe cache hit = 1.
            self.assertEqual(out["cacheHits"], 1)
            self.assertEqual(len(out["results"]), 2)
            # Single-mode parity check for HE
            sreq = root / "sreq.json"
            splan = root / "splan.json"
            sreq.write_text(
                json.dumps({**req_base, "templatePath": str(he["template"]), "expectedSubject": "6602"}, ensure_ascii=False),
                encoding="utf-8",
            )
            sproc = run_process([node_exe, str(adapter), "--request", str(sreq), "--plan", str(splan)])
            self.assertEqual(sproc.returncode, 0, sproc.stderr)
            single = json.loads(splan.read_text(encoding="utf-8"))
            self.assertEqual(out["results"][0]["plan"], single)

    def test_hc_6403_and_he_6602_sheet_stubs_no_cross_collision(self) -> None:
        """HC (6403, sheetStubs=true) and HE (6602, sheetStubs=false) must NOT share cache entries."""
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "he").mkdir()
            he = build_he_fixture(root / "he", clean=True)
            # Build minimal synthetic HC (6403) template recognized by expense-core.js + profit_plan.cjs
            hc_tpl = root / "hc-template.xlsx"
            wb = Workbook()
            toc = wb.active
            toc.title = "目录"
            toc["A1"] = "目录"
            audit = wb.create_sheet("审定表")
            audit["B1"] = "税金及附加审定表"
            audit["C4"] = "本期未审数"
            audit["H4"] = "上期审定数"
            audit["B6"] = "城市维护建设税"
            audit["F6"] = "=SUM(C6:E6)"
            audit["B16"] = "合计"
            audit["C16"] = "=ROUND(SUM(C6:C15),2)"
            audit["F16"] = "=ROUND(SUM(F6:F15),2)"
            audit["H16"] = "=ROUND(SUM(H6:H15),2)"
            wb.save(hc_tpl)

            # Append one 6403 row to the shared journal so both HE (6602) and HC (6403) produce valid plans.
            from openpyxl import load_workbook

            jwb = load_workbook(he["current"])
            jws = jwb.active
            jws.append(["05", "12", "记-9", 9, "计提城建税", "640301", "税金及附加\\城建税", "", "人民币", 200, 200, None, None, "总账"])
            jwb.save(he["current"])

            node_exe = _resolve_node()
            exp_home = _resolve_expense_home()
            adapter = Path(__file__).resolve().parents[1] / "workpaper_quickfill" / "js" / "expense_adapter.cjs"
            breq = root / "breq.json"
            bplan = root / "bplan.json"
            req_base = {
                "currentPath": str(he["current"]),
                "expenseCorePath": str(exp_home / "expense-core.js"),
                "xlsxPath": str(exp_home / "vendor" / "xlsx.full.min.js"),
                "toc": {"company": "合成", "periodEnd": "2024/12/31"},
                "overrides": {},
            }
            breq.write_text(
                json.dumps({
                    "requests": [
                        {**req_base, "templatePath": str(hc_tpl), "expectedSubject": "6403"},
                        {**req_base, "templatePath": str(he["template"]), "expectedSubject": "6602"},
                    ]
                }, ensure_ascii=False),
                encoding="utf-8",
            )
            proc = run_process([node_exe, str(adapter), "--batch-request", str(breq), "--batch-plan", str(bplan)])
            self.assertEqual(proc.returncode, 0, proc.stderr)
            out = json.loads(bplan.read_text(encoding="utf-8"))
            self.assertTrue(out["ok"])
            self.assertEqual(out["cacheHits"], 0)
            self.assertTrue(out["results"][0]["ok"], out["results"][0]["plan"])
            self.assertTrue(out["results"][1]["ok"], out["results"][1]["plan"])
            self.assertEqual(out["results"][0]["plan"]["subjectCode"], "6403")
            self.assertEqual(out["results"][1]["plan"]["subjectCode"], "6602")


if __name__ == "__main__":
    unittest.main(verbosity=2)
