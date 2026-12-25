"""Tests for opt-in --check-hygiene and --sarif pass-through to workpaper-verifier."""

from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from workpaper_quickfill.cli import build_parser
from workpaper_quickfill.excel_common import _effective_verify_config, _excel_options, _verification_command


class HygienePassthroughTests(unittest.TestCase):
    def test_cli_parses_hygiene_and_sarif_flags(self) -> None:
        parser = build_parser()
        args = parser.parse_args([
            "fill", "--template", "t.xlsx", "--data", "d.xlsx",
            "--out", "o.xlsx", "--profile", "p.json",
            "--check-hygiene", "--sarif", "out.sarif",
        ])
        opts = _excel_options(args)
        self.assertTrue(opts.get("check_hygiene"))
        self.assertEqual(opts.get("sarif"), "out.sarif")

    def test_default_omits_optional_flags_for_backwards_compatibility(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pdir = Path(tmp)
            cfg = _effective_verify_config(
                profile={}, profile_dir=pdir, stale_years=[], cutoff=None,
                tieout=None, cache_dir=None, allow_placeholders=False, recalc=False,
            )
            self.assertNotIn("checkHygiene", cfg)
            self.assertNotIn("sarif", cfg)
            cmd = _verification_command(pdir / "audit_verify.py", pdir / "out.xlsx", pdir / "tpl.xlsx", cfg)
            self.assertNotIn("--check-hygiene", cmd)
            self.assertNotIn("--sarif", cmd)

    def test_profile_and_cli_options_forward_to_verifier_command(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pdir = Path(tmp)
            profile = {"verify": {"checkHygiene": True, "sarif": "reports/verify.sarif"}}
            cfg = _effective_verify_config(
                profile=profile, profile_dir=pdir, stale_years=[], cutoff=None,
                tieout=None, cache_dir=None, allow_placeholders=False, recalc=False,
            )
            self.assertTrue(cfg["checkHygiene"])
            self.assertEqual(Path(cfg["sarif"]), (pdir / "reports/verify.sarif").resolve())
            cmd = _verification_command(pdir / "audit_verify.py", pdir / "out.xlsx", pdir / "tpl.xlsx", cfg)
            self.assertIn("--check-hygiene", cmd)
            idx = cmd.index("--sarif")
            self.assertEqual(Path(cmd[idx + 1]), (pdir / "reports/verify.sarif").resolve())


if __name__ == "__main__":
    unittest.main()
