# Workpaper QuickFill

[中文说明](README.md) · **English** · [Release v0.2.0](https://github.com/Lee2277-t/workpaper-quickfill/releases/tag/v0.2.0)

![Workpaper QuickFill workflow](assets/workflow.svg)

Deterministic, offline CLI toolkit for filling **Excel audit workpapers (`.xlsx`)** and **Word templates (`.docx`)** from Excel trial balances, journals, and rosters — with automatic post-fill verification via [workpaper-verifier](https://github.com/Lee2277-t/workpaper-verifier).

> Originals are never overwritten, AI never guesses table cells, and exit code `0` alone is never treated as acceptance — check `passed`, `fill.succeeded`, `verification`, and `assessment`.

## Key Capabilities

- **Word batch generation (`.docx`)**: Processes visible Excel rows only by default, supports merged print editions and one-to-many rows, enforces rule/placeholder/stale-year gates, and runs full-text or value-presence source checks.
- **Excel `cells` / `subject` / `expense` filling (`.xlsx`)**:
  - Preserves formulas, styles, merges, and macros via `xlsx_fast.py` or Windows Excel COM (with optional `--excel-daemon` reuse).
  - Recognizes 130 2024-edition subject template versions (`full-passed: 23`, `blocked: 107` in deterministic checks).
  - Zero-amount cells are left blank by default while totals/tie-outs keep exact arithmetic; readback verification rejects stale values in skipped zero cells.
- **Config drafting (`draft-subject`, `draft-batch`)**: Generates `kind: "subject"` profiles and `fill-batch` manifests from trial balances or journals without launching Excel or auto-signing exceptions.
- **Optional hygiene & SARIF pass-through**: Pass `--check-hygiene` and/or `--sarif <path>` (or set `verify.checkHygiene` / `verify.sarif` in a profile) to forward external-link, hidden-sheet, volatile-formula, circular-ref, and hardcoded-override checks plus SARIF 2.1.0 export to `workpaper-verifier`.
- **Batch orchestration (`fill-batch --summary`)**: Single-line JSON summaries with shared read-only ledger caching across jobs (bounded to 16 MiB files / 48 MiB cache budget).
- **Fixed-asset helpers (`check-eq`, `draft-eq-evidence`)**: Read-only EQ reconciliation and scan-index drafting compatible with `workpaper-verifier`'s `eq_scans.py`.
- **Template repair provenance**: Surgical XML formula repair helper (`template_repair.py`) and SHA-256 provenance map (`repaired_template_aliases.json`).

## Companion Repositories

| Repo | Role |
|---|---|
| [workpaper-quickfill](https://github.com/Lee2277-t/workpaper-quickfill) | Batch filling, drafting, preflight gates, and post-fill orchestration |
| [workpaper-verifier](https://github.com/Lee2277-t/workpaper-verifier) | Offline formula/VBA/error/`SUM`/tie-out/EQ-scan verification engine (`v1.1.0`) |
| [workpaper-filler](https://github.com/Lee2277-t/workpaper-filler) | Browser-based expense/P&L workpaper tool (`expense-core.js`, optional external dependency) |

## Quick Start

Requires Python 3.10+ (tested on 3.11 on Windows). Place `workpaper-verifier` in a sibling directory or set `WORKPAPER_VERIFIER_HOME`.

```powershell
pip install -r requirements-dev.txt

# Inspect registered Excel templates
python -B quickfill.py subjects --compact

# Dry-run fill before writing to a new output path
python -B quickfill.py fill `
  --template "template.xlsx" `
  --data "ledger.xlsx" `
  --profile "profile.json" `
  --out "out/delivered.xlsx" `
  --dry-run --compact

# Local CI (syntax, JSON, template status, unit tests, benchmark self-test)
python -B scripts/ci.py --full
```

Real firm templates, client data, and the standalone `expense-core.js` engine are **not** bundled. Missing optional dependencies (Excel COM, Node.js, external engine) are reported as `skipped` in tests, never as passes.

## License

[MIT](LICENSE) © 2026 LeeConstantine
