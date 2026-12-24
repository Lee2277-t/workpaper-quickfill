# Contributing

Thanks for helping improve **Workpaper QuickFill**.

## Before Opening a Pull Request

1. Never commit real client data, real audit workpapers, personal paths, or credentials. Use synthetic fixtures only.
2. Run the checks locally (missing optional dependencies such as Excel COM, Node.js, or external engines are reported as `skipped`, never as passes):

```powershell
python -B scripts/ci.py --full
```

3. Keep changes focused and preserve existing template formulas, styles, merges, and macros.
4. Update relevant docs (`README.md` / `README.en.md` / `docs/`) when CLI flags or behavior change.

## License

By contributing, you agree that your contributions will be licensed under the [MIT License](LICENSE).
