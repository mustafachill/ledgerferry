# Contributing to LedgerFerry

Thank you for helping. LedgerFerry handles a company's complete financial data, so a few rules matter more here
than in most projects.

## Never share company data

Do not attach a company file (`.QBW`, `.QBB`), an extract folder, `manifest.json`, CSV/JSON output, logs with
record content, or screenshots that show customer, vendor or employee data to an issue or pull request. Element
names, status codes, counts, the LedgerFerry and QuickBooks versions and the last lines of the summary are enough
to diagnose almost everything. Intuit's sample company files are fine to reproduce a problem on.

Security problems: report them privately, see [SECURITY.md](SECURITY.md).

## Reporting a bug

Please include:

- LedgerFerry version (`ledgerferry --version`) and how you run it (window, `ledgerferry-cli.exe`, or source).
- QuickBooks Desktop edition and version, and Windows version.
- The exit code and the summary lines at the end of the run (no record content).
- Whether it reproduces on one of Intuit's sample company files.

## Development

See [docs/development.md](docs/development.md) for the layout, how to build the Windows program and how the
checks work. In short:

```
python -m venv .venv
.venv\Scripts\activate
pip install -e .
python -m unittest discover -s tests -t .
```

The tests use a fake QuickBooks and a fake desktop; they need neither QuickBooks nor administrator rights and
never click a real window.

## Ground rules for changes

- **Read-only stays read-only.** Requests reach QuickBooks only through `qbxml.send()` and its fixed allow-list
  (`ALLOWED_REQUESTS`). A change that weakens that guard will not be merged.
- **Nothing is excluded by judgment.** Data may be left out only when QuickBooks itself refuses it, and the run
  must say so in its summary.
- **Crash recovery acts on nothing new.** It may only answer QuickBooks' own crash dialog (*Don't Send*, never
  *Send*) and Windows' terminate box for `QBW.EXE`, as documented in SECURITY.md.
- **Plain words for users.** Window text is for accountants, not developers; codes and file names belong under
  Details.
- Add tests at risk boundaries (the read-only guard, reconciliation, file safety, recovery rules) and keep the
  suite green.
- Keep pull requests focused; describe what changed for the user.

By contributing you agree that your contribution is licensed under the [MIT License](LICENSE).
