# Audit CSV Checks

[**Download Windows app (.exe) — all 24 actions**](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.1.0/OfficeDesk-Windows-x64.exe) · [Release details / SHA-256](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/tag/desktop-v0.1.0) · [Choose any tool](TOOL-FINDER.md) · [Interactive beginner guide (.html)](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.1.0/learn-github.html)

**No coding or separate Python installation required.** Open Office Desk, choose the relevant tool and follow the file-picker instructions. Windows x64; unsigned experimental release. [Verified Windows build](https://github.com/jujarmerchant-hub/audit-csv-checks/actions/runs/47550297542).

**Looking for a free Excel merger, PDF merger, PDF form filler or accounting utility for Windows?**

[**Start here — no coding experience needed**](START-HERE.md) · [**Windows desktop app and download status**](desktop/) · [**Releases**](https://github.com/jujarmerchant-hub/audit-csv-checks/releases)

Office Desk brings the Excel, PDF, accounting and Office Survival Kit tools into one graphical Windows app. The portable executable has been published after the Windows test and startup checks passed. See [the Windows instructions](desktop/). The command-line source remains available for developers.

The original Audit CSV Checks module is a small, dependency-free Python toolkit for checking normalized accounting CSV exports locally. Designed for developers, accounting learners and analysts who need transparent, repeatable checks without uploading data to a service.

**Status:** Initial experimental release, v0.1.0. Not a substitute for professional judgment or audit procedures. No adoption or assurance claims are made.

## What works today

| Command | Checks |
| --- | --- |
| `journal` | Required identifiers, duplicate entry/line keys, valid debit/credit sides, balance per journal entry |
| `trial-balance` | Unique accounts, numeric validity, net debit/credit sides, total balance |
| `reconcile` | Unique transaction IDs, exact amount equality, missing items on either side |

All amounts use decimal arithmetic. Reports are JSON, input files are read-only, and no network calls are made. The package uses only the Python standard library at runtime.

## Quick start

Requires Python 3.10+. From a local clone of this repository:

```sh
python -m pip install .
audit-csv journal examples/journal.csv
audit-csv trial-balance examples/trial_balance.csv
audit-csv reconcile examples/left.csv examples/right.csv
```

To see exceptions:

```sh
audit-csv journal examples/journal_exceptions.csv
```

Exit codes: `0` = checks passed; `1` = findings detected; `2` = invalid input or unreadable file. JSON findings are written to stdout; input errors are written to stderr.

## Input schemas

CSV headers are case-sensitive. Extra named columns are ignored. UTF-8 (including BOM) is supported. Use plain decimal amounts, no currency symbols, grouping commas or negative values. Max amount 10^18; up to six fractional digits. Use one currency and one consistent accounting population per file. Zero must be explicit (`0`); empty amounts are invalid.

**Journal:** `entry_id,line_id,account,debit,credit`. Each line requires exactly one positive side. IDs must be unique within an entry. Entries with structurally invalid lines are excluded from the balance check and flagged.

**Net trial balance:** `account,debit,credit`. One row per account, with at most one positive side. The balance check runs only when no input-row findings exist.

**Reconciliation:** `transaction_id,amount` on both files. IDs must be unique. Duplicated or invalid IDs are flagged and excluded from comparisons. This is exact one-to-one matching, not fuzzy matching, FX conversion or bank reconciliation logic.

Record numbers refer to logical CSV records, including the header, not physical lines when fields contain newlines.

## Privacy and limitations

Reports can contain transaction or entry identifiers: treat them as confidential. Never post client, employer or production financial information in issues. All bundled examples are synthetic. A passing result establishes only that these specific deterministic checks passed; it does not establish completeness, accuracy, absence of fraud, compliance or audit assurance. This tool does not inspect dates, currencies, permissions, materiality or accounting classifications.

## Development

```sh
python -m pip install -e .
python -m unittest discover -s tests -v
```

Contributions and reproducible bug reports are welcome. See CONTRIBUTING.md and SECURITY.md. Licensed under MIT.

## Roadmap (not yet implemented)

- Configurable input column mappings and date validation.
- Additional reconciliation cases, including one-to-many matches.
- Broader property-based and malformed CSV testing.
- Usability improvements based on genuine external feedback.

## Companion spreadsheet utilities

[Excel Desk Tools](spreadsheet-tools/) provides five local XLSX utilities: merge, split, compare, clean and inventory. Includes a command-line interface, experimental desktop launcher and dedicated automated tests.

## PDF Desk Tools

[PDF Desk Tools](pdf-tools/) includes local PDF merging, page extraction/reordering, rotation, text export and simple AcroForm text-field inspection and filling. Source and tests were verified locally before publication; consult the documented limitations.

## Office Survival Kit

[Office Survival Kit](office-survival-kit/) — eleven local utilities for spreadsheets, document organization, reconciliation, email checks, sampling, workload planning and spending analysis. Humor in the names, practical checks in the code. Twenty unit tests passed locally before the initial publication.
