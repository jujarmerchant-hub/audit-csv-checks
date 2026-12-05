# Excel Desk Tools

[**Download Windows app (.exe) — all 24 actions**](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/OfficeDesk-Windows-x64.exe) · [Release details / SHA-256](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/tag/desktop-v0.2.0) · [Choose any tool](../TOOL-FINDER.md) · [Interactive beginner guide (.html)](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/learn-github.html)

**No coding or separate Python installation required.** Open Office Desk, choose the relevant tool and follow the file-picker instructions. Windows x64; unsigned experimental release. [Verified Windows build](https://github.com/jujarmerchant-hub/audit-csv-checks/actions/runs/47553146062).

Five small, local utilities for accountants, analysts, students and anyone who handles repeated spreadsheet work. Early-stage, MIT-licensed, AI-assisted implementation; no user adoption claims.

| Utility | What it does |
| --- | --- |
| [Merge Excel files](#1-merge-excel-files) | Stack matching worksheets into one workbook, preserving source filename |
| [Split by category](#2-split-by-category) | Create a separate sheet for each department, region or category |
| [Compare two versions](#3-compare-two-versions) | Report new, missing and changed records using a unique key |
| [Clean a worksheet](#4-clean-a-worksheet) | Trim text, remove blank rows and optionally deduplicate |
| [Workbook inventory](#5-workbook-inventory) | List tabs, visibility, populated cells, formula and error counts |

## Developer setup (optional)

Requires Python 3.10+ and openpyxl. In a terminal, from this folder:

```sh
python -m pip install -r requirements.txt
python -m excel_tools.gui
```

The desktop launcher uses file pickers and asks for any required column. It needs tkinter, which is included in many desktop Python installations but may need separate OS installation. The GUI is experimental and has not been manually device-tested. The command-line version does not require tkinter.

## 1. Merge Excel files

Combine January and February exports with the same header order. The extra `_source_file` column records the input basename.

```sh
python -m excel_tools merge January.xlsx February.xlsx -o Combined.xlsx
```

## 2. Split by category

Turn one transaction listing into one sheet per department. A summary records row counts and generated worksheet names.

```sh
python -m excel_tools split Transactions.xlsx --column Department -o ByDepartment.xlsx
```

## 3. Compare two versions

Compare records by a unique, nonblank ID. Reports new and missing records and individual changed fields.

```sh
python -m excel_tools compare Before.xlsx After.xlsx --column ID -o Differences.xlsx
```

## 4. Clean a worksheet

Remove empty rows and trim surrounding whitespace. Duplicate removal is opt-in; it removes exact typed rows after trimming.

```sh
python -m excel_tools clean Export.xlsx -o Cleaned.xlsx
python -m excel_tools clean Export.xlsx --deduplicate -o Unique.xlsx
```

## 5. Workbook inventory

Review worksheet names, hidden/visible state, nonempty row counts, last populated column, formulas and errors.

```sh
python -m excel_tools inventory A.xlsx B.xlsx -o Inventory.xlsx
```

## Inputs and limitations

Data operations support ordinary rectangular .xlsx worksheets with unique text headers in the first row. The first worksheet is used by default; pass `--sheet Data` to select a different tab (same tab name across inputs). These are data-export utilities, not full-fidelity workbook editors: they do not preserve formatting, formulas, charts, merged cells, macros, hidden-row filtering or workbook metadata. Data operations reject formula and Excel-error cells rather than silently copying incomplete cached values. Use a reviewed values-only copy. Inventory counts formulas, including hidden worksheets, without evaluating them. Comparison is exact and type-sensitive, not fuzzy. Large workbooks can require substantial memory and runtime. Keep inputs and outputs confidential. Never share actual client data in issues.

Original files are read-only and output paths must be new files. No data is sent to a remote service by these utilities. This project is independent and not employer-endorsed; it does not provide audit assurance.

## Tests

```sh
python -m unittest discover -s tests -v
```

Tests generate synthetic Excel files at runtime. See the repository's MIT license and contribution guidelines.
