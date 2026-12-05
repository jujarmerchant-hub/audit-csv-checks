# PDF Desk Tools

[**Download Windows app (.exe) — all 24 actions**](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/OfficeDesk-Windows-x64.exe) · [Release details / SHA-256](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/tag/desktop-v0.2.0) · [Choose any tool](../TOOL-FINDER.md) · [Interactive beginner guide (.html)](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/learn-github.html)

**No coding or separate Python installation required.** Open Office Desk, choose the relevant tool and follow the file-picker instructions. Windows x64; unsigned experimental release. [Verified Windows build](https://github.com/jujarmerchant-hub/audit-csv-checks/actions/runs/47553146062).

Five local PDF utilities for everyday document work, with six CLI commands. Early-stage MIT-licensed software. Input files are not edited and existing output files are never overwritten.

## Developer installation (optional)

Python 3.10+; from this folder:

```sh
python -m pip install -r requirements.txt
python pdf_tools.py --help
```

The dependency is pinned to the version used in the initial tests. Review dependency updates before using this on untrusted documents. Only process files you trust.

## Merge PDFs

```sh
python pdf_tools.py merge cover.pdf report.pdf -o combined.pdf
```

## Extract and reorder pages

Ranges are one-based and inclusive. Output follows the supplied order; duplicate selections are rejected. Repeat the command with different ranges and new filenames to split a document.

```sh
python pdf_tools.py extract report.pdf --pages 3,1-2 -o selected.pdf
```

## Rotate pages

```sh
python pdf_tools.py rotate report.pdf --pages 2-4 --degrees 90 -o rotated.pdf
```

## Export PDF text

```sh
python pdf_tools.py text report.pdf -o extracted.txt
```

Embedded text only; no OCR or guaranteed reading order, table layout or text recovery from scanned pages.

## Inspect and fill forms

List field names, types and existing values:

```sh
python pdf_tools.py fields blank.pdf
```

Create a local JSON file (example below), using the exact field names returned for your PDF. Values must be strings.

```json
{"name": "Alex Example"}
```

```sh
python pdf_tools.py fill blank.pdf --values values.json -o filled.pdf
```

The form filler targets simple AcroForm text fields using printable ASCII. It writes the values and generates field appearances, leaving fields editable. Unknown and unsupported fields are rejected. It does not fill checkbox, radio, signature, choice, XFA, scanned or non-fillable forms; complex/nested form layouts, font coverage, text fitting and multi-viewer compatibility are not guaranteed. Always open and review the finished PDF before submitting it.

## Privacy and limitations

All operations are local. Do not share confidential PDFs, field values or extracted text in issues. Encrypted PDFs are rejected. Page editing rejects interactive forms, and does not promise to preserve bookmarks, attachments, accessibility tags, annotations, metadata or digital signatures. This is not a redaction, sanitization or signing tool. Never rely on page extraction to remove confidential information securely. Keep original files. Exit code 0 indicates completion; 2 indicates input or processing errors.

## Testing

```sh
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```

Initial pre-publication verification: 13 unit tests on synthetic PDFs (including page order, form appearance, field validation and overwrite protection). A filled example was additionally rendered with MuPDF and Poppler; both displayed the entered name. No real customer or employer data was used. GitHub Actions repeats automated tests. No adoption claims are made.

See the root MIT license and contribution guidelines.
