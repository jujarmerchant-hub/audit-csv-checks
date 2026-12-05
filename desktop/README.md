# Office Desk — free Windows accounting, Excel and PDF tools

[**Download Windows app (.exe) — all 24 actions**](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/OfficeDesk-Windows-x64.exe) · [Release details / SHA-256](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/tag/desktop-v0.2.0) · [Choose any tool](../TOOL-FINDER.md) · [Interactive beginner guide (.html)](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/learn-github.html)

**No coding or separate Python installation required.** Open Office Desk, choose the relevant tool and follow the file-picker instructions. Windows x64; unsigned experimental release. [Verified Windows build](https://github.com/jujarmerchant-hub/audit-csv-checks/actions/runs/47553146062).

**Download once. Double-click. Choose a tool.**

Office Desk is a portable graphical application for Windows x64, designed for people who don't write code. It wraps the existing 22 utilities in 24 selectable actions (the audit toolkit has three commands). No Python installation or command prompt is required for the packaged executable.

## Windows download

[View Windows release and download assets](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/tag/desktop-v0.2.0) · [All releases](https://github.com/jujarmerchant-hub/audit-csv-checks/releases) · [Windows build results](https://github.com/jujarmerchant-hub/audit-csv-checks/actions)

Version 0.2.0 passed all four backend test suites, source GUI startup and packaged executable startup checks. This version adds searchable navigation, clearer reports, copy and save actions, multi-file ordering, and scrollable inputs and results.

## Use on Windows

1. In the release's Assets section, download **OfficeDesk-Windows-x64.exe**.
2. Save it to a folder you control, such as Downloads.
3. Double-click the file.
4. Select a tool on the left, browse for inputs, choose a new output path if required, and select Run.
5. Review the result. Reports can be saved as text files.

This is an unsigned, early-stage portable application, not a Microsoft Store product or MSI installer. Windows SmartScreen or managed-device policies may block it. Do not disable security controls or bypass your organization's restrictions. Review the published source, build logs and SHA256SUMS.txt; if you cannot establish trust, do not run it. Windows x64 only for this release; ARM-native, macOS and Linux executables are not provided.

## What you can do

| Category | Available actions |
| --- | --- |
| Excel | Merge, split, compare, clean, workbook inventory |
| PDF | Merge, extract/reorder, rotate, text export, fill simple forms |
| Audit and money | Journal checks, trial balance checks, reconciliation, rounding checks, sampling, expense summary |
| Office survival | Excelorcist, Final Final V7, PDF Frankenstein, Spreadsheet Crime Scene, Corporate Translator, Attachment Police, Deadline Denial, Reply All Survivor |

The interface includes file dialogs, plain-language instructions, background processing, output selection and text reports. Form filling supports up to 25 existing simple AcroForm text fields. Each tool retains its source implementation's limitations. For multi-file operations, check the order displayed in the file list. Some audit tools still require CSVs with specific headers; Reply All Survivor still requires the documented exported JSON format.

## Learn GitHub without getting technical

[Start here](../START-HERE.md). The release also includes learn-github.html: download and open that file in your browser for a local interactive tutorial.

## Developers

From the repository root, install dependencies from the existing toolkit requirements and run `python desktop/desktop_app.py`. The Windows workflow documents the PyInstaller build and test commands. The portable executable includes bundled third-party libraries; those libraries retain their own licenses. Test results and a successful startup check are not equivalent to a full manual Windows usability review or a security audit.

Input processing is local. Do not share confidential files or reports. Start with synthetic files and keep original copies.
