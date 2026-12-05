# GitHub for absolute beginners

[**Download Windows app (.exe) — all 24 actions**](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/OfficeDesk-Windows-x64.exe) · [Release details / SHA-256](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/tag/desktop-v0.2.0) · [Choose any tool](TOOL-FINDER.md) · [Interactive beginner guide (.html)](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/learn-github.html)

**No coding or separate Python installation required.** Open Office Desk, choose the relevant tool and follow the file-picker instructions. Windows x64; unsigned experimental release. [Verified Windows build](https://github.com/jujarmerchant-hub/audit-csv-checks/actions/runs/47553146062).

**Welcome! You don't need to know how to code.**

If you came here because you need to merge Excel files, combine PDFs, fill a form or check a reconciliation, you're in the right place.

[Windows download and setup](desktop/) · [Find a tool](#find-your-tool) · [Try the mini quiz](#quick-quiz) · [Developer instructions](GITHUB-BASICS.md)

## Just want to use a tool? Start here.

| Step 1 — Download | Step 2 — Open | Step 3 — Use |
| --- | --- | --- |
| [Download the official Windows executable](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.2.0/OfficeDesk-Windows-x64.exe). | Download the portable .exe, then double-click it. No Python installation is required for the packaged app. | Choose a tool, select your files, choose a new output filename, and run. |

The first Windows release is available. Download only from the official release. See the [developer/source route](GITHUB-BASICS.md) if you want to use Python instead.

## Find your tool

[Download the searchable catalog HTML](https://github.com/jujarmerchant-hub/audit-csv-checks/raw/refs/heads/main/docs/office-desk.html), save it and open it in a browser. Search all 24 actions, filter by task and view each tool's inputs and outputs. The catalog is offline HTML, not a hosted app.


<details>
<summary><strong>I work with Excel files</strong></summary>

- Merge matching exports into one file.
- Split rows into worksheets by category.
- Compare two versions using a unique record ID.
- Clean text, remove blank rows, optionally remove duplicates.
- Inspect workbook tabs, formulas and errors.

[Excel tools and supported file formats](spreadsheet-tools/)

</details>

<details>
<summary><strong>I need to merge or fill PDFs</strong></summary>

- Combine ordinary PDF files.
- Extract or reorder pages.
- Rotate selected pages.
- Export embedded text.
- Populate existing simple fillable text fields.

[PDF tools and limitations](pdf-tools/)

</details>

<details>
<summary><strong>I work with accounting data</strong></summary>

- Check journals and trial balances.
- Reconcile transactions by ID.
- Select repeatable random samples.
- Review rounding differences and recurring expenses.

[Financial checks](README.md) · [Office tools](office-survival-kit/)

</details>

<details>
<summary><strong>I want to organize office work</strong></summary>

- Find identical files and confusing version names.
- Flag spreadsheet errors and changed formulas.
- Assemble PDF packs.
- Check draft emails and deadlines.

[Office Survival Kit](office-survival-kit/)

</details>

## Your first task: merge Excel files

1. Create two small .xlsx test files, each with matching headers in row 1 (for example, ID and Amount).
2. In Office Desk, choose **Excel → Merge Excel files**.
3. Click Browse and select the two files. Check the listed input order.
4. Leave worksheet name blank to use the first tab, or type a common sheet name.
5. Select a new output file, then click **2 Run tool**.
6. Open the output in Excel and verify the rows and source filenames.

The input must be a rectangular values-only table. Formulas, error cells and mismatched headers are rejected. Formatting and charts are not preserved. Start with copies and review the output.

## What is GitHub?

Imagine saving Final.xlsx, Final-v2.xlsx and Final-FINAL-v7.xlsx. Git tracks those changes without needing a separate filename for every version. GitHub is the website where people share Git projects.

| GitHub word | Plain English |
| --- | --- |
| Repository / repo | The project folder |
| README | The instruction manual |
| Release | A named version of software, sometimes with ready-to-use downloads |
| Star | Bookmark or show appreciation |
| Issue | Report a problem or suggest something |
| Commit | A saved version of changes |
| Branch | A separate working version |
| Pull request | Ask a maintainer to accept a proposed change |
| Actions | Automatic checks such as software tests |

## Quick quiz

<details>
<summary>1. Do I need to install Python to run the packaged Windows executable?</summary>

No. The packaged executable contains Python and its required libraries. The source-code version still needs Python.

</details>

<details>
<summary>2. Which button do I use to get an already-built app?</summary>

Use **Releases** and choose the appropriate download asset. **Code → Download ZIP** gives you source files, not necessarily a runnable application.

</details>

<details>
<summary>3. Where do I report a problem?</summary>

Open [Issues](https://github.com/jujarmerchant-hub/audit-csv-checks/issues), check whether it's already reported, and describe what went wrong with a synthetic example.

</details>

<details>
<summary>4. Can I upload my company's workpapers to an issue?</summary>

No. Never post client, employer, personal or confidential files, credentials or financial information in a public issue.

</details>

## Need help?

[Full GitHub and Python beginner tutorial](GITHUB-BASICS.md) · [Report a problem](https://github.com/jujarmerchant-hub/audit-csv-checks/issues/new) · [All tools](README.md)

A more interactive offline tutorial is included as [Learn GitHub.html](desktop/learn-github.html). GitHub displays HTML source; download the file (or the release asset when available) and open it in a browser to use the interactive version. It runs locally without external scripts.

These are independent, early-stage tools. Use trusted files, keep originals and review results. The software does not provide audit assurance.
