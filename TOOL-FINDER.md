# Choose a tool — no coding required

[**Download Office Desk for Windows x64 (.exe)**](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.1.0/OfficeDesk-Windows-x64.exe) · [Official release and checksums](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/tag/desktop-v0.1.0) · [Interactive beginner tutorial (.html)](https://github.com/jujarmerchant-hub/audit-csv-checks/releases/download/desktop-v0.1.0/learn-github.html)

One download includes all 24 actions across the 22 public utilities, including every Office Survival Kit project. Double-click the portable app, select a tool in the left navigation, supply your inputs and click **Run selected tool**. For file-producing tools, choose a new output filename. For on-screen reports, use **Save report as text** if you want a copy. No separate Python installation is required.

## Every tool in the app

| App category | Click this tool | What to supply | What you get |
| --- | --- | --- | --- |
| Excel | Merge Excel files | Two or more matching values-only .xlsx files | Combined workbook with source filename |
| Excel | Split Excel by category | One values-only .xlsx and a category column | Workbook with separate tabs and a summary |
| Excel | Compare Excel files | Two matching .xlsx files and a unique ID column | Workbook showing additions, removals and changes |
| Excel | Clean Excel data | One .xlsx; choose whether to remove duplicates | Cleaned workbook and cleanup summary |
| Excel | Workbook inventory | One or more .xlsx files | Workbook report listing tabs, formulas and errors |
| PDF | Merge PDFs | Two or more ordinary PDFs; check the input order | Combined PDF |
| PDF | Extract / reorder pages | One ordinary PDF and pages such as 3,1-2 | New PDF with selected pages |
| PDF | Rotate pages | One PDF, page numbers and rotation angle | New rotated PDF |
| PDF | Export PDF text | One PDF with embedded text | Text file (not OCR) |
| PDF | Fill PDF form | One simple fillable PDF; click Enter values | Filled PDF with selected text fields |
| Audit & money | Check journal entries | Journal CSV with entry_id,line_id,account,debit,credit | On-screen findings and optional text report |
| Audit & money | Check trial balance | CSV with account,debit,credit | Balance check report |
| Audit & money | Reconcile transactions | Two CSVs with transaction_id,amount | Exact-ID reconciliation findings |
| Audit & money | Trust Me, It Ties | Two CSVs with id,amount and a tolerance | Unmatched items and amount differences |
| Audit & money | Ctrl Alt Audit | CSV with unique id; sample count, seed, optional group column | Reproducible sample selection |
| Audit & money | Where Did My Money Go? | CSV with date,merchant,category,amount | Category totals and possible recurring charges |
| Office survival | Excelorcist | One .xlsx file | Hidden sheets, formula-risk flags and numeric constants |
| Office survival | Final Final V7 | A local folder | Identical file groups and version-like filenames; no deletion |
| Office survival | PDF Frankenstein | One to twenty ordinary PDFs | Document pack with cover, bookmarks and eligible page numbers |
| Office survival | Spreadsheet Crime Scene | Two .xlsx files | Changed cell values, formulas and worksheet names |
| Office survival | Corporate Translator | Paste corporate jargon into the text box | Plain-English suggestions from the built-in dictionary |
| Office survival | The Attachment Police | Paste draft email; list filenames and recipients | Potential missing attachments, placeholders and relative dates |
| Office survival | Deadline Denial | CSV with task,due,hours,status; date and capacity | Overdue tasks and workload flags |
| Office survival | Reply All Survivor | JSON export of messages with body and recipients | Repeated text, recipient-count and question flags |

## Start with practice data

The [sample-inputs folder](sample-inputs/) contains small synthetic CSVs and a sample JSON message export. Open a CSV in Excel, use Save As → CSV UTF-8 if you edit it, and keep the exact headers. Use the GitHub file page's download/raw option to save a sample file. For Excel and PDF operations, start with small copies of trusted files.

- Corporate Translator: paste "Let's circle back and leverage synergies." and run.
- Attachment Police: paste "Please find attached. TODO tomorrow." Leave the attachment and recipient lists blank and run to see example findings.
- Final Final V7: put two identical copies of a harmless text file in a test folder and select that folder. Nothing is deleted.

## Before you rely on a result

The Windows release passed all four backend test suites, a source GUI smoke test and a packaged startup smoke test. [Build evidence](https://github.com/jujarmerchant-hub/audit-csv-checks/actions/runs/47550297542). These checks do not replace full manual testing on individual Windows computers. The executable is unsigned; follow Windows and workplace security policies, and do not disable protections. Windows x64 only. Use trusted inputs, keep originals and check the tool's documented limitations.

[Full beginner guide](START-HERE.md) · [All source code](README.md) · [Report a problem](https://github.com/jujarmerchant-hub/audit-csv-checks/issues)
