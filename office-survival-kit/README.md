# Office Survival Kit

**Serious tools for the absurdities of office life.**

Eleven small, local Python utilities for accountants, analysts and anyone who has ever opened FINAL_FINAL_v7.xlsx. MIT licensed, independent, experimental software. No network service, account or AI API required.

## Quick start

Python 3.10+ is required. From this directory:

```sh
python -m pip install -r requirements.txt
python office_tools.py --help
python -m unittest -v
```

Every command accepts a local JSON file containing named arguments. For example, save this as `args.json`:

```json
{"text": "Let's circle back and leverage synergies."}
```

Then run:

```sh
python office_tools.py corporate-translator args.json
```

Output is JSON written to stdout; processing errors exit with status 2. A successful run does not imply the data is free of issues. The Python functions can also be imported directly.

## 1. Excelorcist

*Expel the demons from your spreadsheets.*

Command: `excelorcist`

Arguments: `{"path":"workbook.xlsx"}`

Flags hidden sheets, Excel error cells, formulas containing #REF!, possible external workbook references and numeric constants. Each finding identifies the sheet and cell. Numeric constants are informational, not necessarily mistakes.

Limitations: does not evaluate formulas, inspect all external connections, prove hardcoding is improper, or certify a workbook. Formula patterns are heuristics.

## 2. Final Final V7

*Because final is never actually final.*

Command: `final-final`

Arguments: `{"folder":"./documents"}`

Recursively groups byte-identical files using SHA-256 and flags version-like filenames (final, copy, revised, v7, etc.). Reads in chunks. Does not move, rename or delete anything.

Limitations: same-looking files with different bytes are not detected as duplicates; filename flags are only suggestions. File access failures stop the scan.

## 3. Trust Me, It Ties

*For when the difference is just one cent.*

Command: `trust-me`

Arguments: `{"left":"before.csv","right":"after.csv","tolerance":"0.01"}`

Both CSVs require `id,amount` headers and unique nonblank IDs. Outputs a net difference plus unmatched IDs, mismatches and nonzero differences within tolerance. Uses Decimal amounts and does not silently write off differences.

Limitations: exact ID matching only, single consistent currency, signed amounts up to 10^15 with four decimal places. Not an automated adjusting-entry engine; no fuzzy, offset-pair or one-to-many matching. Tolerance is not materiality.

## 4. PDF Frankenstein

*Bring your scattered documents to life.*

Command: `pdf-frankenstein`

Arguments: `{"inputs":["cover-notes.pdf","schedule.pdf"],"output":"pack.pdf"}`

Creates a new PDF with a cover/table of contents, a bookmark for each source and page-number overlays on eligible pages. Retains input order. Rejects encrypted, interactive-form and empty documents. Never overwrites an existing output.

Limitations: 1–20 trusted input PDFs; cover labels use truncated ASCII filenames. Rotated or unusual page geometries may skip stamps. Stamps may overlap footer content or be clipped; visually check every page. Does not guarantee preservation of signatures, original outlines, accessibility tags, metadata or embedded files. Not a sanitization or redaction tool.

## 5. Spreadsheet Crime Scene

*Something suspicious happened in cell F47.*

Command: `crime-scene`

Arguments: `{"left":"before.xlsx","right":"after.xlsx"}`

Reports added/removed sheet names and changed cell values or formula text by worksheet name and cell coordinate, including cells added or emptied.

Limitations: positional comparison, not record-key comparison; insertions can produce many changes. Styles, formatting, calculated results, charts and metadata are not compared.

## 6. Corporate Translator

*Turning corporate jargon into English.*

Command: `corporate-translator`

Arguments: `{"text":"Circle back and leverage synergies."}`

Uses a case-insensitive phrase dictionary to suggest plain English. Supply a custom dictionary with `{"text":"Let's align.","dictionary":{"align":"agree"}}`.

Limitations: small default English dictionary, no semantic understanding or tone analysis. Replacements may change capitalization or meaning in context; review them before use.

## 7. The Attachment Police

*Please find attached. Except nothing is attached.*

Command: `attachment-police`

Arguments: `{"body":"Please find attached. TODO tomorrow","attachments":[],"recipients":["alex@example.test"]}`

Flags attachment mentions without a supplied attachment list, possible unfinished placeholders, relative deadlines and empty recipient lists.

Limitations: does not access mail, verify files or email addresses, understand negation, inspect message headers or send messages. Lists are supplied manually. Rules can generate false positives.

## 8. Ctrl Alt Audit

*Automate the boring. Investigate the interesting.*

Command: `ctrl-alt-audit`

Arguments: `{"path":"population.csv","size":2,"seed":42,"strata":"department"}`

CSV requires unique nonblank `id` and the optional named stratum column. Samples without replacement, with the same requested count per group, from sorted IDs. Returns seed, selected IDs and population counts. Omit strata for simple random selection.

Limitations: sample size must fit every group. Reproducibility is intended for the same Python version and inputs. Does not determine appropriate audit sample size, statistical confidence, monetary-unit sampling or representativeness; use professional judgment and approved procedures.

## 9. Deadline Denial

*Tomorrow is not a project management strategy.*

Command: `deadline-denial`

Arguments: `{"path":"tasks.csv","as_of":"2026-01-02","hours_per_day":8}`

CSV headers: `task,due,hours,status`; dates are ISO YYYY-MM-DD; status is open or done. Lists open tasks in deadline order, flags overdue tasks and cumulative workload beyond estimated capacity.

Limitations: treats every calendar day including today as available, one capacity pool, no dependencies, weekends, holidays, individual schedules or partial progress. Planning estimate, not a full scheduler.

## 10. Reply All Survivor

*Protect your inbox from unnecessary chaos.*

Command: `reply-all-survivor`

Arguments: `{"path":"thread.json","limit":10}`

The input file contains an array such as `[{"body":"Any updates?","recipients":["alex@example.test","sam@example.test"]}]`. Flags repeated normalized bodies, messages above a unique recipient count threshold and question marks.

Limitations: no mail account connection, thread reconstruction or determination that a question was unanswered. The question flag is a review aid, not a conclusion.

## 11. Where Did My Money Go?

*The financial mystery nobody wants to solve.*

Command: `money-go`

Arguments: `{"path":"expenses.csv"}`

CSV headers: `date,merchant,category,amount`. ISO dates; positive amounts are spending and negative amounts are credits. Totals supplied categories and flags possible recurring charges when the same normalized merchant and positive amount appear in at least two distinct months.

Limitations: categories are supplied by the user, not automatically inferred; no bank access, currency conversion or financial advice. Recurrence is a heuristic, not proof of an active subscription.

## Quality and privacy

The first publication was preceded by 20 passing local unit tests using generated synthetic files and a rendered PDF pack checked visually. GitHub Actions runs the same tests. The published source and test blobs were matched against the locally tested Git object hashes. Tests cover normal and failure paths but do not establish production readiness, broad input compatibility or security assurance. Dependencies are pinned to locally tested versions, not a claim of current vulnerability status. Process only trusted, authorized files. Large inputs can consume substantial resources. JSON outputs may expose sensitive data, IDs, paths or cell contents; do not publish real client, employer or personal records.

These tools are AI-assisted, independent projects and not employer-endorsed. See the root MIT license and contribution guidelines.
