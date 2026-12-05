# GitHub for absolute beginners

**No coding experience needed to read this guide.** Some tools need Python installed to run; we will show you exactly where to start.

## 1. What is GitHub?

Imagine you have a folder of Excel reports. Instead of creating Final.xlsx, Final-v2.xlsx and Final-FINAL.xlsx, imagine a system that remembers each version and tells you what changed.

Git is that version-tracking system. GitHub is a website where people store Git projects, share their work and collaborate.

A repository (or repo) is a project folder. Its README is the instruction manual. A public repository can be viewed by anyone; a private one is restricted to authorized people. Public does not automatically mean open source: check the license. This project uses the MIT license.

## 2. What are all these buttons?

| Word | Think of it as |
| --- | --- |
| Code | The files that make up the project |
| README | The instructions |
| Star | Save a project to your starred list or show appreciation |
| Issues | Report a problem or ask for an improvement |
| Commit | A recorded snapshot of changes |
| Branch | A separate line of work |
| Pull request (PR) | A request to review and accept changes |
| Merge | Integrate changes into another branch |
| Fork | Your own linked copy of another GitHub project |
| Clone | A working copy with Git history on your computer |
| Download ZIP | A snapshot of the files, without Git history |
| Releases | Named software versions; sometimes downloadable installers |
| Actions | Automated jobs such as software tests |

You do not need a GitHub account to read or download this public project. You generally need one to star, open issues or contribute changes.

## 3. I just want to use a tool

Start at the [main project page](https://github.com/jujarmerchant-hub/audit-csv-checks).

1. Click the green **Code** button.
2. Choose **Download ZIP**.
3. Open your Downloads folder and extract the ZIP. On Windows, right-click it and choose **Extract All**.
4. Open the extracted folder, usually named `audit-csv-checks-main`. Open the README.md file in GitHub or a text editor for instructions.

Downloading code is not the same as installing an app. These tools are Python programs, not standalone Windows installers. You do not need to install Git for the ZIP method.

### Choose your tool

| If you want to... | Open this folder |
| --- | --- |
| Combine or compare spreadsheets | [spreadsheet-tools](spreadsheet-tools/) |
| Merge PDFs or fill a simple PDF form | [pdf-tools](pdf-tools/) |
| Check journal entries or trial balances | [Audit CSV Checks](README.md) |
| Find duplicate files or investigate spreadsheet changes | [office-survival-kit](office-survival-kit/) |

## 4. First-time setup (Windows)

If Python is not installed, get a supported Python 3 version (3.10 or newer; 3.12 is a good starting point for these tools) from [python.org](https://www.python.org/downloads/). Follow the installer instructions. If the installer offers an option to add Python to PATH, enable it. Open a new terminal after installation.

In Windows File Explorer, open the extracted project folder. Click its address bar, type `cmd`, and press Enter. A Command Prompt opens in that folder.

Type:

```bat
py --version
```

If that works, you're ready. If `py` isn't recognized but `python --version` works, use `python` wherever this guide uses `py`. If neither works, check the Python installation.

A terminal is just a place to type instructions to your computer. Press Enter after each line.

For macOS or Linux, open Terminal in the relevant folder, use `python3` rather than `py`, and follow your operating system's Python installation guidance. A virtual environment may be required; on macOS/Linux, create one with `python3 -m venv .venv`, activate it with `source .venv/bin/activate`, then use `python`.

## 5. Your first project: merge two Excel files

Let's say you have January.xlsx and February.xlsx. Both contain a sheet whose first row reads:

| ID | Amount |
| --- | --- |
| 1 | 100 |

Make two small test workbooks with matching column names and different rows. Save them as .xlsx, with values only (no formulas or error cells).

In the extracted project, open the `spreadsheet-tools` folder. In that folder's File Explorer address bar, type `cmd` and press Enter.

Run these two commands, one at a time:

```bat
py -m pip install -r requirements.txt
py -m excel_tools.gui
```

The first installs the spreadsheet library. The second starts the experimental desktop launcher, which has five buttons. Click **Merge Excel files**, select both workbooks, enter the exact common sheet name or leave the prompt blank for the first sheet, and select a new output filename. Open the output in Excel to review it. A source-file column helps identify where each row came from.

If the graphical launcher does not open, Python may not include tkinter on your computer. The command-line alternative works without it. Put your two example workbooks in the spreadsheet-tools folder and run:

```bat
py -m excel_tools merge January.xlsx February.xlsx -o Combined.xlsx
```

Choose a new output filename if Combined.xlsx already exists. The original workbooks are not overwritten. The merge tool requires matching headers and uses data-only tables, not full formatting or formulas.

## 6. Try the PDF tools

Open the `pdf-tools` folder in File Explorer, type `cmd` in the address bar, then press Enter. Install the library:

```bat
py -m pip install -r requirements.txt
```

Place two ordinary, unencrypted sample PDFs named `a.pdf` and `b.pdf` in that folder. To merge them:

```bat
py pdf_tools.py merge a.pdf b.pdf -o combined.pdf
```

To extract the first page of a PDF:

```bat
py pdf_tools.py extract a.pdf --pages 1 -o page1.pdf
```

To try form filling, use a simple PDF with existing fillable text fields. See the [form filler instructions](pdf-tools/#inspect-and-fill-forms). It does not create fillable fields on scanned pages or sign forms. Always review the resulting PDF.

For the other tools, follow the [Office Survival Kit](office-survival-kit/) and [Audit CSV Checks](README.md) instructions. They have different input formats; start with synthetic examples.

## 7. I want to contribute without being a programmer

You can make a useful contribution by testing a small example, finding confusing instructions, describing a real reproducible bug, or proposing a well-defined improvement.

- Read the README and [contribution guide](CONTRIBUTING.md).
- Check [existing issues](https://github.com/jujarmerchant-hub/audit-csv-checks/issues) first.
- If nobody has reported the issue, describe what you tried, what you expected and what actually happened. Use fake sample data.
- If you want to improve documentation, create a fork, make a focused change on a branch and submit a pull request. The maintainer decides whether to merge it.

A pull request is a proposal, not a guaranteed contribution. Never submit mass changes simply to increase contribution counts. Follow the project's contribution and AI-use policies.

## 8. Stay safe

Never upload passwords, API keys, client workpapers, employer records or private financial data to public repositories or issues. Review unfamiliar code before running it. Use a test copy of a file, not your only original. The programs are early-stage tools; automated tests do not guarantee every possible file will work. The desktop launcher is experimental. Install dependencies from trusted sources and check the documented limitations.

## 9. Learn more

- [GitHub's beginner Hello World tutorial](https://docs.github.com/en/get-started/using-github/hello-world)
- [Downloading files from GitHub](https://docs.github.com/en/repositories/working-with-files/using-files/downloading-files-from-github)
- [GitHub Desktop](https://desktop.github.com/) for a visual Git workflow.

Start with one tool, one example and one small success. You don't need to learn everything in a day.
