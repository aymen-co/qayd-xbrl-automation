# Qayd Mapper

A Windows desktop app that moves a company's financial statements from an Excel workbook (`.xlsx`) into the official Qayd template (`.xlsm`) used by accounting and audit offices, and keeps the template's VBA macros and validation formulas exactly as they are.

## The problem

Accounting offices file their financial statements in the Qayd template. That template is a macro workbook with protected sheets, approved label lists, XLOOKUP formulas and validation rules. Filling it by hand means retyping four statements into a locked workbook, matching every Arabic line item to the template's approved wording, and copying the disclosure texts that apply to the company. It takes hours and it invites accounting errors.

## What it does

1. Pick the company workbook (`.xlsx`) that holds the four statements.
2. Pick the Qayd template (`.xlsm`).
3. Pick where the finished file is saved.
4. Run the transfer. The app fills the statements inside the protected template, leaves the macros and validation formulas alone, and saves a new `.xlsm`.
5. Check the result in the review panel, then open it in Excel.

## Features

**Excel COM automation.** The app drives Excel itself through `pywin32` and fills the four statements in the template: statement of financial position, statement of profit or loss, statement of cash flows, and statement of changes in equity. Writing through Excel keeps the VBA macros, the sheet protection and the XLOOKUP formulas intact.

**Arabic label matching.** Accounting labels are normalised and matched against the approved label lists inside the Qayd template. Sign handling is applied automatically, so a line that the source file reports as a deduction lands in the template with the right sign.

**Hidden rows and columns are skipped.** Line items and notes hidden in the company workbook are ignored, so nothing the office did not present ends up in the filed file.

**Disclosures filled from the template's own rules.** The app reads the active validation rules from the template and pulls the full disclosure text for the items that actually appear in the company's balance sheet, instead of filling every disclosure in the template.

**Review panel.** A `CustomTkinter` window with an Arabic interface and a dark mode toggle. Four cards show the run at a glance, each with the current year and the prior year side by side: financial position (assets = liabilities and equity), profit or loss (net profit), equity at period end, and cash at period end (cash flows = balance sheet). Before a run, every card carries a "waiting for transfer" badge with empty values and the disclosure line shows a dash. After a run, each card carries its own result badge (balanced, transferred, or matched) and the figures for both years. One tab lists any line item the app could not classify, and a second tab is for comparing two files. A status line reports how many disclosures were filled and whether every non-zero line matched, and a progress bar shows the transfer running.

**Standalone build.** Packaged with PyInstaller as a single `.exe`, so it runs on any Windows machine without a Python installation.

## Tech

- Python
- `pywin32` (Excel COM)
- `openpyxl` (reading the company workbook)
- `CustomTkinter` (interface)
- PyInstaller (packaging)
- Template structure follows the XBRL / IFRS layout of the Qayd form

## Requirements

- Windows with desktop Excel installed. The app automates Excel through COM, so Excel has to be there.
- The official Qayd template file issued to your office.
- A company workbook with the four statements in `.xlsx`.

## Running from source

```
pip install -r requirements.txt
python qayd_app.py
```

To build the `.exe`, the app is packaged with PyInstaller:

```
pyinstaller --noconfirm --onefile --windowed --collect-all customtkinter --name QaydMapper qayd_app.py
```

## Limits

- Windows only, with desktop Excel installed. It does not run on macOS, Linux, or against Excel Online.
- It does not prepare or audit the financial statements. It transfers and matches what the company workbook already contains.
- A line the app cannot match is left in the unmatched tab for you to classify. It does not guess a label to force a match.
- It does not touch the template's logic: macros, protection and validation formulas stay as published.
- The Qayd template is not bundled with the app. You supply the copy issued to your office.
- Independent tool. Not affiliated with or endorsed by the Qayd system or the body that publishes its template.
