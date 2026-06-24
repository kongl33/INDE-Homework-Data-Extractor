# INDE Homework Extractor

A Windows desktop app that batch-extracts graded student homework data from Excel
workbooks (INDE 210) and exports a clean, normalized dataset as `.xlsx` or `.csv`.
The Excel output is shaped for a downstream **Power Automate** flow.

![Built with Python + Tkinter](https://img.shields.io/badge/Python-Tkinter-blue)

## Features

- Upload and process **multiple** Excel files (`.xlsx` / `.xls`) in one batch.
- **Automatic structure detection** — finds the header row, student info, assignment
  name, and column positions per sheet, so spreadsheets don't need a fixed layout.
- Normalizes messy data: assignment names → `HW3`, bare question numbers →
  `Category Q1`, course codes → `INDE-210`, and strips garbled bullet/invisible
  characters from text.
- In-app preview table with 10 columns before you export.
- Export to a formatted **Excel Table** (named `HomeworkData`, required by Power
  Automate) or to UTF-8 CSV.

## Requirements

- Windows (UI fonts assume "Segoe UI")
- Python 3.9+ (developed/tested with 3.14)
- Packages: `pandas`, `openpyxl` (see [requirements.txt](requirements.txt))

## Setup

```powershell
py -3.14 -m venv venv
.\venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Usage

```powershell
.\venv\Scripts\python.exe inde_homework_extractor.py
```

Or activate the environment first:

```powershell
.\venv\Scripts\Activate.ps1
python inde_homework_extractor.py
```

Then, in the app:

1. **Upload Files** — pick one or more `.xlsx` / `.xls` homework files.
2. **Extract Data** — scans every sheet and builds the combined table.
3. Review the preview; set an **Output Filename**.
4. **Save as Excel** (formatted table) or **Save as CSV**.

## Output columns

| Column | Description |
| --- | --- |
| Student Number | Student ID |
| Course Code | Parsed course code (e.g. `INDE-210`) |
| Assignment Name | Normalized assignment (e.g. `HW3`) |
| Category Name | Question category / topic group |
| Question Name | Descriptive question name (e.g. `Injection Molding Q1`) |
| Question Content | Full question text |
| Points | Point value for the question |
| Answer Text | Student's answer |
| Score | Grader-entered score |
| Comments | Grader comments |

## Notes

- The "Format as Excel Table" option and table name `HomeworkData` are intentionally
  locked — the downstream Power Automate flow reads that exact table name.
- Sheets without recognizable Question / Category columns are skipped, and a summary
  of skipped sheets is shown after extraction.
