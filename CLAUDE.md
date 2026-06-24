# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

A single-file Tkinter desktop GUI ([inde_homework_extractor.py](inde_homework_extractor.py)) that batch-extracts graded student homework data from Excel workbooks (INDE 210 course) and exports a normalized 10-column dataset as `.xlsx` or `.csv`. The Excel output is specifically shaped to be consumed by a downstream **Power Automate** flow.

## Running & Dependencies

No build step or tests. Dependencies are declared in [requirements.txt](requirements.txt) (`pandas`, `openpyxl`). A virtual environment lives in `venv/` (created with Python 3.14 via the `py` launcher).

```powershell
# one-time setup (already done)
py -3.14 -m venv venv
.\venv\Scripts\python.exe -m pip install -r requirements.txt

# run the app
.\venv\Scripts\python.exe inde_homework_extractor.py
# or, after activating: .\venv\Scripts\Activate.ps1  →  python inde_homework_extractor.py
```

`tkinter` ships with Python. The Excel engine is pinned to `openpyxl` throughout (both read and write). Fonts assume "Segoe UI" (Windows).

## Architecture

Everything lives in one class, `HomeworkExtractorApp`. Two concerns are interleaved but separable:

- **UI construction** — `_build_*` methods, driven from `_build_ui()`. The window is a 2-tab `ttk.Notebook`: a static "How to Use" guide tab and the "Extract Data" working tab (sidebar + toolbar + options card + preview `Treeview`). Styling is centralized in the `COLOR_*` / `FONT_*` module constants and `_configure_styles()` (uses the `clam` theme). Toolbar buttons are enabled/disabled by workflow stage via `_set_btn_enabled` / `_set_btn_disabled`.
- **Extraction logic** — `extract_data()` is the core. It does NOT assume a fixed spreadsheet layout; it discovers structure per-sheet.

### Extraction pipeline (the non-obvious part)

Each sheet is read with `header=None` (no assumed header). Then, per sheet:

1. `find_header_row()` scans the first 40 rows for a row containing "question" + "category" (+ optionally title/content/answer) to locate the header dynamically.
2. `extract_student_info()` scans the first 20 rows for "Student ID"/"First Name"/"Last Name" labels, grabbing adjacent values via `_get_nearby_value()` and rejecting label-like values via `_is_label()`. Student info is taken from the **first sheet in the file that has it** and applied to all rows from that file.
3. `extract_assignment_info()` reads the assignment name + instructions from rows *above* the header.
4. Column indices are resolved by keyword search over header cells (`find_column` closure), so column order is flexible. Question Title has a fallback: any "question" column that isn't category/content. Sheets missing Question or Category columns are **skipped** (recorded in `skipped_info`).
5. Data rows start at `header_row_index + 2` (header + 1 spacer row). Rows are kept only if `is_valid_question_number()` passes — this is a **denylist** filter that rejects rubric/header text (e.g. "criterion", "total", "RPN", "bloom") and sentences (any `". "`), accepting everything else as a question identifier or title.
6. Blank category cells inherit the last non-blank category (`last_category` carry-forward).

### Normalization rules (output values)

- `_normalize_assignment()` → collapses "INDE 210 Assignment: 3", "Assignment 3", etc. all to `HW3`.
- `_normalize_question()` → bare numbers / lettered sub-questions (`1`, `8a`) become `"{Category} Q{n}"`; already-descriptive titles pass through.
- `_parse_course_code()` → regex-extracts `INDE-210` / `IE-###` / `ENGR-###`, **defaulting to `INDE-210`**.
- `clean_text()` → strips a large set of mojibake bullet glyphs (from mis-decoded Excel), zero-width/nbsp chars, and flattens multiline text to one line. Edit the `bullet_characters` list here if new garbage glyphs appear.

### Output contract (do not break casually)

The 10 output columns are fixed and ordered: Student Number, Course Code, Assignment Name, Category Name, Question Name, Question Content, Points, Answer Text, Score, Comments. The Excel export (`save_excel`) writes a named Excel **Table** (`displayName="HomeworkData"`) — this name and the table format are **required by the downstream Power Automate flow**, which is why the "Format as Excel Table" checkbox and "Table Name" field are locked disabled in the UI. Column widths (`A`–`J`) and the column order must stay aligned with this layout.

## Gotchas

- `extract_data` is both the toolbar button handler AND the pipeline — naming is overloaded.
- There is a dead/orphaned docstring + word-wrap function body around lines 790–809 (no `def` header) — leftover code, not currently reachable.
- The "nan"-cleanup loops in `save_excel`/`save_csv` reference columns `"Answer"`/`"Comments"`, but the actual column is named `"Answer Text"` — so the Answer cleanup is effectively a no-op (NaNs are already handled at extraction time via `clean_text`).
- Status bar (`_build_statusbar`) is packed **before** the notebook intentionally so it stays pinned to the bottom.
