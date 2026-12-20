---
name: xlsx-check
description: Checks an Excel file (.xlsx) for errors - cells with #REF! and #DIV/0!, dates and numbers stored as text, broken formulas, empty rows and merged cells inside a table - and compares an Excel with a Google Sheet, another Excel or a CSV. Use when asked to check a table or an Excel, find errors in a file, make sure a Google Sheet matches the Excel; check spreadsheet, validate xlsx, compare with Google Sheet; проверить Excel.
compatibility: Python 3.9 or newer. Needs the pm-kit and pptx-deck skills installed in the same skills folder. Works in any agent harness that reads Agent Skills; no harness-specific tools.
---

# xlsx-check

Part of the pm-kit set. The common rules of the set are in `SKILL_DIR/../pm-kit/SKILL.md`, section "Rules of the kit".

`SKILL_DIR` is the folder you read this file from. Run the commands yourself: `python3 SKILL_DIR/../pm-kit/scripts/pm.py ...`, on Windows `python SKILL_DIR\..\pm-kit\scripts\pm.py ...`. Do not read or edit the script code.

Talk to the user about the table and its errors. Do not use the words script, command, check report, and do not show the script output: retell it.

## Check an Excel

1. Run `pm.py xlsx-check FILE.xlsx`. A link instead of a file also works.
2. Retell the result: first `ERR` (cells with errors, broken formulas), then `WARN` (dates and numbers as text, empty rows, merged cells). For each remark: the sheet, the cell and what to do. If there are more than ten remarks, name the most important and the total number.
3. If the output has an `INFO` that the formulas were not recalculated, say: "I checked the formulas by the saved values. If the file was edited without recalculation, open it in Excel and save it - I will check again".
4. Ask whether to fix the errors. Do not fix an Excel by hand. If the file was built by the pm-kit set (a plan or a risk log), fix `plan.json` or `raid.json` and build the file again with its skill. Otherwise list what to fix in the Excel, by cells.

## Compare with a Google Sheet

1. Get the values of the Google Sheet:
   - if you have a Google Sheets tool that reads cell values, read all the sheets and save them to `export.json` as `{"Sheet1": [[...], ...], "Sheet2": [[...], ...]}`;
   - if not, ask for a link with access by link and use the link.
2. Run `pm.py xlsx-compare FILE.xlsx export.json` (or the link instead of the export file).
3. Retell the result: whether the number of sheets and rows matches, which cells differ (sheet, cell, was, now). The script does not count differences in the format of numbers and dates as a mismatch.

## Before you hand over

1. All `ERR` and the most important `WARN` are named with the sheet and the cell.
2. If the formulas were not recalculated, the user knows it.
3. Nothing is fixed without the user's consent.
