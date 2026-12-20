---
name: project-plan
description: Builds and updates a project plan - tasks, dates, owners, links, milestones - and puts it into Excel with a Gantt chart, uploads it to Google Sheets with consent, and makes a file for MS Project on request. Reads plans from Excel, CSV, MS Project (XML), GanttProject and from links. Use when asked for a project plan, a schedule, a Gantt chart in Excel, a plan in Google Sheets or MS Project, updating dates; project plan, schedule, gantt in Excel; план проекта, диаграмма Ганта.
compatibility: Python 3.9 or newer. Needs the pm-kit and pptx-deck skills installed in the same skills folder. Works in any agent harness that reads Agent Skills; no harness-specific tools.
---

# project-plan

Part of the pm-kit set. The common rules of the set are in `SKILL_DIR/../pm-kit/SKILL.md`, section "Rules of the kit": read it if you have not yet.

`SKILL_DIR` is the folder you read this file from. Run the commands yourself: `python3 SKILL_DIR/../pm-kit/scripts/pm.py ...`, on Windows `python SKILL_DIR\..\pm-kit\scripts\pm.py ...`. Below it is just `pm.py`. Do not read or edit the script code. The plan format is in `SKILL_DIR/../pm-kit/references/plan.md`.

Talk to the user about tasks, dates and people. Do not use the words JSON, script, command, and do not show code or reports.

## A new plan

1. **Clarify the main points.** Do not ask again what has been said. Ask about the rest in one message:
   1) the start and the date the result is needed by - the default is "start on the nearest Monday, no deadline";
   2) who is in the team and who is responsible for what - the default is "no owners assigned";
   3) which stages and milestones must be there - the default is "I suggest them by the type of project".
2. **Read the sources.** For each user file: `python3 SKILL_DIR/../pptx-deck/scripts/deck.py extract FILE` (texts, tables, presentations). A ready plan (xlsx, csv, MS Project XML, .gan, a link) turn into a plan at once: `pm.py plan import FILE -o plan.json`. If you got an .mpp, ask: "Open the plan in MS Project, choose File → Save As → XML Format and send me that file".
3. **Write `plan.json`** in the project folder by the format in `references/plan.md`:
   - stages are summary tasks, work items are their subtasks; do not write the dates of summary tasks, the script calculates them;
   - work items take 1-20 working days, split long ones into parts;
   - every work item has an owner if it is known, and an `after` link to the previous work item if it depends on it;
   - milestones are the end of every stage and all external dates (acceptance, launch, a management decision);
   - take dates, owners and names from the sources and the user's answers; do not invent what is missing, ask or leave it empty.
4. **Check the format:** `pm.py plan check plan.json`. Fix `ERR` and check again.
5. **Show the plan as text:** `pm.py plan show plan.json`. Retell the stages, milestones and the end date to the user and ask if it is all right. No answer: go on.
6. **Build the Excel:** `pm.py plan build plan.json -o Plan.xlsx`. The script checks the file itself. Fix `ERR` in `plan.json` and build again, at most three times.
7. **MS Project is needed** (the user mentioned MS Project, ProjectLibre or XML): add `--xml Plan.xml` to step 6 and say: "Open Plan.xml in MS Project: File → Open, file type XML".
8. **Ask about Google:** "Upload the plan to Google Sheets?" Do not upload without an answer.
   - "No": hand over the Excel.
   - "Yes", and you have a Google Drive tool that uploads a file with conversion to a Google Sheet: upload `Plan.xlsx`. Then read all the sheets of the resulting table with the Google Sheets tool (cell values) and save them to `export.json` as `{"Plan": [[...], ...], "Gantt": [[...], ...]}`. Compare: `pm.py xlsx-compare Plan.xlsx export.json`. Retell the differences in plain words. Hand over the link.
   - "Yes", but there is no such tool: explain: "Open drive.google.com, click New → File upload, choose Plan.xlsx, open it and choose File → Save as Google Sheets. Then share it by link and send me the link - I will check that everything came across". When you get the link, compare: `pm.py xlsx-compare Plan.xlsx LINK`.
9. **Hand over:** where the file is, the end date, the number of tasks and milestones, what is left without an owner or dates. Offer to review the plan (`plan-review`).

## Update a plan

- New dates, percent done, tasks: edit the latest version of the plan and repeat steps 4-6. Save the previous version as a copy (`plan_prev.json`) if there is none yet. The status uses it to calculate what is done and what moved. Hand over the new version of the file under the name the script gave.
- Before the first update after the plan is approved, fix the baseline: `pm.py plan baseline plan.json`. The script writes a new version of the plan next to it (`plan_v2.json`) and names it. Work with it from then on. Then the review and the status show the shifts.

## Edits from Excel

If the user edited the Excel by hand or sent a plan in Excel, turn it into a plan: `pm.py plan import Plan.xlsx -o plan.json`. If `plan.json` already exists, the script writes a new version next to it. Compare the tasks and dates with the old version (`pm.py plan show` for both) and retell the user what changed.

## Before you hand over

1. The plan has milestones, the work items have owners, or the user knows where they are missing.
2. Dates and owners come from the sources or the user's answers.
3. The Excel check passed without `ERR`.
4. Upload to Google only after a "yes", the comparison is done, the differences are named.
