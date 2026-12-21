---
title: Design
description: "How pm-kit is built: principles, file formats, the pm.py and deck.py engines and the checks they run."
---

A set of skills for a project manager: a plan, a plan review, a risk log, a status deck, a status email and meeting minutes. It works in any harness (Claude Code, Codex, OpenCode) and with models that cannot open images.

## Principles

1. The model writes only JSON. Scripts build the files (xlsx, xml, pptx, docx, md), and every script answers with a report of `OK`, `INFO`, `WARN` and `ERR` lines with an address in the JSON (`tasks[3].end`).
2. After every build the script checks the file. Only a file without `ERR` is handed over.
3. Branching in the instructions depends only on conditions that can be checked: what the agent can do (open images, has a Google connector, has PowerPoint or LibreOffice), what the user asks for, what the script answered. The instructions say nothing about how strong the model is. The one exception is the reviewer in the plan review loop: it takes the strongest model available, or the same one if there is no choice.
4. A check of the meaning is a required step: a short list of questions in every SKILL.md.
5. Numbers: source values come only from the sources. Totals, shares, slices and differences are calculated by the script from a query in the JSON. Every number in the output can be traced to a cell or a query, and aggregates are checked against the sources. A number without a source is a `WARN`.
6. Files are not overwritten: a new version is saved next to the old one (`_v2`, `_v3`). The exception is a file that the same script built from the same JSON (a marker in the file properties) and the file was not edited after the build: the script stores a hash of what it wrote (xlsx: of cell values, in a workbook property; md and xml: in the marker line; docx: of the text; json from `import`: in the `source` key). A file edited by hand gets `_v2` next to it and an `INFO` "file was edited after the build".
7. Nothing goes outside without an explicit "yes" from the user: emails are drafts, upload to Google happens after a question.
8. The language of the labels the script adds is picked from the text (as in pptx-deck).
9. The skills are harness-neutral. SKILL.md files follow the Agent Skills standard (`name`, `description`, `compatibility`), name no harness and use no harness-specific tool, path or model: an agent needs only to read files and run `python3`. Skills find each other through `SKILL_DIR/../<name>`, so they are installed side by side in one folder (`~/.agents/skills`, linked into `~/.claude/skills`). Commands and Claude Code subagents are optional extras. The kit installs no primary OpenCode agent: it works inside the agent the user already has; the subagents take the model of the session (`model: inherit`). `tests/test_portability.py` enforces this.

## Contents

```
skills/
  pptx-deck/      slides (a standalone skill, depends on nothing)
  pm-kit/         entry point /pm and the shared engine scripts/pm.py
  project-plan/   plan: Excel with a Gantt chart, Google Sheet, XML for MS Project
  plan-review/    plan review, report, a corrected version
  raid-log/       log of risks, assumptions, issues and decisions
  status-deck/    status presentation or an update of the previous one
  status-note/    status email and meeting minutes (MoM)
  xlsx-check/     check of any Excel file and comparison with a Google Sheet
```

The thin skills contain only SKILL.md (and `references/` when needed). The code is in `skills/pm-kit/scripts/`, called as `python3 SKILL_DIR/../pm-kit/scripts/pm.py ...`. From `skills/pptx-deck/scripts/` the pm-kit engine takes the modules `util.py` (JSON, CSV, Excel cells, package self-install) and `sources.py` (links, project plans); it needs neither `deck.py` nor python-pptx. Only `status-deck` calls the slide build (`deck.py`, `figures.py`). `extract.py` does not depend on `deck.py` either and runs on its own: `extract.py FILE`. The dependency goes one way: pm-kit depends on pptx-deck. If `pptx-deck` is not found next to it, `pm.py` answers `ERR` with a hint to install the whole kit. `util.py` and `sources.py` are looked up in the skill's own `scripts` folder first, so a skill can also carry its own copy of the modules it needs.

All commands except `/pm` and `/pptx-deck` start with `pm-`, because Claude Code already has the built-in `/status` and `/plan`:

| Command | Skill |
|---|---|
| `/pm` | pm-kit: picks a skill by the request |
| `/pm-plan` | project-plan |
| `/pm-review` | plan-review |
| `/pm-raid` | raid-log |
| `/pm-status` | pm-kit: the weekly cycle, section "Status cycle" in its SKILL.md |
| `/pm-deck` | status-deck |
| `/pm-note` | status-note |
| `/pptx-deck` | pptx-deck |

The commands are installed to OpenCode (`~/.config/opencode/commands`) and to Claude Code (`~/.claude/commands`, except `pptx-deck`: that name is already taken by the skill there). In Codex the skills are called by name (`$pm-kit`) or by a request in your own words.

## Languages

The messages and labels the scripts add follow the language of the plan: English and Russian. Other languages get the English ones.

## Project plan: plan.json

```json
{
  "project": "Harbor Bikes city bike-share launch",
  "today": "2027-05-03",
  "calendar": {"workdays": [1, 2, 3, 4, 5], "holidays": ["2027-05-10"]},
  "people": {"Maya Chen": {"capacity": 1}},
  "tasks": [
    {"id": "1", "name": "Stations"},
    {"id": "1.1", "parent": "1", "name": "North district", "owner": "Maya Chen",
     "start": "2027-01-11", "end": "2027-03-31", "done": 100,
     "baseline": {"start": "2027-01-11", "end": "2027-03-26"}},
    {"id": "1.2", "parent": "1", "name": "South district", "owner": "Tom Reyes",
     "start": "2027-04-01", "end": "2027-06-30", "done": 20, "after": ["1.1"]},
    {"id": "2", "name": "Launch", "milestone": true, "start": "2027-07-01", "after": ["1.2"]}
  ]
}
```

- Dates are ISO `YYYY-MM-DD`. `end` is inclusive. A milestone (`milestone: true`) has only `start`; `end` equals `start`.
- A summary task is a task that has children (`parent`). The script calculates its dates and percent: dates from the children, percent as the average weighted by duration in working days. Dates typed by hand on a summary task are ignored with an `INFO`.
- `after` is a list of `id`, a finish-to-start link. `lag` (working days) is optional: `{"id": "1.1", "lag": 2}` is allowed in the `after` list next to a plain string.
- `done` is 0–100. `status` is optional and is set only to replace the calculated one: `done`, `work`, `plan`, `late`, `risk`, `ok`.
- `baseline` holds the baseline dates of a task. A separate baseline file is also allowed: `pm.py plan baseline plan.json` writes the dates into `baseline` of all tasks.
- `calendar` is optional, the default is Mon–Fri without holidays.

The calculated status: `done` at 100, `late` if `end < today` and not 100, `work` if `done > 0` or `start <= today`, otherwise `plan`.

Format checks (`pm.py plan check`): unique `id`; `parent` and `after` point to existing tasks; no cycles by `parent` and by `after`; `start <= end`; dates parse; `done` is in 0–100; a leaf task has dates or is a milestone. A violation is `ERR`.

## Engine: pm.py commands

The general form of the report: lines `LEVEL  address: message`, and the last line `Result: errors N, warnings M. File: …`. Exit code 1 on `ERR`.

| Command | What it does |
|---|---|
| `plan check plan.json` | format check |
| `plan build plan.json -o Plan.xlsx [--xml Plan.xml]` | Excel with the sheets Plan and Gantt, with `--xml` also MSPDI. Runs `xlsx-check` right after the build |
| `plan import FILE -o plan.json` | from xlsx or csv (headers as for roadmap in pptx-deck, plus "Owner", "Done / % complete"), from MS Project XML (with hierarchy, resources, baseline, percent) and .gan. A link instead of a file is allowed |
| `plan baseline plan.json` | fix the baseline plan (a new file version) |
| `plan show plan.json` | the plan as text: task tree, dates, owners, status, critical path. This is the text preview for the agent |
| `xlsx-check FILE.xlsx` | check of any Excel file (below) |
| `xlsx-compare FILE.xlsx OTHER` | compare values: OTHER is xlsx, csv, a link or a JSON export of a Google Sheet `{"Sheet": [[...], ...]}` |
| `review plan.json [--raid raid.json] [-o Review.md] [--fix]` | plan review, report; `--fix` makes mechanical fixes in a new version of plan.json |
| `raid check raid.json [--plan plan.json]` / `raid build raid.json -o RAID.xlsx` / `raid import RAID.xlsx -o raid.json` | risk log |
| `status plan.json [--raid raid.json] [--prev plan_prev.json] -o status.json` | status facts with the origin of every number |
| `status-deck status.json -o spec.json [--prev-spec old_spec.json]` | draft spec for pptx-deck; with `--prev-spec` it updates the previous spec |
| `note email status.json -o Email.md` | email draft |
| `note mom meeting.json -o Minutes.md [--docx Minutes.docx] [--apply plan.json raid.json]` | meeting minutes; `--apply` adds actions to the plan and decisions to the risk log as new file versions |

### Excel with a Gantt chart

- The Plan sheet: frozen header, filter on. Columns: ID, Task (indented by level, summary tasks in bold), Owner, Start, End, Duration (formula `NETWORKDAYS`), Done %, Status (a formula from the dates, the percent and the "Today" cell), After, Baseline start, Baseline end, Shift (formula, working days), Milestone.
- The "Today" cell above the table is `=TODAY()` by default if plan.json has no `today`.
- The Gantt sheet: rows refer to the Plan sheet by formulas, columns are weeks (days if the project is shorter than 6 weeks, months if it is longer than a year). Bars are conditional formatting by dates, colored by status; milestones are ◆ by a formula; the column of the current week is highlighted. If you change the dates on the Plan sheet, the bars move by themselves.
- Workbook properties: the marker `pm-kit:plan:<path to plan.json>`.

### MS Project XML

MSPDI: Project/Name, StartDate, Tasks (UID, ID, Name, OutlineLevel, OutlineNumber, Start, Finish, Duration `PT…H0M0S`, Milestone, Summary, PercentComplete, ConstraintType 4 and ConstraintDate = start, so that MS Project does not move the dates, PredecessorLink FS with LinkLag), Resources and Assignments by `owner`, Baseline. The build is checked by reading it back: tasks, dates and links match plan.json. The kit does not write `.mpp`: it is a closed binary format that only MS Project writes reliably, so the XML is the hand-over format and the user saves an `.mpp` from Project once if needed. Edits made in Project come back through `plan import` of the saved XML.

### xlsx-check

Checks any .xlsx: the file opens; no cells with errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`) in the cached values; formulas point to existing sheets; dates are dates and numbers are numbers (text that looks like a number or a date is a `WARN`); no empty rows inside the table; the ranges of conditional formatting and data validation stay inside the table; merged cells inside the table are a `WARN`. If LibreOffice is available, the file is recalculated in a copy and the recalculated values are checked; without it you get an `INFO` that no recalculation was done. For workbooks with the pm-kit marker it also checks: the structure of sheets and columns, the number of tasks equals the number of tasks in plan.json, the dates match.

### Google Sheets

1. Build the .xlsx and check it (`xlsx-check`).
2. Ask the user: "Upload the plan to Google Sheets?"
3. "No": hand over the .xlsx.
4. "Yes" and there is a Google Drive connector that uploads: upload with conversion to a Google Sheet, read the sheets back (the Google Sheets connector, `get_values`) into JSON `{"Sheet": [[...]]}` and run `xlsx-compare Plan.xlsx export.json`. Give the differences to the user. Hand over the link.
5. "Yes" but there is no connector: explain how to upload by hand, ask for a link with access by link, compare with `xlsx-compare Plan.xlsx LINK`.

## Plan review (plan-review)

The script checks, the agent adds remarks about the meaning from the list in SKILL.md.

After every batch of changes to the plan (`project-plan`: build, update, edits from Excel; `plan-review`: fixes by remarks) comes the review loop from `pm-kit/references/review-loop.md`: `pm.py review`, then an independent read-only reviewer compares the plan with the sources and looks for hidden errors. What the sources settle is fixed in a new version; what needs the user's data or decision becomes a question. The loop stops when a round brings no new blockers or important remarks, after three rounds (more only with the user's consent), or when the user asks to stop.

| Check | Level |
|---|---|
| format errors (`plan check`) | ERR |
| leaf task without an owner | WARN |
| task longer than 20 working days (threshold `--max-days`) | WARN |
| task with no links before or after (except the first and the last by dates) | WARN |
| milestone that nothing leads to | WARN |
| a successor starts before its predecessor ends (with lag) | ERR |
| the due date has passed and the task is not done | WARN |
| the start has passed and `done` = 0 | WARN |
| shift of the end against the baseline, working days | WARN if greater than 0 |
| one owner is busy in overlapping tasks above their `capacity` | WARN |
| tasks on the critical path without slack (a list) | INFO |
| the plan has no milestones | WARN |
| a task outside working days: start or end on a non-working day | INFO |

The critical path uses the `after` links and durations in working days, with early and late dates from the project start to the last task. The report `Review.md`: a one-line summary, then the remarks by importance with the tasks and what to do. `--json` prints the same as JSON for other scripts.

`--fix` (mechanics only, into a new version of plan.json): remove `after` that points to missing tasks, erase dates typed by hand on summary tasks, set `end = start` for milestones. The agent fixes the rest in the JSON by itself with the user's consent and runs the check again.

## Risk log (RAID): raid.json

```json
{"items": [
  {"id": "R1", "type": "risk", "title": "Supplier delays the frames", "owner": "Tom Reyes",
   "impact": "high", "probability": "medium", "mitigation": "Second supplier", "due": "2027-05-20",
   "status": "open", "tasks": ["1.2"], "date": "2027-04-12"}
]}
```

`type`: `risk`, `assumption`, `issue`, `decision`. `impact`, `probability`: `high`, `medium`, `low`. `status`: `open`, `closed`. Checks: a risk and an issue have an owner and mitigation; the due date has passed and the item is open; a high risk without mitigation is a WARN; a decision has a date and who made it (`owner`); `tasks` point to tasks of the plan when a plan is given. Excel: the sheets Risks, Assumptions, Issues and Decisions, conditional formatting by impact and due date, the marker `pm-kit:raid`.

## Status: status.json

`pm.py status` calculates the facts, every number with its origin:

- overall percent done (by duration), tasks done and total;
- done since the previous status (`--prev`) or in the last 7 days by end dates;
- shifts against the baseline and the previous version: task, was, now, working days;
- overdue tasks;
- milestones for the next 4 weeks and passed milestones;
- open risks and issues with high impact, decisions since the previous status;
- the overall traffic light with its rule in the file itself: red if a milestone is overdue or shifted by more than 10 working days; amber if there are overdue tasks, shifts or open high risks; otherwise green.

Format: `{"facts": {"done_pct": {"value": 62.5, "from": "plan.json: tasks, weighted by duration"}, ...}, "lists": {...}, "rag": {"value": "amber", "why": [...]}}`.

From status.json `status-deck` builds a draft spec for pptx-deck: the cover; a summary slide (traffic light, KPI, the conclusion in the title as a draft); milestones (timeline); the plan (roadmap or gantt from plan.json by `csv`); shifts (table); risks and decisions; what is needed from the audience; next steps. The slides built by the script carry `"auto": "<kind>"`. With `--prev-spec` the slides with the same marker are replaced and the others (written by the agent) stay in place. The script puts all the status numbers into the `data` of the spec as ready numbers with `from` (section "Numbers") under the same names as in status.json (`done_pct`, `tasks_late`, …), and refers to them in the slide text with `{name}`. So the numbers match the plan, and the agent uses the same names when it writes the conclusions. The build is `deck.py build`, the new version of the deck is saved next to the previous one.

## Email and meeting minutes

`note email`: the subject `Status: <project> — <traffic light as a word>, <date>`; the first line is the main point; done; next; shifts; risks and what is needed from the recipients. Only numbers from status.json. The output is Markdown to paste into a mail.

`note mom` works from `meeting.json`, which the agent writes from notes or a transcript:

```json
{"title": "Status meeting", "date": "2027-05-03", "participants": ["Maya Chen", "Tom Reyes"],
 "agenda": ["South district shift"],
 "decisions": [{"text": "Bring in a second supplier", "owner": "Tom Reyes"}],
 "actions": [{"text": "Agree the contract", "owner": "Tom Reyes", "due": "2027-05-10"}],
 "notes": ["The North district was delivered 3 days late"]}
```

Checks: every action has an owner and a due date, a decision has who made it; the due date of an action is not before the meeting date. The output is Markdown and, with `--docx`, Word without external libraries. `--apply` writes the actions into the plan as tasks (parent "Meeting actions") and the decisions into the risk log, both as new file versions.

## Numbers (pptx-deck, figures.py)

In the spec of a presentation (and in status.json, meeting.json) numbers need not be typed by hand, they can be calculated:

```json
{"data": {
   "q1": {"csv": "budget.xlsx", "sheet": "Actual", "op": "sum", "col": "Amount", "where": {"Quarter": "Q1"}},
   "by_area": {"csv": "budget.xlsx", "sheet": "Actual", "op": "sum", "col": "Amount", "by": "Area"},
   "growth": {"expr": "(q1 - q0) / q0 * 100"}
 },
 "sources": ["budget.xlsx", "report.docx"],
 "checks": [{"sum": ["by_area"], "equals": "total"}]}
```

- `op`: `sum`, `count`, `avg`, `min`, `max`, `value` (one cell: `row` by the value of the first column, or `where`). `by` gives a slice: a dictionary "group → value" in order of appearance.
- A ready number with its origin: `{"number": 62.5, "from": "status.json: facts.done_pct"}`, a ready slice: `{"numbers": {"North": 60}, "from": "…"}`. Without `from` it is an `ERR`. If `from` is `file.json: path.in.json`, the number is checked against the value in the file: a mismatch is an `ERR`, a missing file or key is a `WARN`. This is how the pm-kit engine passes the calculated status to the presentation.
- `expr` is arithmetic over other names: `+ - * /`, brackets, numbers, `round(x, n)`, `abs`. No `eval`: it is parsed with `ast` and a white list.
- Substitution into text: `{q1}` (the format follows the language of the deck and a sensible precision), `{q1:1}` is one decimal place, `{q1:%}` is with a percent sign. Substitution into numeric fields: the string `"=q1"`; for a slice `"=by_area"` in `values` and `"=by_area.keys"` in `categories`.
- `checks`: the `sum` of a list of names (a slice is expanded) `equals` a name or a number, with a tolerance `tol` (0.5% by default and at least 0.5). Automatic checks: the shares of a doughnut chart give 100 with a tolerance of 1; the total in a table (already there); one name has one value in the whole deck.
- Checking numbers typed by hand. If the spec has `sources` or `data`, the script collects all the numbers from the sources (table cells, numbers from the text of docx/pdf/md through extract) and all the calculated values. Every number in the slide text (except years 1900–2100, dates, slide numbers, numbers below 10 in lists and ordinals; in a KPI `value`, in `value` fields and in slide titles small numbers are checked too) is looked up among them, taking into account units (k, M, B, %), decimals and rounding to the shown precision. Not found is a `WARN` "number "45M" on slide 3 not found in sources and calculations". If there is neither `sources` nor `data`, one `INFO` line says the numbers were not checked.
- `deck.py trace spec.json` prints every name from `data` with its value and query and every number on the slides with its origin: a cell `budget.xlsx!Actual!C7`, a calculation `q1`, a text `report.docx`, or "not found"; it also shows how many cells and numbers matched, and warns when a number matched only an identifier column (ID, No).

## Checking the kit

- Tests: `tests/test_deck.py` (pptx-deck), `tests/test_pm.py` (engine), `tests/test_portability.py` (any harness: the standard, no harness names, install into a clean home), run with `python3 -m unittest discover -s tests`.
- Scenarios: `evals/<scenario>/` with `prompt.md`, source files and `check.json` (which files must appear, which checks must pass). `evals/run.py` runs a scenario through the chosen harness (`claude -p`, `codex exec`, `opencode run`) and checks the result with the scripts of the kit.
