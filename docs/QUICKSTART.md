---
title: Quick start
description: "Every step by hand: from plan.json to an Excel plan with a Gantt chart, a plan review, a status deck and a status email, with real script output."
---

This walk-through runs every step by hand, the way an agent runs it for you. You write one JSON file; the scripts build the Excel plan, the MS Project file, the review, the status deck and the status email, and check each file. Every command and every report below was run on the files shown here.

## 1. Install

```bash
git clone https://github.com/Arr41T3kt0R/pm-kit.git
cd pm-kit
./install.sh            # Windows: powershell -ExecutionPolicy Bypass -File install.ps1
```

The installer copies the skills to `~/.agents/skills`, links them into `~/.claude/skills` and installs the Python packages (`openpyxl`, `python-pptx`). Python 3.9 or newer is needed.

All commands below use two scripts:

```bash
PM="python3 $HOME/.agents/skills/pm-kit/scripts/pm.py"        # plans, reviews, risk log, status, emails
DECK="python3 $HOME/.agents/skills/pptx-deck/scripts/deck.py" # PowerPoint decks
```

On Windows use `python` and `%USERPROFILE%\.agents\skills\...`. In the Claude Code plugin the scripts are in the plugin folder, under `skills/pm-kit/scripts/` and `skills/pptx-deck/scripts/`.

Every command answers with a report: lines `OK`, `INFO`, `WARN`, `ERR` with an address in the JSON, and a last line `Result: errors N, warnings M. File: …`. The exit code is 1 when there is an `ERR`. Fix the JSON at the address and run the command again.

## 2. Write plan.json

```json
{
  "project": "Harbor Bikes city bike-share launch",
  "today": "2027-03-01",
  "tasks": [
    {"id": "1", "name": "Stations"},
    {"id": "1.1", "parent": "1", "name": "North district", "owner": "Maya Chen",
     "start": "2027-01-11", "end": "2027-02-26", "done": 100},
    {"id": "1.2", "parent": "1", "name": "South district", "owner": "Tom Reyes",
     "start": "2027-03-01", "end": "2027-04-30", "done": 0, "after": ["1.1"]},
    {"id": "2", "name": "Mobile app", "owner": "Ana Silva",
     "start": "2027-01-18", "end": "2027-05-14", "done": 40},
    {"id": "3", "name": "Launch", "milestone": true, "start": "2027-05-17", "after": ["1.2", "2"]}
  ]
}
```

- `parent` makes a stage: the script calculates its dates and percent.
- `after` lists predecessors; a lag in working days is `{"id": "1.1", "lag": 2}`.
- `milestone: true` needs only `start`.
- Leave out `today` to calculate statuses for the current date.

All fields, the calendar, holidays and people's capacity are in [`skills/pm-kit/references/plan.md`](https://github.com/Arr41T3kt0R/pm-kit/blob/main/skills/pm-kit/references/plan.md).

You can also start from an existing file: `$PM plan import Plan.xlsx -o plan.json` reads Excel, CSV, MS Project XML, GanttProject `.gan` or a link.

## 3. Check and build the plan

```bash
$PM plan check plan.json
```

```text
OK   no issues
Result: errors 0, warnings 0. File: plan.json
```

```bash
$PM plan build plan.json -o Plan.xlsx --xml Plan.xml
```

```text
OK   file opens, sheets: 2 ("Plan", "Gantt")
INFO formulas without saved values: 146; workbook recalculated via Excel, recalculated values checked
OK   MS Project XML read back: tasks, dates, links, owners and baseline match
Result: errors 0, warnings 0. File: Plan.xlsx, Plan.xml
```

`Plan.xlsx` has two sheets. **Plan** holds the task table with formulas for duration, status and shift. **Gantt** draws the bars with conditional formatting, so they move when you change dates on the Plan sheet. `Plan.xml` opens in MS Project and in tools that read MSPDI.

The recalculation line depends on what is installed: Excel or LibreOffice recalculate the formulas and the script checks the values; without them the script checks the formula text.

## 4. Read the plan as text

```bash
$PM plan show plan.json
```

```text
Project: Harbor Bikes city bike-share launch. Today: 2027-03-01. Tasks: 5 (summary 1, milestones 1). Done: 42%.

ID   Task              Owner      Start       End         Done  Status       Shift  Slack
1    Stations                     2027-01-11  2027-04-30  44%   In progress
1.1    North district  Maya Chen  2027-01-11  2027-02-26  100%  Done                11
1.2    South district  Tom Reyes  2027-03-01  2027-04-30  0%    In progress         11
2    Mobile app        Ana Silva  2027-01-18  2027-05-14  40%   In progress         1
3    ◆ Launch                     2027-05-17  2027-05-17  0%    Planned             0

Critical path (the chain to the project end): 2 → 3. Project ends 2027-05-17, 91 wd.
```

Slack is in working days: how far a task can slip before it moves the project end.

## 5. Review the plan

```bash
$PM review plan.json -o Review.md
```

```text
WARN tasks[1]: 1.1 "North district" — lasts 35 workdays (limit 20)
WARN tasks[2]: 1.2 "South district" — lasts 45 workdays (limit 20)
WARN tasks[3]: 2 "Mobile app" — lasts 85 workdays (limit 20)
INFO tasks: critical path (the chain that sets the end date): 2 → 3. Project end 2027-05-17
Result: errors 0, warnings 3. File: plan.json, Review.md
```

The review checks links, owners, task length, overdue tasks, baseline shifts, people's load and the critical path. Change the length limit with `--max-days 60`, add the risk log with `--raid raid.json`, and apply mechanical fixes to a new version of the plan with `--fix`.

## 6. Status facts, deck and email

```bash
$PM status plan.json -o status.json
```

```text
OK   status: green; done 41.8%, overdue tasks 0, slips 0
INFO --raid: no log given: no facts about risks, issues and decisions
INFO no baseline and no --prev: project end slip was not calculated
Result: errors 0, warnings 0. File: status.json
```

`status.json` holds the facts and the traffic light, and records where every number comes from. To report the slip of the project end, save a baseline first (`$PM plan baseline plan.json`) or pass the previous plan with `--prev plan_old.json`.

```bash
$PM status-deck status.json -o spec.json
$DECK build spec.json -o Status.pptx
```

```text
OK   slides: 5, draft titles: 4 (rewrite them as conclusions), numbers in data: 8
Result: errors 0, warnings 0. File: spec.json
```

```text
OK   slide 1 "Harbor Bikes city bike-share launch"
WARN slide 2 "DRAFT: Summary: project is green"
     WARN slides[1].title: draft title: rewrite it into the takeaway of the slide
...
Result: errors 0, warnings 4. File: Status.pptx
```

The draft titles are left for the author on purpose: a slide title states the takeaway, and only the author knows it. Rewrite the titles in `spec.json` and build again; the warnings go away.

```bash
$PM note email status.json -o Email.md
```

```text
OK   e-mail draft built from status.json, nothing sent
Result: errors 0, warnings 0. File: Email.md
```

## 7. Any deck from your own spec

`deck.py` builds any presentation, not only status decks. A spec with a table and a chart:

```json
{
  "title": "Harbor Bikes: Q1 review",
  "slides": [
    {"type": "cover", "title": "Harbor Bikes: Q1 review", "subtitle": "Stations and riders", "date": "1 April 2027"},
    {"title": "North is ahead of plan, South has not started",
     "rows": [[
       {"type": "table", "heading": "Stations by district",
        "columns": ["District", "Planned", "Built"],
        "rows": [["North", 60, 64], ["South", 40, 0], ["Total", 100, 64]], "total": true},
       {"type": "chart", "kind": "bar", "heading": "Built stations",
        "categories": ["North", "South"], "series": [{"name": "Built", "values": [64, 0]}]}
     ]]}
  ]
}
```

```bash
$DECK build deck.json -o Review.pptx
```

```text
INFO sources: slide numbers are not checked against sources: the spec has no sources and no data
OK   slide 1 "Harbor Bikes: Q1 review"
OK   slide 2 "North is ahead of plan, South has not started"
Result: errors 0, warnings 0. File: Review.pptx
```

Each slide has `rows` of blocks: `text`, `kpi`, `table`, `chart`, `gauge`, `bars`, `scheme`, `roadmap`, `gantt`, `timeline`, `image`. Give the deck `sources` (CSV, Excel or links) and the script checks every number on the slides against them. All block fields are in [`skills/pptx-deck/references/spec.md`](https://github.com/Arr41T3kt0R/pm-kit/blob/main/skills/pptx-deck/references/spec.md).

## More

| Task | Command | Format |
|---|---|---|
| Risk log (RAID) | `$PM raid build raid.json -o RAID.xlsx` | [`raid.md`](https://github.com/Arr41T3kt0R/pm-kit/blob/main/skills/pm-kit/references/raid.md) |
| Meeting minutes | `$PM note mom meeting.json -o Minutes.md --docx Minutes.docx` | [`meeting.md`](https://github.com/Arr41T3kt0R/pm-kit/blob/main/skills/pm-kit/references/meeting.md) |
| Check any Excel file | `$PM xlsx-check Report.xlsx` | |
| Compare Excel with a source | `$PM xlsx-compare Report.xlsx source.csv` | |
| Edit an existing deck | `$DECK edit Status.pptx edits.json` | [`spec.md`](https://github.com/Arr41T3kt0R/pm-kit/blob/main/skills/pptx-deck/references/spec.md) |

Ready examples: [`skills/pm-kit/examples/`](https://github.com/Arr41T3kt0R/pm-kit/tree/main/skills/pm-kit/examples/) and [`skills/pptx-deck/examples/`](https://github.com/Arr41T3kt0R/pm-kit/tree/main/skills/pptx-deck/examples/). How the kit is built: [`DESIGN.md`](https://github.com/Arr41T3kt0R/pm-kit/blob/main/docs/DESIGN.md).
