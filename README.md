<div align="center">

# pm-kit

**Project management skills for any AI agent, even a small text-only model.**

Skills for Claude Code, Codex, OpenCode and any harness that reads `AGENTS.md`: a project plan in Excel with a Gantt chart, plan review, a risk log, a status deck, a status email and meeting minutes, plus the pptx-deck skill for any PowerPoint presentation.
The model writes the content as JSON; scripts build the files and check every one of them.

[![Tests](https://github.com/Arr41T3kt0R/pm-kit/actions/workflows/tests.yml/badge.svg)](https://github.com/Arr41T3kt0R/pm-kit/actions/workflows/tests.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue.svg)
![Claude Code](https://img.shields.io/badge/Claude_Code-skill-black.svg)
![Codex](https://img.shields.io/badge/Codex-skill-black.svg)
![OpenCode](https://img.shields.io/badge/OpenCode-skill-black.svg)
[![Context7](https://img.shields.io/badge/Context7-docs-blue.svg)](https://context7.com/arr41t3kt0r/pm-kit)
[![Last commit](https://img.shields.io/github/last-commit/Arr41T3kt0R/pm-kit.svg)](https://github.com/Arr41T3kt0R/pm-kit/commits/main)
[![PRs welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](CONTRIBUTING.md)

<img src="docs/images/overview.png" alt="Eight slides of a fictional bike-share launch plan built from examples/example.json: cover, table with a chart and risk cards, KPI cards, line and bar charts, section divider, Gantt chart, roadmap, checkpoints with gauges" width="820">

</div>

## What it does

| Skill | Command | What it does |
|---|---|---|
| pm-kit | `/pm` | Picks the right skill for the request. Start here if you do not know where to start |
| project-plan | `/pm-plan` | A project plan in Excel with a Gantt chart; in Google Sheets with your consent; a file for MS Project on request |
| plan-review | `/pm-review` | Reviews a plan: links, owners, long work items, overdue tasks, shifts, overload, critical path, missing stages. Gives a report and fixes the plan on request |
| raid-log | `/pm-raid` | A log of risks, assumptions, issues and decisions in Excel |
| status-deck | `/pm-deck` | A status presentation, or a new version of the previous one |
| status-note | `/pm-note` | A draft status email and meeting minutes in Markdown and Word |
| (the cycle) | `/pm-status` | The weekly cycle: update the plan, review it, update the risk log, build the deck and the email |
| xlsx-check | - | Checks any Excel file and compares it with a Google Sheet |
| pptx-deck | `/pptx-deck` | Any PowerPoint presentation: tables, charts, roadmaps, diagrams |

How it differs from "just ask the model":

- Numbers come only from your files. Totals, shares and comparisons are calculated by a script, and the report shows where each number comes from and whether the totals match the source.
- Every file is checked after the build: Excel for errors in cells and formulas, the deck for layout and numbers, the plan for links and dates.
- Your files are never overwritten. A new version is saved next to them (`Plan_v2.xlsx`, `Status_v3.pptx`).
- Emails are not sent. Nothing is uploaded to Google without your consent.

## Built for small and text-only models

Most skills expect a strong model that builds files itself and checks them by looking at renders. pm-kit does not.

- **The model only writes JSON.** Tasks, dates, owners, titles, numbers, rows of a table. No coordinates, no font sizes, no cell formatting, no HTML.
- **Scripts build and check all the files.** Excel with a Gantt chart, MS Project XML, slides, Word and Markdown letters. They measure text with real font metrics, keep everything inside the slide, and read every file back after the build.
- **Feedback is text.** Every problem comes back as `ERR` or `WARN` with an address and a list of fixes: `slides[2].rows[0][1] (table): table does not fit the height even at 8 pt. Options: …` or `tasks[3].end: ...`. A model without vision can act on it.
- **Previews are optional.** A model that can open images looks at them; a model that cannot works from the text view of the file and the check report.
- **Piloted on small models** without reasoning or vision: DeepSeek V4.1 Flash, MiMo V2.6 Flash and Claude Haiku each built a seven-slide deck with no errors.

## Quick start

In Claude Code, install it as a plugin in one step:

```text
/plugin install pm-kit --marketplace Arr41T3kt0R/pm-kit
```

The commands then come as `/pm-kit:pm`, `/pm-kit:pm-plan` and so on. Python 3.9 or newer is needed; the Python packages install themselves on first use.

For Codex, OpenCode, Gemini CLI and other harnesses, or for plain `/pm` commands in Claude Code, use the installer:

```bash
git clone https://github.com/Arr41T3kt0R/pm-kit.git
cd pm-kit
./install.sh
```

On Windows:

```powershell
git clone https://github.com/Arr41T3kt0R/pm-kit.git
cd pm-kit
powershell -ExecutionPolicy Bypass -File install.ps1
```

No terminal? Download the ZIP, unzip it and double-click `Install (Mac).command` or `Install (Windows).bat`. If it says "Python 3 is required", install it from python.org (on Windows, check "Add python.exe to PATH") and run the installer again.

The installer copies all skills to `~/.agents/skills` (Codex, OpenCode, Gemini CLI, DeepSeek Harness and other harnesses that read the [Agent Skills](https://agentskills.io) standard), links them into `~/.claude/skills` (Claude Code), adds the commands to OpenCode (and removes the **PM** and **Presentations** agents of earlier versions), adds the commands to Claude Code, and installs the Python packages. It needs Python 3.9 or newer.

| Harness | How to call |
|---|---|
| Claude Code | `/pm` and the other commands, or just ask |
| Codex | `$pm-kit` or `$pptx-deck`, or just ask |
| OpenCode | the commands, or just ask |
| Gemini CLI, DeepSeek Harness and other harnesses with Agent Skills | just ask: the skills are picked up from `~/.agents/skills`; slash commands are for Claude Code and OpenCode only |
| Anything else | add [`adapters/AGENTS.snippet.md`](adapters/AGENTS.snippet.md) to `AGENTS.md` or the system prompt |

**Upgrading from 0.1.x in OpenCode.** Earlier versions installed the primary agents **PM** and **Presentations**. Run the new installer to remove them; it leaves other files with these names alone. Or delete `PM.md` and `Presentations.md` from `~/.config/opencode/agents/` (on Windows `%USERPROFILE%\.config\opencode\agents\`) and restart OpenCode.

To see every step by hand, from `plan.json` to the Excel plan, the review, the status deck and the email, with the real reports, read [`docs/QUICKSTART.md`](docs/QUICKSTART.md).

The skills are harness-neutral: they follow the Agent Skills standard, name no harness, need no harness-specific tool and find each other only through the folder they are read from. Any agent that can read files and run `python3` can use them. [`tests/test_portability.py`](tests/test_portability.py) checks this on every push.

## Usage

Ask in plain words and attach your files:

> Build a plan for the Harbor Bikes city bike-share launch: start in January, launch by July, the team is Maya Chen, Tom Reyes and Ana Silva. Make it in Excel and upload it to Google Sheets.

> Review the plan in the attached file: will we make the launch?

> Prepare the Friday status: a deck for management and an email to the team. The previous status is in the folder.

> Here are the notes from the meeting: make the minutes and add the actions to the plan.

The agent asks a couple of questions, builds the files and tells you where they are.

### What is in the files

- **Plan.** Excel with the sheets Plan and Gantt. The Gantt bars follow the dates on the Plan sheet, so you can change a date and the bar moves. With MS Project in mind, you also get an XML file that opens there. Plans can be read from Excel, CSV, MS Project XML, GanttProject and links.
- **Risk log.** Excel with the sheets Risks, Assumptions, Issues and Decisions, with owners, impact, mitigation and due dates, checked for missing owners and overdue items.
- **Review.** A report `Review.md` with the remarks by importance and what to do. A fixed version of the plan is a new file next to the old one.
- **Status.** A deck with the traffic light, key numbers, milestones, shifts, risks and what is needed from the audience, and an email draft. The numbers are calculated from the plan.
- **Minutes.** Markdown and Word with decisions and actions; actions without an owner or a due date are marked, and you are asked about them.

## Presentations

The pptx-deck skill makes any PowerPoint presentation: tables, charts, roadmaps, Gantt charts, system diagrams. Tables and charts are native PowerPoint objects: you edit them as usual, and chart data opens in Excel.

| | |
|:---:|:---:|
| <img src="docs/images/table-and-chart.png" alt="A table of stations by district with highlighted percentage columns, a stacked column chart below it, and risk and action cards on the right" width="420"><br>**Tables and charts** with accent columns, totals and status cards | <img src="docs/images/roadmap.png" alt="A roadmap with five lanes, colored stage bars, a today line, milestones and a legend" width="420"><br>**Roadmaps** with lanes, stages, milestones and a today line |
| <img src="docs/images/gantt.png" alt="A Gantt chart with seven tasks, owners, milestones and a today line" width="420"><br>**Gantt charts** read straight from an Excel sheet or an MS Project plan | <img src="docs/images/diagram.png" alt="An architecture diagram: channels, gateway, orders, catalog, payments and shared services with arrows and a legend" width="420"><br>**Architecture diagrams** with groups, arrows and a legend |
| <img src="docs/images/kpi-and-bars.png" alt="Three KPI cards, a column chart with a dashed target line and two gauges" width="420"><br>**KPI cards, target lines and gauges** | |

More requests that work:

- "Build a roadmap from the Plan sheet in plan.xlsx"
- "Make a Gantt chart from this MS Project plan" (saved as XML) or from a GanttProject file
- "Take the numbers from this Google Sheet: https://docs.google.com/spreadsheets/d/…"
- "Draw a diagram of the payment systems, highlight the critical ones"
- "On slide 3 use columns instead of a line"
- "Fix the budget numbers on slide 2 and add a roadmap slide"
- "Copy slides 6 and 7 from the other deck into the appendix"
- "Remove the risks block from slide 7"
- "Put the changed slides into a separate file"
- "Use our template" (attach a `.pptx` or `.potx`: the deck takes its colors, fonts and master)

The original file is never changed. Each edit is saved next to it as a new version: `Report.pptx` → `Report_v2.pptx` → `Report_v3.pptx`. The design stays, slide numbers update themselves, and new slides get the same footer.

Blocks: `text`, `kpi`, `table`, `chart` (11 kinds, including combo charts on two axes), `gauge`, `bars`, `scheme`, `roadmap`, `gantt`, `timeline`, `image`. Slides can be `cover`, a dark `section` divider, or a normal content slide with rows of blocks. The full field reference is in [`references/spec.md`](skills/pptx-deck/references/spec.md); [`examples/example.json`](skills/pptx-deck/examples/example.json) and [`examples/showcase.json`](skills/pptx-deck/examples/showcase.json) build the slides above. The script also checks the plan itself: it warns about bars longer than six months, months with no work, load spikes and milestones placed before the work that leads to them.

The skill follows the habits of consulting decks and Microsoft's accessibility guidance: the audience first, titles that are conclusions, charts that carry a message with a unit and a source, a last slide that says what to decide and by when, alt text for tables, charts and pictures.

### Your own style

- **Theme.** A JSON file with the differences from [`themes/default.json`](skills/pptx-deck/themes/default.json), set with `"theme"` in the spec: colors, fonts, sizes, roadmap status colors.
- **Logo.** Put a PNG next to the theme and add `"label": {"path": "my-logo.png", "height": 0.32}`. It goes into the top right corner of every slide. There is no logo by default.
- **Your own template.** `"template": "my-template.pptx"` (or `.potx`): slides are built on its emptiest layout, the master is kept, colors and font come from the template.

## How it works

```
your request + files
        │
        ▼
 the agent reads the sources  ──►  text and tables from xlsx, csv, docx, pdf, pptx, MS Project XML, links
        │
        ▼
 the model writes JSON  (plan.json, raid.json, meeting.json, spec.json: content only)
        │
        ▼
 a script builds the file  ──►  .xlsx, .xml, .pptx, .docx, .md + report: OK / INFO / WARN / ERR with addresses
        │                              │
        │                              └── the model fixes ERR and builds again
        ▼
 the script checks the file again  ──►  numbers match the sources, no errors in cells, no overflow
        │
        ▼
 hand over  ──►  the path to the file, the traffic light, what to check by hand
```

## For developers

```
skills/pm-kit/SKILL.md                 entry point: choice of the skill, rules of the kit, status cycle
skills/pm-kit/scripts/pm.py            engine: plan, Excel, MS Project, checks, status, emails
skills/pm-kit/references/              formats of plan.json, raid.json, meeting.json
skills/pm-kit/examples/                example plan, risk log and minutes
skills/project-plan/SKILL.md           project plan
skills/plan-review/SKILL.md            plan review
skills/raid-log/SKILL.md               risk log
skills/status-deck/SKILL.md            status presentation
skills/status-note/SKILL.md            status email and meeting minutes
skills/xlsx-check/SKILL.md             Excel check and comparison with a Google Sheet
skills/pptx-deck/SKILL.md              instructions for the model: steps, format, rules
skills/pptx-deck/references/spec.md    full field reference
skills/pptx-deck/examples/             example.json, showcase.json
skills/pptx-deck/themes/default.json   default style
skills/pptx-deck/scripts/deck.py       build, extract, show, edit, pick, preview, trace
skills/pptx-deck/scripts/edit.py       edits a finished deck into a new version
skills/pptx-deck/scripts/extract.py    reads pptx, docx, xlsx, pdf, md, csv
skills/pptx-deck/scripts/sources.py    MS Project XML, GanttProject, links
skills/pptx-deck/scripts/util.py       JSON, CSV, Excel cells, package self-install; no python-pptx
skills/pptx-deck/scripts/preview.py    slide images via PowerPoint or LibreOffice
commands/                              OpenCode and Claude Code commands
adapters/                              Claude Code subagents, AGENTS.md snippet
docs/DESIGN.md                         how the kit works
evals/                                 scenarios for a run through a harness
tests/                                 self-check: test_deck.py, test_pm.py, test_review.py, test_status.py, test_portability.py
```

The model writes only the content. The script does the layout, picks font sizes, checks overflow and reports problems as text with the address of the block. Line breaks are measured with the metrics of the installed font (Arial, Liberation Sans or DejaVu Sans). The design of the kit is in [`docs/DESIGN.md`](docs/DESIGN.md).

```bash
python3 -m pip install -r skills/pptx-deck/requirements.txt -r skills/pm-kit/requirements.txt
python3 -m unittest discover -s tests
python3 skills/pm-kit/scripts/pm.py plan build skills/pm-kit/examples/plan.json -o /tmp/Plan.xlsx
python3 skills/pptx-deck/scripts/deck.py build skills/pptx-deck/examples/example.json -o /tmp/example.pptx
./install.sh --link     # link the installed skills to this folder while you work on them
./install.sh --agent    # also install the Claude Code subagents
python3 evals/run.py --harness claude    # scenarios through a harness
```

## Limitations

- Slides and files can be in any language. The words the scripts add themselves (months, quarters, legend, decimal mark, column names) come in English or Russian, picked from the text automatically; other languages get the English ones.
- A binary .mpp file is not read: save the plan as XML in MS Project (File → Save As → XML Format). Files for MS Project are checked by reading them back, but not opened in MS Project itself.
- Upload to Google Sheets and Google Slides depends on whether the agent has a Google Drive tool. Without it the agent explains how to upload by hand and compares the result by a link.
- Excel formulas are recalculated for the check only if LibreOffice is installed; otherwise the check works on the saved values and says so.
- Previews need PowerPoint (Mac, Windows) or LibreOffice. Export through PowerPoint on Windows is untested.
- `extract --spec` gives a draft: tables and charts carry over exactly, the texts of one slide are merged into one block, and tables drawn from shapes arrive as text.
- `copy` moves a slide from another deck as is; colors set by hand stay. To restyle a slide, the model reads it with `extract` and builds it again.
- PDF input needs `pdftotext` or `pypdf`. The skills install `python-pptx`, `openpyxl` and PyMuPDF themselves on first use if they are missing.
- On Windows, write specs with `extract -o spec.json`: redirecting with `>` breaks the encoding.

## Contributing

Bug reports, new checks and fixes are welcome: see [CONTRIBUTING.md](CONTRIBUTING.md) for the setup, the checks to run and the rules of the kit. Security problems go to [SECURITY.md](SECURITY.md), not to issues.

## License

[MIT](LICENSE) © 2026 Aleksandr Vakhrushev
