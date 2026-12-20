---
title: pm-kit
description: "Project management skills for any AI agent, even a small text-only model. Excel plans with a Gantt chart, plan review, RAID log, status decks, status emails and meeting minutes."
---

**Project management skills for any AI agent, even a small text-only model.**

pm-kit is a set of [Agent Skills](https://agentskills.io) for Claude Code, Codex, OpenCode, Gemini CLI and any harness that reads the standard. It builds a project plan in Excel with a Gantt chart, reviews the plan, keeps a risk log, and makes a status deck, a status email and meeting minutes. The pptx-deck skill builds any PowerPoint presentation.

The model writes the content as JSON. Scripts build the files and check every one of them.

![Eight slides of a fictional bike-share launch plan: cover, table with a chart and risk cards, KPI cards, charts, Gantt chart, roadmap, gauges](images/overview.png)

## What it does

| Skill | Command | What it does |
|---|---|---|
| pm-kit | `/pm` | Picks the right skill for the request |
| project-plan | `/pm-plan` | A project plan in Excel with a Gantt chart; in Google Sheets with your consent; a file for MS Project on request |
| plan-review | `/pm-review` | Reviews a plan: links, owners, long work items, overdue tasks, shifts, overload, critical path, missing stages |
| raid-log | `/pm-raid` | A log of risks, assumptions, issues and decisions in Excel |
| status-deck | `/pm-deck` | A status presentation, or a new version of the previous one |
| status-note | `/pm-note` | A draft status email and meeting minutes in Markdown and Word |
| (the cycle) | `/pm-status` | The weekly cycle: update the plan, review it, update the risk log, build the deck and the email |
| xlsx-check | - | Checks any Excel file and compares it with a Google Sheet |
| pptx-deck | `/pptx-deck` | Any PowerPoint presentation: tables, charts, roadmaps, diagrams |

## Why it works with small models

- **The model only writes JSON**: tasks, dates, owners, titles, numbers. No coordinates, font sizes or cell formatting.
- **Scripts build and check every file**: Excel with a Gantt chart, MS Project XML, slides, Word and Markdown. Each file is read back after the build.
- **Feedback is text**: every problem comes back as `ERR` or `WARN` with its address in the JSON, so a model without vision can fix it.
- **Numbers come only from your files**: totals and shares are calculated by a script and checked against the source.
- **Your files are never overwritten**, emails are never sent, and nothing is uploaded to Google without your consent.

## Install

In Claude Code:

```text
/plugin install pm-kit --marketplace Arr41T3kt0R/pm-kit
```

For Codex, OpenCode, Gemini CLI and other harnesses:

```bash
git clone https://github.com/Arr41T3kt0R/pm-kit.git
cd pm-kit
./install.sh            # Windows: powershell -ExecutionPolicy Bypass -File install.ps1
```

Python 3.9 or newer is needed. Then ask the agent: "build a project plan for …", or type `/pm`.

## Next

- [Quick start](QUICKSTART): every step by hand, from `plan.json` to the plan, the review, the status deck and the email, with real script output.
- [Design](DESIGN): how the kit is built, the engine commands and the checks.
- [Source on GitHub](https://github.com/Arr41T3kt0R/pm-kit): README, the skills, examples and tests. MIT license.
