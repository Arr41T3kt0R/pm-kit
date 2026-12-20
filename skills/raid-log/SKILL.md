---
name: raid-log
description: Keeps the RAID log of a project - risks, assumptions, issues, decisions - with owners, dates, impact and mitigation, builds it into Excel and checks that risks have mitigation and owners and that overdue items are visible. Use when asked for a risk log, a risk register, an issue list, a decision log, RAID; risk register, issue log, decision log; журнал рисков.
compatibility: Python 3.9 or newer. Needs the pm-kit and pptx-deck skills installed in the same skills folder. Works in any agent harness that reads Agent Skills; no harness-specific tools.
---

# raid-log

Part of the pm-kit set. The common rules of the set are in `SKILL_DIR/../pm-kit/SKILL.md`, section "Rules of the kit".

`SKILL_DIR` is the folder you read this file from. Run the commands yourself: `python3 SKILL_DIR/../pm-kit/scripts/pm.py ...`, on Windows `python SKILL_DIR\..\pm-kit\scripts\pm.py ...`. Do not read or edit the script code. The log format is in `SKILL_DIR/../pm-kit/references/raid.md`.

Talk to the user about risks, issues and decisions. Do not use the words JSON, script, command, and do not show the script output: retell it.

## What goes where

| Type | When |
|---|---|
| risk (`risk`) | may happen and affect the dates, the money or the result |
| assumption (`assumption`) | we take it as true without checking: "the supplier holds the price until June" |
| issue (`issue`) | has already happened and gets in the way |
| decision (`decision`) | someone made a decision the plan relies on |

If it is not clear whether it is a risk or an issue, ask: "Has it already happened or may it happen?"

## Steps

1. **Get the log.** If there is a `raid.json`, take it. If you got an Excel with a log: `pm.py raid import FILE.xlsx -o raid.json`. If there is no log, start a new one.
2. **Collect the items** from the request, notes, emails, meeting minutes and the plan. For each: what, the type, the owner, the due date, for risks the impact and probability (high, medium, low) and the mitigation. Do not invent what is not in the sources: leave it empty and ask in one message, at most three questions, for example "Who owns the risk of late frames? The default is the project manager".
3. **Link to the plan.** If an item concerns tasks of the plan, put their numbers in `tasks`.
4. **Check:** `pm.py raid check raid.json`, with a plan add `--plan plan.json`. Fix `ERR` and check again.
5. **Build the Excel:** `pm.py raid build raid.json -o RAID.xlsx`. The script checks the file itself.
6. **Hand over:** how many open risks and issues there are, which are high, what is overdue, what has no mitigation or owner. Ask what to add or close. For upload to Google, do as in `project-plan`, step 8.

## Before you hand over

1. Every risk and issue has an owner and mitigation, or the user knows where they are missing.
2. Decisions have a date and who made them.
3. Nothing is invented: everything is from the sources or the user's answers.
