---
name: status-deck
description: Builds a PowerPoint status presentation of a project from the plan and the risk log - traffic light, key numbers, milestones, plan, shifts, risks, decisions, requests to management - or updates the previous status presentation as a new version. All numbers are calculated from the plan and checked against it. Use when asked for a status in slides, a report to management on a project, updating a status presentation; status deck, project status report slides; статусная презентация.
compatibility: Python 3.9 or newer. Needs the pm-kit and pptx-deck skills installed in the same skills folder. Works in any agent harness that reads Agent Skills; no harness-specific tools.
---

# status-deck

Part of the pm-kit set. The common rules of the set are in `SKILL_DIR/../pm-kit/SKILL.md`, section "Rules of the kit".

`SKILL_DIR` is the folder you read this file from. Engine commands: `python3 SKILL_DIR/../pm-kit/scripts/pm.py ...`, building slides: `python3 SKILL_DIR/../pptx-deck/scripts/deck.py ...` (on Windows `python` and `\`). Below it is just `pm.py` and `deck.py`. Do not read or edit the script code. The slides are built by the rules of the `pptx-deck` skill: read its SKILL.md, the sections "Structure for the audience", "Rules for a good slide", "Build report" and "Before you hand over".

Talk to the user about the project and about what the audience will see. Do not use the words JSON, spec, script, command, and do not show the script output.

## Steps

1. **Clarify who the status is for.** Do not ask again what has been said. Ask about the rest in one message:
   1) who the audience is and what they must decide - the default is "management, take note and help with blockers";
   2) the date of the status - the default is "today";
   3) whether there is a previous status presentation to update - the default is "no, I build a new one".
2. **Prepare the plan and the log.** You need `plan.json` and, if there is one, `raid.json`: if needed, turn the user's files into them with `project-plan` ("Edits from Excel") and `raid-log`. If the plan has not been reviewed since the last changes, review it with `plan-review`.
3. **Calculate the status:** `pm.py status plan.json --raid raid.json -o status.json`. If there is a previous version of the plan, add `--prev plan_prev.json`: then "done in the period" and the shifts are calculated from it. The numbers of the status (percent done, overdue tasks, shifts, milestones) come only from here.
4. **Make a draft of the slides:**
   - a new presentation: `pm.py status-deck status.json -o spec.json`;
   - updating a previous one built by this set: `pm.py status-deck status.json -o spec.json --prev-spec prev_spec.json`. The slides the script builds are updated, the slides added by hand stay in place. If the previous presentation was not built by this set, build a new one in its design: give it as `"template"` (see `pptx-deck`).
5. **Write the meaning.** In `spec.json` the titles of the slides the script built start with "DRAFT:". Rewrite all of them, otherwise the build gives a `WARN` for each such slide:
   - the title of every slide is a conclusion, not a topic: "The launch slips by two weeks because of frame deliveries", not "Dates";
   - on the summary slide put the main point of the period and what is needed from the audience;
   - requests to the audience are concrete: what, from whom, by when.
   Do not type numbers by hand. Put the values of the status in with `{name}` (the names are in `status.json`), so they match the plan. New numbers from other files only through `data` and `sources` (see `pptx-deck`, "Numbers from sources").
6. **Build:** `deck.py build spec.json -o Status.pptx`. The script does not overwrite the previous presentation and saves the new version next to it. Fix `ERR` and build again, at most three times. A `WARN` about a number without a source: find the source or remove the number. A `WARN` "draft title": rewrite the title by step 5.
7. **Check:** `deck.py extract Status.pptx` - read the slides in a row, the titles must make a story. If you can open images, make a preview (`deck.py preview Status.pptx`) and look at the overview sheet.
8. **Hand over:** where the file is, the traffic light and the main conclusion in one phrase, the list of titles, which numbers to check by hand if any are left. Offer a status email with `status-note`.

## Before you hand over

1. The titles are conclusions: the status is clear from them without the other slides.
2. All numbers come from `status.json` or from `data`, the build has no `WARN` about unconfirmed numbers.
3. There is a slide with what is needed from the audience, or the user said there are no requests.
4. The previous presentation is not overwritten.
