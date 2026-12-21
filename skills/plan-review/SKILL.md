---
name: plan-review
description: Reviews a project plan like an independent expert - missing links, tasks without an owner, work items that are too long, overdue tasks, shifts against the baseline, overloaded people, a critical path without slack, missing stages - gives a report and, on request, corrects the plan as a new version. Reads a plan from Excel, MS Project (XML), GanttProject, CSV. Use when asked to check a plan, assess the dates, find weak spots, review a plan; review project plan, schedule check; проверить план.
compatibility: Python 3.9 or newer. Needs the pm-kit and pptx-deck skills installed in the same skills folder. Works in any agent harness that reads Agent Skills; no harness-specific tools.
---

# plan-review

Part of the pm-kit set. The common rules of the set are in `SKILL_DIR/../pm-kit/SKILL.md`, section "Rules of the kit".

`SKILL_DIR` is the folder you read this file from. Run the commands yourself: `python3 SKILL_DIR/../pm-kit/scripts/pm.py ...`, on Windows `python SKILL_DIR\..\pm-kit\scripts\pm.py ...`. Do not read or edit the script code. The plan format is in `SKILL_DIR/../pm-kit/references/plan.md`.

Talk to the user about the plan and its weak spots. Do not use the words JSON, script, command, and do not show the script output: retell it.

## Review

1. **Get the plan.** If there is a `plan.json`, take it. If you got an Excel, MS Project XML, .gan, CSV or a link: `pm.py plan import FILE -o plan.json`. If you got an .mpp, ask the user to save it as XML: "File → Save As → XML Format". If there is a risk log `raid.json`, use it too.
2. **Run the review:** `pm.py review plan.json -o Review.md`, with the log add `--raid raid.json`. The script checks links, owners, durations, overdue tasks, shifts against the baseline, the load of people and the critical path.
3. **Look at the plan yourself.** Run `pm.py plan show plan.json` and answer these questions:
   1) are there the stages without which a project is usually not delivered: agreeing the requirements, testing or acceptance, launch, training or handover;
   2) is there time for decisions and approvals outside the team;
   3) do the milestones match the dates the user named or those in the sources;
   4) is there slack before the key milestones, or does the critical path run tight;
   5) does one person do half of the work;
   6) do the high risks of the log have task-measures in the plan.
   Each finding is a remark with the task and what to do. Do not invent anything about dates and people: rely only on the plan, the log and the sources.
4. **Add your remarks** to `Review.md` as a section "Remarks on the content" after the remarks of the script.
5. **Hand over the report:** the result in one phrase (for example, "the plan is realistic, but the launch depends on one task and has no slack"), then three to five main remarks and the path to `Review.md`. Ask: "Fix the plan by these remarks?"

## Fixing on request

1. The script does the mechanical fixes (links to missing tasks, dates of stages typed by hand, milestone dates): `pm.py review plan.json --fix`. It writes a new version of the plan next to it.
2. Fix the rest in the new version of `plan.json` yourself, but only what the user agreed to: split a long work item, add a link, assign an owner, add a stage. Do not move dates without consent.
3. Go through the plan review loop in `SKILL_DIR/../pm-kit/references/review-loop.md`: the script, an independent reviewer, fixes, repeat. Say what is fixed and what is left.
4. If the plan was in Excel and the loop has not built a new one yet, build a new Excel by `project-plan`, step "Build the Excel".

## Before you hand over

1. All `ERR` are named, the main `WARN` are explained in plain words.
2. Your remarks are separate from the remarks of the review and rest on the plan, the log or the sources.
3. The original plan is not changed without consent, the fixes are in a new version.
4. After the fixes the plan review loop is done, the remaining remarks are named.
