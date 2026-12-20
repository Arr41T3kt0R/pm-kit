---
name: status-note
description: Writes a draft status email of a project from the plan and the risk log and meeting minutes (MoM) from notes or a transcript - decisions, actions with owners and dates - in Markdown and Word; on request moves the actions into the plan and the decisions into the risk log. Sends nothing. Use when asked for a status email, a project update, meeting minutes, the results of a meeting, MoM; status email, meeting minutes; протокол встречи.
compatibility: Python 3.9 or newer. Needs the pm-kit and pptx-deck skills installed in the same skills folder. Works in any agent harness that reads Agent Skills; no harness-specific tools.
---

# status-note

Part of the pm-kit set. The common rules of the set are in `SKILL_DIR/../pm-kit/SKILL.md`, section "Rules of the kit".

`SKILL_DIR` is the folder you read this file from. Run the commands yourself: `python3 SKILL_DIR/../pm-kit/scripts/pm.py ...`, on Windows `python SKILL_DIR\..\pm-kit\scripts\pm.py ...`. Do not read or edit the script code. The minutes format is in `SKILL_DIR/../pm-kit/references/meeting.md`.

Do not send or forward emails and minutes: give the draft to the user. Do not use the words JSON, script, command, and do not show the script output.

## Status email

1. **Clarify** in one message, if it is not said, who the email is for and what they must do (the default is "the manager and the team, for information") and the date of the status (the default is "today").
2. **Calculate the status** if there is no `status.json` yet: `pm.py status plan.json --raid raid.json -o status.json` (see `status-deck`, step 3).
3. **Build the draft:** `pm.py note email status.json -o Email.md`. The script writes the subject and the sections only from the numbers of the status.
4. **Add to** `Email.md`, without changing the numbers:
   - the first line is the main point in one phrase: what is on plan, what is not and why;
   - in the requests: who must do what and by when;
   - remove the sections with nothing to say.
   Rules of the email: short, up to 150 words in the body unless the user asks for more; concrete dates instead of "soon" and "the other day"; no introductions and generic phrases like "hope you are well"; one topic per email.
5. **Hand over** the text of the email in the message so it can be copied, and the path to the file. Do not include the service line `<!-- pm-kit… -->` at the end of the file in the message. Ask what to change.

## Meeting minutes

1. **Read the notes or the transcript** (a file with `python3 SKILL_DIR/../pptx-deck/scripts/deck.py extract FILE`).
2. **Write `meeting.json`** by the format in `references/meeting.md`: the topic, the date, participants, agenda, decisions, actions, key points. Put in only what was said at the meeting. If an action has no owner or due date, do not invent them: leave them empty, the script will mark it and you ask the user.
3. **Build:** `pm.py note mom meeting.json -o Minutes.md --docx Minutes.docx`. Fix `ERR` and build again. Retell a `WARN` about actions without an owner or a due date to the user as a question: "The action "Agree the contract" has no due date. Set May 10?"
4. **Move into the plan and the risk log** only if the user agrees. Ask: "Add the actions to the plan and the decisions to the risk log?" On "yes": `pm.py note mom meeting.json -o Minutes.md --apply plan.json raid.json`. The script writes new versions of the plan and the log next to the old ones. Rebuild the Excel of the plan and the log with their skills.
5. **Hand over** the minutes as text in the message (without the service line `<!-- pm-kit… -->`) and the paths to the files. Ask who the user will send them to and offer a short cover email.

## Before you hand over

1. All numbers of the email come from the status, the minutes only from the notes.
2. Actions have an owner and a due date, or the user knows where they are missing.
3. Nothing is sent. The plan and the log are changed only with consent, as new versions.
