# Plan review loop

Review the plan after every batch of changes: the plan is built for the first time, new dates or tasks are added, the user sent an edited Excel, the plan is fixed by remarks. Do not review small edits inside one batch one by one: review the whole batch before you hand over the result.

## A round

Below, `plan.json` is the latest version of the plan: if the script wrote a new one next to it (`plan_v2.json` and so on), work with that one.

1. **Script.** `pm.py review plan.json`, with a risk log add `--raid raid.json`. Fix every `ERR` in a new version of the plan before the reviewer.
2. **Reviewer.** It needs fresh eyes, not a re-read of your own decisions.
   - If you can start a separate agent (a subagent), start one. Model: the strongest one available to you; if there is no choice, the same as yours. The agent only reads files and changes nothing.
   - If you cannot start a separate agent, review it yourself as a separate step: read the plan and the sources again, without relying on what you remember about your decisions.
   - Give the reviewer the paths to `plan.json`, the risk log `raid.json` if there is one, and the user's sources, the output of `pm.py plan show plan.json`, the script report, the user's answers about dates, people and scope (word for word), and the list of decisions already agreed with the user. Do not pass your own reasoning.
   - The reviewer's task: "Compare the plan with the sources and the user's answers. Find: differences in dates, milestones, owners, names and scope of work; work from the sources that is missing in the plan; hidden errors: a link to the wrong task, a milestone before its work, work after the deadline, duplicate tasks, mixed-up owners, a risk response without a task; contradictions between parts of the plan. For each remark: the task, what is wrong, where it shows in the source, the severity: blocker, important or minor. Do not suggest anything that contradicts agreed decisions. Do not invent dates or people. No remarks: say so."
3. **Sort the remarks.**
   - A blocker or an important remark that the sources settle: fix it in a new version of the plan, check `pm.py plan check plan.json`. If the Excel was built already, build it again: `pm.py plan build plan.json -o Plan.xlsx`, with `--xml Plan.xml` if the XML was made too. From then on work with the files the script named.
   - It needs the user's data or decision (no owner or date, disputed scope, a remark against an agreed decision, the fix moves the end date or a key milestone): do not fix it, ask a question. No answer: do not fix it, name it in the summary. In a review by `plan-review` its limits apply too: fix only what is agreed, do not move dates without consent.
   - A minor remark: do not fix it, name it in the summary.
   - A source disproves the remark: reject it and remember why, so you do not come back to it.
4. **Next round** with the new version of the plan, in the same order.

## When to stop

- The round brought no new blockers or important remarks.
- Three rounds are done. If blockers or important remarks are left, ask: "The review found N more remarks. Keep fixing?" "Yes": one more round; "no" or no answer: hand over as is and list what is left.
- The user asked to stop.

A remark that came back after a fix or contradicts an earlier round is not fixed a second time: ask the user.

## What to tell the user

Do not retell the rounds. At the end, in one or two sentences: what the review fixed, what is left and which questions need a decision.
