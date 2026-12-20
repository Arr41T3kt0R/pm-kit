# Plan format: plan.json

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

## Top level

| Field | What it is |
|---|---|
| `project` | the name of the project, required |
| `today` | the date statuses and overdue tasks are calculated for. Leave it out if you need today's date |
| `calendar` | working days of the week (1 is Monday) and holidays. The default is Mon-Fri without holidays |
| `people` | owners and their load: `capacity` 1 means one task at a time. Optional |
| `tasks` | the tasks in order, as they go in the plan |

## Task

| Field | What it is |
|---|---|
| `id` | the task number, a string, unique. Convenient as in the plan: `1`, `1.1`, `1.2` |
| `name` | the name, required |
| `parent` | the `id` of the stage the task belongs to. A stage is a task that has subtasks: the script calculates its dates and percent |
| `start`, `end` | dates `YYYY-MM-DD`, `end` is inclusive |
| `milestone` | `true` is a milestone: only `start` |
| `owner` | the owner |
| `after` | which tasks it depends on: `["1.1"]`. A delay in working days: `[{"id": "1.1", "lag": 2}]` |
| `done` | percent done, 0-100 |
| `status` | only to replace the calculated status: `done`, `work`, `plan`, `late`, `risk`, `ok` |
| `baseline` | baseline dates `{"start": …, "end": …}`. Set by `pm.py plan baseline` |
| `note` | a note |

The calculated status: 100% is done; the due date has passed and it is not 100% is overdue; started or the start has already passed is in progress; otherwise planned.

The script rejects the plan (`ERR`) if an `id` repeats, `parent` or `after` point to a missing task, there is a cycle, the start is after the end, a date does not parse, a percent is outside 0-100, or a work item has no dates.
