# Risk log format: raid.json

```json
{"items": [
  {"id": "R1", "type": "risk", "title": "Supplier delays the frames", "owner": "Tom Reyes",
   "impact": "high", "probability": "medium", "mitigation": "Agree with a second supplier",
   "due": "2027-05-20", "status": "open", "tasks": ["1.2"], "date": "2027-04-12"},
  {"id": "D1", "type": "decision", "title": "We bring in a second supplier", "owner": "Ana Silva",
   "date": "2027-05-03", "status": "closed"}
]}
```

| Field | What it is |
|---|---|
| `id` | the item number, unique: R for risks, A for assumptions, I for issues, D for decisions |
| `type` | `risk`, `assumption`, `issue`, `decision` |
| `title` | what exactly, in one phrase |
| `owner` | the owner; for a decision, who made it |
| `impact`, `probability` | impact and probability: `high`, `medium`, `low`. An issue has only impact |
| `mitigation` | the measures: what we do so the risk does not happen or the issue is solved |
| `due` | the due date of the measures or of solving the issue |
| `status` | `open` or `closed` |
| `tasks` | numbers of the plan tasks the item concerns |
| `date` | when the item appeared; for a decision, the date of the decision |
| `note` | a note |

The check marks: a risk or an issue without an owner or mitigation, a high risk without mitigation, an open item with a past due date, a decision without a date or without who made it, a link to a missing task of the plan.
