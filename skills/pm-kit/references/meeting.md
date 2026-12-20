# Meeting minutes format: meeting.json

```json
{"title": "Status meeting", "date": "2027-05-03",
 "participants": ["Maya Chen", "Tom Reyes", "Ana Silva"],
 "agenda": ["South district shift", "Second frame supplier"],
 "decisions": [{"text": "Bring in a second supplier", "owner": "Ana Silva"}],
 "actions": [{"text": "Agree the contract with the second supplier", "owner": "Tom Reyes", "due": "2027-05-10"}],
 "notes": ["The North district was delivered 3 days late"]}
```

| Field | What it is |
|---|---|
| `title`, `date` | the topic and the date of the meeting, required |
| `participants` | participants |
| `agenda` | agenda items |
| `decisions` | decisions: `text` is what was decided, `owner` is who made it |
| `actions` | actions: `text` is what to do, `owner` is who, `due` is the due date `YYYY-MM-DD` |
| `notes` | key points of the discussion, one thought per item |

Put in only what was said at the meeting. If there is no owner or due date, leave the field empty. The check marks it and you ask the user.
