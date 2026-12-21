---
name: pptx-deck
description: Builds and edits PowerPoint (.pptx) presentations with editable tables, charts, roadmaps and Gantt charts from a task, documents, data or an old .pptx. Works with models that cannot open images, because a script does the layout and the checks. Use when asked for a presentation, slides, a deck, a roadmap, a project schedule, a report in slides, PowerPoint or pptx; make a presentation, slides, deck, roadmap, gantt.
compatibility: Python 3.9 or newer. Works in any agent harness that reads Agent Skills; no harness-specific tools.
---

# pptx-deck

The user wants a finished deck, not technical details. Do all the technical work yourself and talk with the user only about the content of the presentation.

## How to talk to the user

- Answer in the language the user writes in, and write the slides in it unless they ask otherwise. The script picks the language of its own slide labels from the deck text by itself.
- Write short and plain, like a colleague. Do not use the words JSON, spec, script, command, terminal, Python.
- Do not show the user code, commands or the build report. Do not ask them to run or install anything.
- Ask questions in one message, as a numbered list, at most three at a time. Offer a default answer for each question.
- If the user does not answer, says "up to you", or you cannot ask, decide yourself and go on.
- Never answer "this is not possible" and never drop the task. The script has no hard bans, only hints. If something does not fit or looks bad, offer two or three ways out, for example: "A diagram with 12 systems is small. I can: 1) give it the whole slide; 2) split it into two slides, channels and core; 3) fold the reference systems into one box. Shall I do the first?"
- Offer first the options that keep everything the user asked for: content, data and number of slides. You may change the layout inside a slide without asking: move a block to the next row, change block widths. Removing content, folding it or moving it to another slide needs the user's consent.
- No answer: do the first option that removes nothing and say what you did. If there is none, keep it as the user asked, say plainly that it came out small, and list the options.

## Workflow

`SKILL_DIR` is the folder you read this file from. Run the commands yourself: `python3 SKILL_DIR/scripts/deck.py ...`, on Windows `python SKILL_DIR\scripts\deck.py ...`. Do not read or edit the script code: everything you need is in this file and in `references/spec.md`. If the script did the wrong thing, tell the user what exactly and go on. If `python3` (on Windows `python`) is not found, build nothing and tell the user: "This needs Python 3.9 or newer. Install it from https://www.python.org/downloads/ (on Windows tick Add Python to PATH) and let me know". The script installs the packages for PowerPoint and Excel itself on first run.

First choose the mode:
- the user gave a finished .pptx and asks to fix it (numbers, text, slide order, add a slide) — **edit**, section below;
- the user asks for a new presentation or "redo it in a new style" — **build**, steps 1–10.

If the user gave a .pptx and it is unclear what they want, ask: "Fix this presentation and keep its design, or build a new one?" With no answer, choose edit.

If the user gave a link to a file (Google Sheets, Docs, Slides, Drive, or a direct link to a .xlsx, .csv, .pptx), run `extract` on the link itself and put the link straight into `"csv"`: the script downloads it. If the script says the link needs a sign-in, download the file with a Google Drive tool. If there is no such tool, ask: "Open the file, choose File → Download, pick the Microsoft format and send me the file". A link to an ordinary web page is not a file: read the page with your own tools.

1. **Clarify the audience.** Always know these before the plan. Take what the request already says; ask only about the rest, in one message:
   1) who the audience is and what they must decide or do after the presentation — the default is "management, approve the plan";
   2) will it be presented live or sent to read — the default is "sent to read";
   3) how many slides and where the numbers come from, if the user attached no files — the default is 6–10 slides, and where numbers are missing, the slide says so.
   Then pick the structure from the table "Structure for the audience".
2. **Read the sources.** For each user file run `python3 SKILL_DIR/scripts/deck.py extract FILE`. Supported: pptx, docx, xlsx, pdf, md, txt, csv and project plans (MS Project XML, GanttProject .gan). To rebuild a finished presentation, run `python3 SKILL_DIR/scripts/deck.py extract OLD.pptx --spec --assets images -o spec.json` (`images` is the folder for pictures) and edit that draft. Do not retype a plan, budget or schedule from Excel: the blocks `table`, `chart`, `roadmap` and `gantt` read the sheet themselves via `"csv": "plan.xlsx", "sheet": "Plan"`. `roadmap` and `gantt` read a project plan the same way: `"csv": "plan.xml"`. If the user sends a binary .mpp, ask: "Open the plan in MS Project, choose File → Save As → XML Format and send me that file".
3. **Propose a plan and chart types.** Send the user a list of slide titles: read one after another, they must tell the whole story. For each set of numbers and dates propose a chart type in plain words, for example: "Ticket trend: line or columns? I suggest a line". Names of types for the user: columns, bars, line, doughnut, table, roadmap, Gantt chart, systems diagram. If there is no answer, choose yourself with the table "What to choose".
4. **Write `spec.json`** after the sample below and put it next to the future presentation. Take facts, numbers, dates and names only from the sources. Do not calculate totals, shares, slices or differences in your head: describe them in `data` (`sum`, `avg`, `by`, `expr`), put them into slides as `{name}` and `"=name"`, and add a check to `checks`. List the files the numbers and texts come from in `sources`. The format and examples are in "Numbers from sources" in `references/spec.md`. Do not guess the year or the dates. If data is missing, say so on the slide.
5. **Build:** `python3 SKILL_DIR/scripts/deck.py build spec.json -o NAME.pptx`. If `NAME.pptx` already exists and was not built from this spec, the script leaves it as is, saves the new version next to it (`NAME_v2.pptx`) and says so in an `INFO` line: give the user the file with the new name. It cannot write over a template (`ERR`).
6. **Read the report** (section "Build report"). Fix every `ERR` line in `spec.json` and build again. Fix `WARN` lines if it is easy. Rebuild at most three times.
7. **Check yourself** with the list "Before you hand over".
8. **Show the layouts.** Run `python3 SKILL_DIR/scripts/deck.py preview NAME.pptx`. The script makes a folder "NAME (preview)" with slide images and an overview sheet `all.png`. If you can show images, show `all.png`. Hidden slides are not in the preview; the script says how many it skipped. If the script says it cannot make a preview, skip this step.
9. **Hand over the result** in plain words: where the file is, how many slides, the list of titles. Ask what to change.
10. **If the user wants it in Google.** If you have a Google Drive tool that uploads files, upload the .pptx with conversion to Google Slides and send the link. If not, explain: "Open drive.google.com, click New → File upload, choose the file, open it and choose File → Save as Google Slides".

The user asks to change a presentation you built: change `spec.json` and repeat steps 5–8.

## Editing a finished presentation

The author's design stays: only the named texts, cells, chart data and slide order change. The source file does not change; the result is saved next to it under the next version number: `Report.pptx` becomes `Report_v2.pptx`, then `Report_v3.pptx`.

1. Run `python3 SKILL_DIR/scripts/deck.py show FILE.pptx`. The script prints the slides, shape numbers (`[shape 5]`), table rows and chart data.
2. Write `edits.json` next to the file. Take slide and shape numbers, including in `after`, from the `show` output: they do not change, even if slides are deleted or moved in the same `edits.json`.
   ```json
   {"edits": [
     {"op": "replace", "find": "$42M", "to": "$45M"},
     {"op": "text", "slide": 2, "shape": 3, "text": "Budget grew to $45M"},
     {"op": "cell", "slide": 3, "shape": 7, "row": 2, "col": 3, "text": "91%"},
     {"op": "block", "slide": 3, "below": 7, "block": {"type": "text", "plain": true, "text": "Conclusion: ..."}},
     {"op": "add", "after": 3, "slide": {"title": "Conclusion in one phrase", "blocks": [{"type": "roadmap", "...": "..."}]}},
     {"op": "move", "slide": 6, "after": 1},
     {"op": "remove", "slide": 5, "shape": 17},
     {"op": "delete", "slide": 4}
   ]}
   ```
   The other operations (`chart`, `notes`, `copy`, `hide`, `font`) and all fields are in `SKILL_DIR/references/spec.md`, section "Editing".
   - Change numbers and words with `replace`: with the `slide` field it works only on that slide. `text` replaces the whole text of a shape; it also fills the "empty placeholders" from `show`. In `cell`, row 1 is the table header, counting from 1.
   - `remove` takes a whole block off the slide: give the number of any of its shapes from `show`. The place stays empty. If the slide looks empty after that, use `block` with `instead_of` instead of `remove` and put the block you need there.
   - `block` puts any block on a finished slide: `below` — under the shape with that number, `instead_of` — in place of the shape. If it does not fit, you get `ERR`: shorten the block or use `instead_of`. Write the text under a table or chart with `"plain": true`.
   - If you changed numbers or the composition, find the titles and captions in the `show` output that mention them and fix those too.
   - A new number changes other numbers (totals, shares, a breakdown by rows) and there is no data for them: do not invent a breakdown. Change what the user said, leave the rest, and ask when you hand over: "The table total is 240 and the shares come from it. How should I split the 12 new stations?"
   - If several slides fit a description ("roadmap"), take the one with that word in the title and name it when you hand over.
3. Run `python3 SKILL_DIR/scripts/deck.py edit FILE.pptx edits.json`.
4. If the report has `ERR`, the file is not saved. Fix `edits.json` and run again. Fix a `WARN` about text that does not fit: shorten the text or move part of it to a new slide with `add`. If it still fails after two tries, hand over the file and tell the user which slide to check. Do not delete old versions: they are the edit history.
5. Show the layouts with `preview` and hand over the result: name the new file and list what changed. Make the next edits in the new file: `show`, then `edit`.

To get only some slides as a separate file, run `python3 SKILL_DIR/scripts/deck.py pick FILE.pptx 3,5,8`. The result is "FILE (slides 3, 5, 8).pptx".

On the first run the script installs the PowerPoint component itself. If it says the install failed, retell its message to the user in your own words.

## spec.json format

**All block fields and examples are in `SKILL_DIR/references/spec.md`. Read the section of the block you need before you write it.** A finished presentation with every block: `SKILL_DIR/examples/example.json`.

```json
{
  "title": "File title",
  "footer": "Project · 2027 plan",
  "slides": [
    {"type": "cover", "kicker": "Project", "title": "Presentation title", "subtitle": "Subtitle", "author": "Team", "date": "December 20, 2026"},
    {"type": "section", "number": "01", "title": "Section name"},
    {
      "kicker": "Section",
      "title": "Slide conclusion in one phrase",
      "rows": [
        [ {"type": "table", "w": 2, "...": "..."}, {"type": "chart", "...": "..."} ],
        [ {"type": "text", "tone": "orange", "tag": "Risk", "heading": "...", "text": "..."} ]
      ],
      "notes": "Text for the speaker"
    }
  ]
}
```

- `cover` is the title slide, `section` is a dark divider, a normal slide has no `type`. `kicker` is a section label above the title, `footer` is a line at the bottom of every slide.
- `rows` are the rows of the slide from top to bottom; each row is a list of blocks from left to right. If there is one row, you can write `"blocks": [...]` instead of `rows`.
- `w` is the share of the row width for a block, 1 by default: with `w` 3 for the diagram and `w` 1 for its neighbor, the diagram is three times wider.
- Put up to three blocks in a row and up to six on a slide. If the user asks for more, do it: the script only warns.

The fields `heading`, `subtitle`, `badge`, `tag`, `tone` (`blue`, `green`, `orange`, `red`, `gray`, `dark`) work on any block.

| type | Use for | Required fields |
|---|---|---|
| `text` | Paragraph or list, conclusion, risk, action | `text`: a string or a list of strings |
| `kpi` | Big number with a note | `value`; optional `label`, `text` |
| `table` | PowerPoint table | `columns`, `rows` or `csv` |
| `chart` | PowerPoint chart, data is edited in Excel | `kind`, `categories`, `series` or `csv` |
| `gauge` | Speedometer: share of a target | `value` or `items` |
| `bars` | Columns or bars made of shapes: any text as labels, a target line | `categories`, `series` |
| `scheme` | Systems diagram: groups in columns, link arrows | `columns` |
| `roadmap` | Roadmap: lanes, stages over time, milestones | `lanes` |
| `gantt` | Gantt chart: one task per row | `tasks` |
| `timeline` | Stages in order, without a time scale | `items` |
| `image` | Picture from a file | `path`; optional `caption` |

Examples of the most common blocks:

```json
{"type": "text", "tone": "orange", "tag": "Risk", "heading": "Supplier delay", "text": ["E-bike delivery **slipped** to March", "Need an answer by January 15"]}
{"type": "table", "columns": ["District", "Stations", "%"], "rows": [["North", 60, "90%"], ["Total", 85, "71%"]], "total": true}
{"type": "chart", "kind": "column", "format": "0%", "categories": ["Q1", "Q2"], "series": [{"name": "permitted", "values": [0.71, 0]}]}
{"type": "roadmap", "start": "2027-Q1", "end": "2027-Q4", "lanes": [{"name": "Stations", "items": [{"start": "2027-Q1", "end": "2027-Q2", "text": "North district", "status": "done"}, {"date": "2027-12-20", "text": "Full coverage"}]}]}
{"type": "gantt", "tasks": [{"name": "Site survey", "start": "2026-06", "end": "2026-07", "status": "done"}, {"name": "Launch", "date": "2026-07-29"}]}
```

Dates: `2027-07-29`, `2027-07`, `2027-Q3`, `Q3 2027` or `2027`. Stage statuses `status` and their legend labels: `done` — "Done", `work` — "In progress", `plan` — "Planned", `late` — "Delayed", `risk` — "At risk", `ok` — "Ready to launch". The month scale is chosen automatically if the map is no longer than 13 months, otherwise the scale is by quarter.

What to choose:
- comparing values — `column` or `bar`;
- change over time — `line`;
- two related values over time — `combo`;
- share of a target, coverage, percent done — `gauge`;
- columns with text labels or a target line — `bars`;
- systems, circuits and integrations — `scheme`;
- parts of a whole — `stacked_column` or `doughnut`;
- exact numbers — `table`;
- plans across several areas — `roadmap`;
- a list of tasks with dates and owners — `gantt`;
- three to six steps without dates — `timeline`.

## Structure for the audience

| Audience | Order of slides | Detail |
|---|---|---|
| Executives, board, steering committee | Answer first: slide 2 is a summary with the conclusion, the numbers behind it and the decision you ask for. Then 3–5 slides of evidence, then risks, then the decision and next steps | Least detail. Everything else goes to an appendix after a `section` slide "Appendix" |
| Management status update | Status in one slide (done, in progress, late), then plan vs fact, risks with owners, decisions needed | Medium detail: numbers and dates, no method |
| Working team, experts | Goal, current state, analysis, options with pros and cons, plan with owners and dates | Most detail: method, assumptions, full tables |
| Clients, partners, external | Their problem or goal, the proposal, proof (numbers, cases), terms, next step | No internal terms and abbreviations; explain every number |
| Wide audience, training, all-hands | Why it matters, three to five key messages, what changes for them, where to ask | One idea per slide, big numbers and visuals, little text |

- Sent to read: titles are full sentences, every slide is clear without a speaker, write the units and the source on the slide.
- Presented live: less text on slides, the details go to `notes`.
- More than ten slides: add an agenda slide after the cover and a `section` slide before each part.
- The last slide is the ask or the next steps: what to decide, who does what, by when. Do not end with "Thank you" or "Questions".

## Rules for a good slide

- Answer first: the conclusion goes in the title and the first slides, the evidence after it.
- Every slide title is unique. Read the titles alone, one after another: they must tell the story. The blocks on a slide prove its title and nothing else.
- Group the content so the parts do not overlap and nothing is missing: for example, by district, by quarter or by stage.
- One idea per slide. The title is a fact or a conclusion in plain words: "Station rollout for 2027", "Only Q1 stations have permits". Put a number in the title only if it is the point of the slide. A title like "Scope" tells the reader nothing. Do not write exclamations or promises like "Breakthrough in coverage!".
- No more than three accent colors on a slide; the rest are plain cards.
- A text block has at most six items; an item has up to 15 words.
- A chart `heading` says what it shows; its `subtitle` gives the unit and the source, for example "EUR m, source: finance report Q3".
- Pick the chart by the message: comparison — columns or bars, sorted by value unless the order is natural (months, stages); change over time — a line; parts of a whole — at most five shares. Color the one series or column that matters with `tone` and keep the rest gray. Use one color for one thing in the whole deck.
- Tables: at most seven columns and ten rows on a slide, otherwise split the table or show it as a chart. Put the unit in the column header, write numbers with the same precision, highlight the key column with `accent`, add a total row with `total`.
- Write the same thing the same way across the deck: dates, units, names of products and places.
- Give every `image` an `alt` text: what the picture shows. Tables and charts get it from `heading`.
- For ordinary tables and charts use only `table` and `chart`; use `bars`, `gauge` and `scheme` only in their cases from the table "What to choose".
- Make risks, actions and conclusions a `text` block with `tag` and `tone`: risk is `orange`, action is `blue`, effect is `green`, main conclusion is `dark`.
- Separate the parts of a long presentation with a `section` slide. Put details for the speaker in `notes`.

## Before you hand over

Go through the finished presentation and answer these questions. Fix what you find before you hand over, and tell the user about what cannot be fixed.
1. Is every number taken from the sources or calculated from them? There are no assumptions without a source. The report has no `WARN` about unconfirmed numbers, or the user is told which numbers to check.
2. Do the same figures match on different slides: totals, headcount, percentages, dates?
3. Do total rows match the sum of the rows, and shares match the totals?
4. Where would the audience ask an awkward question on this slide? Is the answer on the slide or in the notes?
5. Read only the titles from first to last. Do they tell the story? Does the audience get the answer in the first two slides?
6. Does the structure fit the audience (table "Structure for the audience")? Does the last slide say what to decide or do, who and by when?
7. Does every chart and table have a unit and a source?
8. Are titles facts in plain words, and is a number in a title only if it is the point of the slide?
9. Are dates and deadlines written the same way throughout the presentation?

## Build report

Report lines: `OK` — slide built, `WARN` — warning, `INFO` — what the script changed itself (for example, put a diagram in two tiers; no fix needed), `ERR` — error, fix it. Exit code 1 means the report has `ERR`. `ERR` and `WARN` carry a block address like `slides[2].rows[0][1]`: counting from zero, `slides[2]` is the third slide, `rows[0][1]` is the first row, second block. `ERR` with an address like `data.name` or `checks[0]` means a calculation failed or the sums do not match: fix the query or the data. `WARN` "number ... not found in sources and calculations" means the number is neither in the files from `sources` nor in `data`: calculate it in `data` or tell the user which numbers to check. `WARN` "draft title" means a slide title still starts with `DRAFT:`: rewrite it as the slide conclusion. `INFO` "numbers not checked" means the spec has no `sources` and no `data`. `deck.py trace spec.json` shows where each number comes from. After the word "Options" the ways to fix it are listed. An option that changes the content (remove rows, split a slide, fold systems) — ask the user. The others (font size, block width, the whole slide for a block) — fix yourself. More details, and about your own style (`theme`, `template`, `label`), are in `SKILL_DIR/references/spec.md`.
