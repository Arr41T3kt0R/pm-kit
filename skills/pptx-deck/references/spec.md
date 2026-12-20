# spec.json reference

The short version is in `SKILL.md`, a working example with every block is in `examples/example.json`. JSON examples per block are in the section "Block examples" below.

## Top level

| Field | Type | Description |
|---|---|---|
| `slides` | list | Slides in order. Required |
| `title` | string | Title in the file properties |
| `theme` | string | `default` or a path to a JSON theme relative to the spec |
| `template` | string | Path to a .pptx or .potx: slides are built on its emptiest layout, colors and font come from the template theme |
| `template_colors` | `false` | With a template, keeps the skill's colors and font |
| `footer` | string | Line at the bottom of every normal slide, for example "Project · 2027 plan" |
| `label` | `false` | Removes the label from the top right corner (the label exists only if the theme sets one, see "Theme") |
| `data` | object | Calculations from sources: a name and its query. Put into slides as `{name}` and `"=name"`. See "Numbers from sources" |
| `sources` | list of strings | Files and links the numbers come from: xlsx, csv, docx, pdf, md, a project plan. The numbers on slides are checked against them |
| `checks` | list | Sum checks: `{"sum": ["by_area"], "equals": "total"}` |
| `lang` | `en`, `ru` | Language of the words the script adds itself: months, quarters, status legend, milestone, decimal mark. Do not set it: the script takes it from the deck text, and if there is almost no text, from the system language |

## Slide

| Field | Type | Description |
|---|---|---|
| `type` | `content`, `cover`, `section` | `content` by default. Cover and divider are dark |
| `kicker` | string | Short uppercase label above the title: section or project |
| `title` | string | Title. On `content` it is the slide's conclusion, up to two lines |
| `subtitle` | string | Gray line under the title |
| `rows` | list of rows | A row is a list of blocks or `{"h": 2, "blocks": [...]}`, where `h` is the relative row height |
| `blocks` | list of blocks | Short form for a single row |
| `notes` | string | Speaker notes |
| `author`, `date` | string | `cover` only |
| `number` | string | `section` only, for example "02" |

The script picks row heights itself: text rows get as much space as they need, tables and charts take the rest. If every row has `h`, heights are split in that proportion: rows `{"h": 2, ...}` and `{"h": 1, ...}` take two thirds and one third of the height. If only some rows have `h`, it is ignored. Put up to three blocks in a row and up to six on a slide: with more, the script only warns.

## Common block fields

| Field | Description |
|---|---|
| `type` | `text`, `kpi`, `table`, `chart`, `gauge`, `bars`, `scheme`, `roadmap`, `gantt`, `timeline`, `image` |
| `w` | Relative width in the row, 1 by default: a block with `w` 2 is twice as wide as a neighbor with `w` 1 |
| `heading` | Card heading |
| `subtitle` | Gray caption under the heading |
| `badge` | Summary pill to the right of the heading: "Total 31%" |
| `tag` | Colored label above the heading: "Risk", "Action", "Effect" |
| `tone` | `blue`, `green`, `orange`, `red`, `gray`, `dark` or a `#RRGGBB` color. On `text` and `table` it sets the background, on `kpi` the color of the number. Text on `dark` is white |

## text

| Field | Description |
|---|---|
| `text` | A string (paragraphs separated by `\n`) or a list of strings (bulleted items). `**bold**` |
| `size` | `s`, `m`, `l` — smaller, normal, larger |
| `plain` | `true` — no card, text directly on the background. `text` only: other blocks get a `WARN` about an unknown field |

## kpi

| Field | Description |
|---|---|
| `value` | Big number or short phrase: "+1,200 bikes", "March 15". The font size shrinks until the value fits on one line |
| `label` | What the number means, in bold |
| `text` | Explanation in gray |

Three or four `kpi` in a row with a `text` block of `tone: green` under them make the typical "what was done and what is the effect" slide. `tone` sets the color of the number, green by default.

## table

| Field | Description |
|---|---|
| `columns` | Headers: a string or `{"text", "accent", "frame", "bold", "align", "w"}`. `accent` — blue header and column background, `frame` — blue frame around the column, `bold` — bold values. `align` — `left`, `right` or `center`; without it numbers are right-aligned. If every column has `w`, it sets the width proportions |
| `rows` | Rows: a list of cells or `{"divider": true, "cells": [...]}` — a row with a line above it. A cell is a string, a number, `null` or `{"text", "tone", "bold"}` |
| `dividers` | `true` — vertical lines between the `header_groups` groups over the full table height |
| `header_groups` | Top header row `{"text", "span"}`; the sum of `span` equals the number of columns |
| `total` | `true` — the last row is a total: bold, with a line above. The script checks it against the sum of the rows above and skips percentage columns |
| `bold_first_col` | `true` by default |
| `csv` | A CSV file with `,`, `;` or tab separator, Excel (.xlsx) or a link to one (see "Sources from links"). The first row becomes `columns`, the rest become `rows` |
| `sheet` | Excel sheet, the first by default |

The script fits column widths to the content and reduces the font size from 12 to 8 pt until the table fits. If it still does not fit, you get `ERR` with the number of rows to keep. Integers are printed with a non-breaking space between thousands (`12 500`); decimals use the separator of the deck language (a dot in English, a comma in Russian) unless the theme key `decimal` sets another.

## chart

| Field | Description |
|---|---|
| `kind` | `column`, `stacked_column`, `percent_column`, `bar`, `stacked_bar`, `percent_bar`, `line`, `area`, `pie`, `doughnut`, `combo` |
| `categories` | Axis labels or pie slices |
| `series` | `[{"name", "values", "tone"}]`; `values` has as many numbers as categories; a gap is `null`. In `combo`, the line series gets `"line": true`, its own scale on the right — `"right": true`, its own label format — `"format"` |
| `format` | Excel number format: `0`, `0.0`, `0%`, `#,##0` (PowerPoint shows thousands separators according to the system language) |
| `labels` | `true` by default: values are labeled and there is no axis. `false` shows the axis and grid |
| `legend` | By default there is a legend if there is more than one series or the chart is circular |
| `csv` | CSV or Excel. Categories come from the first column, series from the other columns, series names from the first row |
| `sheet` | Excel sheet, the first by default |

The chart is a PowerPoint object with an embedded Excel table: change the data in PowerPoint with "Edit Data". Zero segments in stacked charts get no label. In a `combo` with a right axis, columns take the lower half of the plot and the line takes the upper half, so labels do not overlap.

## gauge

A speedometer is a half ring made from a PowerPoint doughnut chart with a big number inside.

| Field | Description |
|---|---|
| `value` | A number from 0 to `max`. For a single gauge |
| `items` | Gauges of one card, more than six wrap into several rows: `{"value", "max", "unit", "label", "note", "tone"}` |
| `max` | 100 by default |
| `unit` | What to append to the number. "%" by default if `max` is 100 |
| `label` | Caption under the gauge, in bold |
| `note` | Gray line under the caption, for example the owner and the deadline |

## bars

Columns and bars drawn as shapes. Numbers are changed in the shape labels; "Edit Data" does not work for them. So `chart` is the default, and `bars` is for text labels, a target line or a different color for one column.

| Field | Description |
|---|---|
| `categories` | Labels of columns or bars |
| `series` | `[{"name", "values", "labels", "tone", "tones"}]`. `values` — non-negative numbers, one per category. `labels` — custom labels, `null` keeps the number. `tones` — the color of each column |
| `direction` | `vertical` (default) — columns, `horizontal` — bars, names on the left |
| `stacked` | `true` — series on top of each other, the sum on top (`"total": false` removes it) |
| `target` | `{"value", "label"}` — a red dashed target line |
| `unit` | What to append to the numbers, for example `" h"` or `"%"` |
| `legend` | There by default if there is more than one series |

Zero values get no label. More than 40 columns give a `WARN`: the labels cannot be read.

## scheme

Architecture diagram: columns from left to right, in a column groups of systems from top to bottom, links between groups are arrows.

| Field | Description |
|---|---|
| `columns` | Columns from left to right, no limit on the number. A column is a list of groups `{"id", "title", "items", "mark", "cols"}` |
| `items` | Systems of a group: a string or `{"text", "mark", "tone"}`. `mark: true` — a blue box with bold text |
| `mark` | On a group — a blue frame and background for the whole group |
| `cols` | How many columns of boxes inside the group, 1 by default |
| `id` | Group name for links. Defaults to `title` |
| `links` | `[{"from", "to", "text", "both"}]` — an arrow from group to group, a caption above the arrow, `both: true` — both directions |
| `legend` | `{"mark": "...", "plain": "..."}` — captions for blue and white boxes under the diagram |

The column width depends on the `cols` of its groups. A group that is alone in its column stretches to the height of the tallest column; a short diagram is centered in the card. The font size is chosen from 12 to 5 pt so that words do not break in the middle: names wrap at spaces, hyphens and slashes. The script tries from one to four tiers (columns are split evenly, at least two in a tier) and for each lays out the longest groups of the tall column in two or three columns while the font size grows. It takes the smallest number of tiers whose font size is no more than 1 pt below the best. What changed is reported in an `INFO` line.

Arrows:
- between neighboring columns — through the gap, straight or with a step;
- across one or more columns — from the group into the gap, down to its own lane under the tier, along it and up to the target. Arrows between neighboring tiers use the lanes between them, arrows across a tier use the corridor to the left of the diagram. Arrows that do not overlap horizontally share a lane. The caption sits on the lane on a white background, and if the lane is shorter than the caption, next to the vertical part at the target;
- inside a column — vertical.

Ends of several arrows on the same side of a group are spread over its height, verticals in one gap are spread over its width. Captions are drawn over the lines.

`WARN` with options: font size below 7 pt; words that do not fit in a box even at 5 pt (named in the message). `ERR` — the diagram does not fit even after the groups are laid out. A link with an unknown `id` is an error that lists the known ones.

## roadmap

The roadmap is built from PowerPoint shapes: bars, milestones and captions can be moved and edited by hand.

| Field | Description |
|---|---|
| `lanes` | Rows of the map `{"name", "note", "cells", "items"}` |
| `items` | A stage `{"start", "end", "text", "status", "tone", "id", "after", "key"}` or a milestone `{"date", "text", "after"}` |
| `start`, `end` | Scale limits. Without them, the earliest and the latest stage are used |
| `scale` | `month` or `quarter`. Months by default if the map is no longer than 13 months |
| `today` | Date of the red vertical line |
| `columns` | Column headers between the row name and the scale; the values are in the `cells` of each row |
| `legend` | `false` removes the legend; an object `{"done": "your caption"}` changes captions, including `milestone` and `key` |
| `csv`, `sheet` | Plan from CSV, an Excel sheet or a project plan instead of `lanes`, see below |
| `checks` | `false` turns off plan warnings |

Stage fields: `id` is a label for references, `after` is the `id` of the stage that this stage or milestone follows (an arrow is drawn), `key: true` is a key task with a ★ mark and a legend line.

Dates: `2027-07-29`, `2027-07`, `2027-Q3`, `Q3 2027` or `2027`. For a stage, `start` takes the beginning of the period and `end` takes its end: a stage with `start` and `end` both `2027-Q1` fills the whole quarter.

Default statuses and colors:

| status | Legend label | Look |
|---|---|---|
| `done` | Done | dark bar |
| `work` | In progress | blue bar |
| `plan` | Planned | gray bar |
| `late` | Delayed | white bar with a red frame |
| `risk` | At risk | red bar |
| `ok` | Ready to launch | green bar |

The stage caption is written inside the bar. If it does not fit, the bar gets a number and the caption moves to a footnote under the legend; do not shorten captions. Stages of one row that overlap in time are laid out on neighboring bars. A stage outside `start` and `end` is cut at the grid edge, and the caption gets "→ 2028" or "from 2026 →"; a stage fully outside the grid is not drawn and gives a `WARN`. If there are more rows than fit at font size 7 pt, the build gives `ERR`.

Plan from a table. Columns are recognized by header, case does not matter:

| What | Headers |
|---|---|
| Stage name | Task, Work, Stage, Name |
| Start and end | Start; End, Due |
| Milestone | Milestone, Date; or a row without a start |
| Status | Status: "Done", "In progress", "Planned", "Delayed", "At risk", "Ready to launch" |
| Map row | Lane, Row, Area, Domain, Team, Stream. Without it, each task is its own row |
| Key | Key, WoW: "yes", "+", "1" |
| Links | No., ID and After, Depends |

Plan from a project file. `"csv"` also takes a plan from MS Project saved as XML (File → Save As → XML Format) and the same XML from ProjectLibre, OpenProj and other tools, and a GanttProject `.gan` file. A summary task becomes a map row, its subtasks become stages, a milestone stays a milestone, and the first predecessor becomes `after`. Status comes from the percent complete: 100 is `done`, more than 0 is `work`, an unfinished task that ended before today is `late`, the rest is `plan`. In `gantt` every task is a row, and its summary task is the gray note under the name. A binary `.mpp` cannot be read: the build says to save it as XML or Excel. Run `extract` on the plan file to see the tasks as a table.

## gantt

The same as `roadmap`, but one task per row: `tasks` instead of `lanes`. A task is `{"name", "note", "cells", "start", "end", "status", "text", "id", "after", "key"}` or a milestone `{"name", "note", "date", "text", "after"}`. `note` is a gray caption under the task name, as in a roadmap row; `cells` are the values of the `columns` columns.

## timeline

`items`: up to six elements `{"date", "title", "text", "status"}`. Stages are drawn from left to right on a common line. `status` colors the dot (`done`, `work`, `plan`), and the line after a finished stage is filled.

## image

`path` is a PNG or JPG file relative to the spec; `caption` is the caption. The picture is fitted into the card with its proportions kept. `alt` is the alt text for screen readers: what the picture shows (without it, `caption` or `heading` is used). Tables and charts get their alt text from `heading` and `subtitle`. The build warns when two slides have the same title.

## Sources from links

Any `csv` field and the `path` of an `image` take a link (`http`, `https`) as well as a file. `extract` takes a link too. The script downloads the file once per run. Share links of Google Sheets, Docs, Slides and Drive are turned into download links: a sheet comes as .xlsx, so `sheet` picks it by name. If the link opens a sign-in page or any other web page instead of a file, the report says so: then use a Google Drive tool, or ask the user for the file.

Plan warnings (`WARN`, the build goes on):
- a stage longer than six months;
- a month inside the plan with no work at all;
- a month with twice the average amount of work and at least three more;
- a stage with `after` starts before the previous one ends;
- no work ends in the row before a milestone without `after`.

## Numbers from sources

Do not calculate totals, shares, slices or differences in your head: describe them in `data` and the script calculates them.

```json
{"data": {
   "q1": {"csv": "budget.xlsx", "sheet": "Actual", "op": "sum", "col": "Amount", "where": {"Quarter": "Q1"}},
   "q0": {"csv": "budget.xlsx", "sheet": "Actual", "op": "sum", "col": "Amount", "where": {"Quarter": "Q4"}},
   "by_area": {"csv": "budget.xlsx", "sheet": "Actual", "op": "sum", "col": "Amount", "by": "Area"},
   "growth": {"expr": "round((q1 - q0) / q0 * 100, 1)"},
   "done": {"number": 62.5, "from": "status.json: facts.done_pct"}},
 "sources": ["report.docx"],
 "checks": [{"sum": ["by_area"], "equals": "q1"}],
 "slides": [{"title": "Quarter: {q1} EUR, growth {growth:%}", "blocks": [
   {"type": "kpi", "value": "{done:1%}", "label": "Done"},
   {"type": "chart", "categories": "=by_area.keys", "series": [{"name": "Amount", "values": "=by_area"}]}]}]}
```

- `op`: `sum`, `count`, `avg`, `min`, `max`, `value` (one cell: `row` by the value of the first column, or `where`). `where` is `{"column": value or list of values}`. `by` gives a slice: one number per group, in order of appearance. `csv` is a file or a link, `sheet` is the sheet.
- `expr` is arithmetic over other names: `+ - * /`, brackets, `round(x, n)`, `abs(x)`. The script rejects anything else.
- A ready number: `{"number": 62.5, "from": "where it comes from"}`, a ready slice: `{"numbers": {"North": 60}, "from": "..."}`. Without `from` you get `ERR`. Such numbers count as known and are shown in `trace` with their `from`.
- In text: `{q1}` (sensible precision, separators by language), `{q1:1}` (one decimal place), `{q1:%}` and `{q1:1%}` (with a percent sign; the value is already in percent). In numeric fields: `"=q1"`; for a slice `"=by_area"` in `values` and `"=by_area.keys"` in `categories`.
- `checks`: the sum of the names (a slice is expanded) must equal the name or number in `equals`. The tolerance `tol` is 0.5% by default and at least 0.5. A mismatch is `ERR`. The shares of `pie` and `doughnut` the script checks itself: they must sum to 100% with a tolerance of 1.
- Numbers typed into slides by hand are looked up among the cells of the files in `sources`, the files in `data` and the `csv` of the blocks, the numbers in the text of docx, pdf and md, and the calculated values. Units (k, M, B, %) and rounding to the shown digits are taken into account: "1.2M" finds the cell 1,200,000, "45%" finds the share 45.3. Not found gives `WARN`. Years, dates, ids and numbers below 10 without units are not checked. If there is neither `sources` nor `data`, you get one `INFO` line: numbers not checked.
- `trace spec.json` prints every `data` name with its value and query, and every number on the slides with its origin (`budget.xlsx!Actual!C7`, `calculation q1`, a text file) or "not found".

## Block examples

A block goes into the slide's `rows`: `{"rows": [[BLOCK]]}`. The fields `heading`, `subtitle`, `badge`, `tag`, `tone` are described above.

Rules per block:
- `text` with `tone` gets a colored background: risk is `orange`, action is `blue`, effect is `green`, main conclusion is `dark`.
- `table`: the number of cells in each row equals the number of columns. `frame: true` on a column in `columns` outlines it and makes the numbers bold: use it to highlight the main month or metric.
- `chart`: write percentages as fractions (`0.82`) together with `"format": "0%"`; `pie` and `doughnut` have one series and at most six shares; `combo` is columns and a line when two values are related, for example tokens and DAU.
- `scheme`: a diagram needs space. Put at most one narrow block next to it: `"w": 3` for the diagram and `"w": 1` for the neighbor make the diagram three times wider. Better put a table or text for a big diagram in the row below. If the diagram came out small or did not fit, the report lists options: the whole slide for the diagram, two slides with parts of the circuit, minor systems in one box "... and 5 more". Offer them to the user.
- `roadmap`: if the plan gives warnings, split long bars into stages of 1–3 months and spread the work more evenly.

**text**
```json
{"type": "text", "tone": "orange", "tag": "Risk", "heading": "Supplier delay",
 "text": ["E-bike delivery **slipped** to March", "Need an answer by January 15"]}
```

**kpi**
```json
{"type": "kpi", "value": "+1,200 bikes", "label": "Fleet ordered", "text": "Explanation"}
```

**table**
```json
{"type": "table", "heading": "Stations by quarter", "badge": "Permitted 25%",
 "header_groups": [{"text": "", "span": 1}, {"text": "Q1", "span": 2}],
 "columns": ["District", "Stations", {"text": "%", "accent": true}],
 "rows": [["North", 60, "90%"], ["South", 25, {"text": "0%", "tone": "red"}], ["Total", 85, "71%"]],
 "total": true}
```

**chart**
```json
{"type": "chart", "kind": "column", "heading": "Permitted stations", "format": "0%",
 "categories": ["Q1", "Q2"],
 "series": [{"name": "permitted", "values": [0.71, 0], "tone": "green"}]}
```

**gauge**
```json
{"type": "gauge", "heading": "Test coverage",
 "items": [{"value": 82, "label": "Backend", "note": "J. Smith — 12/30/2026"},
           {"value": 7, "max": 10, "unit": " of 10", "label": "Services"}]}
```

**bars**
```json
{"type": "bars", "heading": "Defects per team", "direction": "vertical",
 "categories": ["Oct", "Nov", "Dec"],
 "series": [{"name": "Defects", "values": [1.16, 1.42, 0.9], "tones": ["red", "red", "gray"]}],
 "target": {"value": 1, "label": "target 1"}}
```

**scheme**
```json
{"type": "scheme",
 "columns": [
   [{"id": "channels", "title": "Channels", "items": [{"text": "Mobile app", "mark": true}, "Website"]}],
   [{"id": "gateway", "title": "Gateway", "mark": true, "items": ["API Gateway", "Auth"]}],
   [{"id": "orders", "title": "Orders", "mark": true, "items": ["Cart", "Checkout"]},
    {"id": "shared", "title": "Shared services", "cols": 2, "items": ["Customers", "Payments", "Search", "Notifications"]}]],
 "links": [{"from": "channels", "to": "gateway", "text": "REST"},
           {"from": "gateway", "to": "orders"},
           {"from": "orders", "to": "shared", "text": "events", "both": true}],
 "legend": {"mark": "Critical path", "plain": "Supporting"}}
```

**roadmap**
```json
{"type": "roadmap", "start": "2027-Q1", "end": "2027-Q4", "today": "2027-03-15",
 "columns": ["Crew"],
 "lanes": [
   {"name": "Stations", "note": "4 crews", "cells": ["4"], "items": [
     {"start": "2027-Q1", "end": "2027-Q2", "text": "North district", "status": "done"},
     {"start": "2027-Q3", "end": "2027-Q4", "text": "South district", "status": "work"},
     {"date": "2027-12-20", "text": "Full coverage"}]}
 ]}
```

**gantt**
```json
{"type": "gantt", "columns": ["Who"], "today": "2026-09-01",
 "tasks": [
   {"name": "Site survey", "note": "routes and parking", "cells": ["Planning"], "start": "2026-06", "end": "2026-07", "status": "done"},
   {"name": "Test ride", "date": "2026-07-29", "text": "07/29"}]}
```

## Theme

A JSON file with the same keys as `themes/default.json`. Give only the differences: the rest is inherited. Status labels (`"status": {"done": {"label": "..."}}`) and `decimal` come from the deck language; set them in a theme only to override.

```json
{"font": "Roboto", "colors": {"accent": "EF3124", "accent_text": "C91F14", "accent_tint": "FDECEA"}}
```

| Key | Description |
|---|---|
| `font` | Font. For exact line wrapping the font file must be installed in the system |
| `decimal` | Decimal separator in table and chart numbers, `"."` by default |
| `colors` | `bg` — slide background, `card` — card, `text`, `muted`, `line` — thin lines, `rule` — header and total lines, `accent`, `accent_text`, `accent_tint` |
| `tones` | For each tone: `strong` — label, `text` — numbers, `tint` — background, `border` — frame, `series` — color in a chart |
| `series` | Chart series colors in order |
| `sizes` | Font sizes in points |
| `margin`, `gap`, `pad`, `radius` | Slide margin, gap between cards, padding inside a card, corner radius; all in inches |
| `paint_bg_on_template` | `true` — paint the background on top of a template too |
| `dark` | Colors of dark slides: `bg`, `text`, `muted`, `accent` |
| `cover_dark`, `section_dark` | `false` makes the cover or the divider light |
| `label` | `{"path": "assets/logo.png", "height": 0.32}` — a picture in the top right corner of every slide, path relative to the skill folder. Off by default: the label appears only when the theme sets it |
| `page_numbers` | `false` removes slide numbers |
| `status` | Colors and captions of roadmap statuses: `fill`, `text`, `border`, `label` |

## Commands

| Command | What it does |
|---|---|
| `build spec.json [-o out.pptx]` | Builds the presentation and prints the report |
| `extract FILE` | Prints the text of a pptx, docx, xlsx, pdf, md, txt or csv |
| `extract FILE --spec [--assets DIR] [-o FILE]` | Spec draft from a .pptx. `--assets DIR` is the folder for pictures. `-o FILE` writes the result to a file in UTF-8: `extract old.pptx --spec --assets images -o spec.json`. Redirecting with `>` breaks the encoding on Windows |
| `show FILE.pptx` | Slides of a finished presentation with shape numbers, table rows and chart data |
| `edit FILE.pptx edits.json` | Edits a finished presentation, the result is `FILE_v2.pptx` next to it |
| `pick FILE.pptx 3,5,8` | Saves the chosen slides as a separate file |
| `preview FILE.pptx` | Slide images in the folder "FILE (preview)" |
| `trace spec.json` | Shows the value and query of every name in `data` and the origin of every number on the slides |

Commands are run as `python3 scripts/deck.py COMMAND ...`.

`build` prints a report. Exit code 1 means the report has `ERR`.

If a file with that name already exists and was not built from this spec, `build` does not overwrite it: the new version is saved next to it as `_v2`, `_v3`, and the report gets an `INFO` line with the new name. Rebuilding the same spec overwrites its own file. Writing the result over a template (`template`) is not allowed — that is `ERR`. A template can be a .pptx or a .potx.

## Build report

```
OK   slide 1 "..."
ERR  slide 3 "..."
     ERR  slides[2].rows[0][1] (table): table does not fit the height even at 8 pt. Options: keep up to 12 rows and merge the rest into an "Other" row, split into two slides, give the table the whole slide
Result: errors 1, warnings 0. File: out.pptx
```

- `ERR` — the block was not built or the file was not saved, fix the spec. `WARN` — warning, the build goes on. `INFO` — what the script changed itself, for example put a diagram in two tiers or saved the file as `_v2`. `OK` — the slide was built.
- `slides[2].rows[0][1]` — the block address in the spec. Counting from zero: `slides[2]` is the third slide, `rows[0]` is the first row, `[1]` is the second block in it.
- About numbers: `ERR` with an address like `data.q1` means the query failed (no file, sheet or column, division by zero, unknown name); `ERR` with an address like `checks[0]` means the sums do not match. `WARN` "number "45M" on slide 3 not found in sources and calculations" means the number is in no source: calculate it in `data` or check it with the user. `WARN` "draft title" means a title still starts with `DRAFT:`.
- After the word "Options" the ways to fix it are listed. If a way changes the content (remove rows, split a slide, fold systems), ask the user. If it does not (font size, block width, the whole slide for a block), fix it yourself.

## Own style

- `"theme": "my.json"` in the spec — your own theme. Give only the differences from `themes/default.json`: colors, font, font sizes, the corner label. Theme keys are in the section "Theme".
- `"template": "corp.pptx"` — your own template (.pptx or .potx). Slides are built on its emptiest layout, the master with logos is kept. The script takes colors and font from the template theme itself. If you need the skill's colors, add `"template_colors": false`.
- Your own logo in the top right corner: put a PNG next to the theme and set `"label": {"path": "my-logo.png", "height": 0.32}` in the theme. `"label": false` in the spec removes it.

## Colors from a template

With the `template` field the script reads the theme of the master slide and substitutes:

| From the template theme | Into the skill theme |
|---|---|
| body font (minor) | `font` |
| `dk1` | color of text, lines and gray text |
| `accent1` | accent, tone `blue`, status `work`, first chart series |
| `accent1`…`accent6` | chart series colors |
| `dk2`, or `dk1` if it is dark | background of cover and dividers |

Red, orange and green tones stay: they mean risk and success. An explicit theme (`"theme"`) is applied on top of the template colors. A file built without a template gets the skill's colors and font in its theme, so it behaves the same way when edited.

## Editing: edits.json

`deck.py show FILE.pptx` prints the slides with shape numbers. `deck.py edit FILE.pptx edits.json` applies the edits and saves `FILE_vN.pptx` next to it: the number is one more than the largest found. The source file does not change. On any error the file is not saved.

| op | Fields | What it does |
|---|---|---|
| `replace` | `find`, `to`, optional `slide` | Replaces text in shapes and tables and keeps the formatting |
| `text` | `slide`, `shape`, `text` (a string or a list of paragraphs) | Replaces the text of a shape. Paragraphs take the formatting of the previous paragraphs, extra ones are removed |
| `cell` | `slide`, `shape`, `row`, `col`, `text` | A table cell, counting from 1, row 1 is the header |
| `chart` | `slide`, `shape`, `categories`, `series` | New chart data, look and colors stay |
| `notes` | `slide` (a number or `"all"`), `text` | Speaker notes; an empty `text` removes them |
| `block` | `slide`, `below` or `instead_of`, `block` | A block as in the spec under a shape (in the free space up to the next shape) or in place of a shape. If it does not fit, `ERR` with sizes |
| `add` | `after`, `slide` (described as in the spec) | A new slide after `after`, 0 — at the start |
| `copy` | `slide`, `after`, optional `from` | A copy of a slide of this presentation or, with `from`, of another one. Pictures, charts with data, links and notes are carried over. A slide from another presentation gets its layout of the same name in this one, or the emptiest |
| `move` | `slide`, `after` | Moves a slide |
| `hide` | `slide`, optional `show: true` | Hides a slide in the show or brings it back |
| `delete` | `slide` | Deletes a slide |
| `remove` | `slide`, `shape` (a number or a list) | Removes a block from the slide: the card that holds the shape and everything in it. A shape without a card is removed alone. The place stays empty; if you need another block there, use `block` with `instead_of`. The slide number cannot be removed |
| `font` | `name` | One font in the whole presentation: theme, master, layouts and slides |

Slide and shape numbers come from `show` before the edits; in `copy` with `from`, the `slide` field is the number in the other presentation. To move a slide and redo it in the style of this presentation, read it with `extract` and build it again with `add`. New blocks and slides get colors and font from the presentation theme. The label and the page number are added only if the skill built the presentation. `show` prints empty template placeholders as `empty placeholder "<name>"`; `text` fills them. `show` marks slide numbers as "slide number — updates itself, do not edit": they are recalculated after moves and deletions.

`deck.py pick FILE.pptx 3,5` saves the chosen slides to "FILE (slides 3, 5).pptx".

## Preview

`deck.py preview FILE.pptx` makes the folder "FILE (preview)": `slide-01.png` and on, the overview sheet `all.png` and `presentation.pdf`. PowerPoint draws it on Mac or Windows, otherwise LibreOffice; `pdftoppm` turns the PDF into images, and without it the PyMuPDF library, which installs itself on first run. Hidden PowerPoint slides are not in the preview. If there is neither PowerPoint nor LibreOffice, the command gives `ERR`.
