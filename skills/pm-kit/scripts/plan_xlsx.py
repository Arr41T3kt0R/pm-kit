"""Project plan Excel: builds a workbook with the Plan and Gantt sheets and imports a plan from xlsx or csv.

- `build(m, out, plan_path)` writes the workbook from a `plan.Model`; formulas use English function names,
  dates are real dates, the workbook properties hold the marker `pm-kit:plan:<path to plan.json>`.
- `read_plan(path)` reads xlsx or csv (including third-party files) into a plan.json dict and a report.
- `marker_of(path)` returns the workbook marker (to decide between overwriting and writing _v2), `pristine(path)` says the
  workbook was not edited after the build: the hash of cell values sits in a workbook property next to the marker.
"""
from __future__ import annotations

import datetime
import hashlib
import os
import re

import plan as P

MARK = "pm-kit:plan:"
HEADERS = {
    "ru": ["ID", "Задача", "Ответственный", "Начало", "Конец", "Длительность", "Готово %", "Статус", "После",
           "Базовое начало", "Базовый конец", "Сдвиг", "Веха"],
    "en": ["ID", "Task", "Owner", "Start", "End", "Duration", "Done %", "Status", "After",
           "Baseline start", "Baseline end", "Shift", "Milestone"],
}
LABELS = {
    "ru": {"plan": "План", "gantt": "Гант", "today": "Сегодня", "holidays": "Праздники"},
    "en": {"plan": "Plan", "gantt": "Gantt", "today": "Today", "holidays": "Holidays"},
}
HEAD_ROW = 4  # header row; data starts at row 5; same on both sheets
FIRST = HEAD_ROW + 1
DATE_FMT = "DD.MM.YYYY"
BAR = {"done": "1F1F1F", "work": "2F6FEB", "plan": "C5C8D0", "late": "E5484D", "today": "FFF3C4"}
GANTT_FIXED = 6  # Gantt columns before the time scale: task, start, end, status, shift, milestone


def _openpyxl():
    deck, _ = P.pptx_deck()
    deck._ensure_pptx("openpyxl", "openpyxl>=3.1,<4")
    try:
        import openpyxl
    except ImportError:
        raise P.PmError("could not install openpyxl. Ask your IT support to run: "
                        "python3 -m pip install \"openpyxl>=3.1,<4\"")
    return openpyxl


def marker_of(path):
    """pm-kit marker from the workbook properties, or None."""
    wb = _openpyxl().load_workbook(path, read_only=True)
    try:
        return wb.properties.keywords
    finally:
        wb.close()


CELLS = "pm-kit:cells:"


def cells_sha(wb):
    """Hash of values and formulas of all cells (not of the file bytes: Excel saves a workbook differently)."""
    h = hashlib.sha1()
    for ws in wb.worksheets:
        h.update(("\x00%s\x00" % ws.title).encode("utf-8"))
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None:
                    continue
                if isinstance(v, datetime.datetime):
                    v = v.date()
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    v = repr(float(v))  # 7 and 7.0 are the same value
                h.update(("%s=%s;" % (c.coordinate, v)).encode("utf-8"))
    return h.hexdigest()[:12]


def stamp(wb):
    """Puts the cell hash into the workbook properties; call before save, when all cells are written."""
    wb.properties.description = CELLS + cells_sha(wb)


def pristine(path):
    """The workbook was built by pm-kit and its cell values have not changed since."""
    wb = _openpyxl().load_workbook(path)
    try:
        return (wb.properties.description or "") == CELLS + cells_sha(wb)
    finally:
        wb.close()


def literal(cell):
    """A string starting with "=" stays text instead of becoming a formula."""
    if isinstance(cell.value, str) and cell.value.startswith("="):
        cell.data_type = "s"
        cell.quotePrefix = True


# ---------------------------------------------------------------- build

def _month_add(d, n):
    y, mo = divmod(d.month - 1 + n, 12)
    return datetime.date(d.year + y, mo + 1, 1)


def _axis(m):
    """Gantt scale columns: (unit, list of period start dates)."""
    lo = min(t["start"] for t in m.tasks)
    hi = max(t["end"] for t in m.tasks)
    span = (hi - lo).days + 1
    if span < 42:
        return "day", [lo + datetime.timedelta(days=i) for i in range(span)]
    if span > 365:
        first, cols, k = lo.replace(day=1), [], 0
        while _month_add(first, k) <= hi:
            cols.append(_month_add(first, k))
            k += 1
        return "month", cols
    first = lo - datetime.timedelta(days=lo.weekday())
    return "week", [first + datetime.timedelta(days=7 * i) for i in range(((hi - first).days // 7) + 1)]


def build(m, out, plan_path):
    """Builds a workbook with the Plan and Gantt sheets from model m and saves it to out."""
    ox = _openpyxl()
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as col

    lg, L = m.lang, LABELS[m.lang]
    wb = ox.Workbook()
    ws = wb.active
    ws.title = L["plan"]
    q = "'%s'!" % L["plan"]
    cal = m.cal
    hol = sorted(cal.holidays)
    hol_rng = ",$O$%d:$O$%d" % (FIRST, FIRST + len(hol) - 1) if hol else ""
    if cal.workdays == set(P.DEFAULT_WORKDAYS):
        nwd = lambda a, b: "NETWORKDAYS(%s,%s%s)" % (a, b, hol_rng)
    else:
        mask = "".join("0" if d in cal.workdays else "1" for d in range(1, 8))
        nwd = lambda a, b: 'NETWORKDAYS.INTL(%s,%s,"%s"%s)' % (a, b, mask, hol_rng)

    ws["A1"] = m.project
    literal(ws["A1"])
    ws["A1"].font = Font(bold=True, size=14)
    ws["B2"] = L["today"]
    ws["B2"].alignment = Alignment(horizontal="right")
    ws["C2"] = m.today if m.today_given else "=TODAY()"
    ws["C2"].number_format = DATE_FMT
    ws["C2"].alignment = Alignment(horizontal="left")
    head_fill = PatternFill("solid", start_color="EEF0F4", end_color="EEF0F4")
    for j, h in enumerate(HEADERS[lg], 1):
        c = ws.cell(HEAD_ROW, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(vertical="center", wrap_text=True)
    if hol:
        ws.cell(HEAD_ROW, 15, L["holidays"]).font = Font(bold=True)
        for i, h in enumerate(hol):
            ws.cell(FIRST + i, 15, h).number_format = DATE_FMT

    row = {t["id"]: FIRST + i for i, t in enumerate(m.tasks)}
    last = FIRST + len(m.tasks) - 1
    for t in m.tasks:
        r = row[t["id"]]
        kids = [row[c] for c in t["children"]]
        cell = lambda c, v, fmt=None, text=False: _put(ws, r, c, v, fmt, text)
        cell(1, t["id"], "@", True)
        cell(2, t["name"], None, True)
        ws.cell(r, 2).alignment = Alignment(indent=t["level"])
        if t["summary"]:
            for c in range(1, 14):
                ws.cell(r, c).font = Font(bold=True)
        cell(3, t["owner"] or None, None, True)
        if t["summary"]:
            cell(4, "=MIN(%s)" % ",".join("D%d" % k for k in kids), DATE_FMT)
            cell(5, "=MAX(%s)" % ",".join("E%d" % k for k in kids), DATE_FMT)
            # weight is the duration of leaves, as in Model and done_pct; consecutive leaves are collected into ranges
            runs = []
            for i in sorted(row[x] for x in t["leaves"]):
                if runs and runs[-1][1] == i - 1:
                    runs[-1][1] = i
                else:
                    runs.append([i, i])
            fs = "+".join("SUM(F%d:F%d)" % tuple(x) for x in runs)
            num = "+".join("SUMPRODUCT(F%d:F%d,G%d:G%d)" % (x[0], x[1], x[0], x[1]) for x in runs)
            gs = ",".join("G%d" % k for k in kids)
            cell(7, "=IF((%s)=0,AVERAGE(%s),(%s)/(%s))" % (fs, gs, num, fs), '0"%"')
            js = ",".join("J%d" % k for k in kids)
            ks = ",".join("K%d" % k for k in kids)
            cell(10, '=IF(COUNT(%s)<%d,"",MIN(%s))' % (js, len(kids), js), DATE_FMT)
            cell(11, '=IF(COUNT(%s)<%d,"",MAX(%s))' % (ks, len(kids), ks), DATE_FMT)
        else:
            cell(4, t["start"], DATE_FMT)
            cell(5, t["end"], DATE_FMT)
            d = t["done"]
            cell(7, int(d) if float(d).is_integer() else d, '0"%"')
            if t["base_start"]:
                cell(10, t["base_start"], DATE_FMT)
                cell(11, t["base_end"], DATE_FMT)
        cell(6, '=IF(M%d="◆",0,%s)' % (r, nwd("D%d" % r, "E%d" % r)), "0")
        if t["status_set"]:
            cell(8, m.label(t["status_set"]))
        else:
            lab = lambda s: m.label(s)
            cell(8, '=IF(G{r}>=100,"{d}",IF(E{r}<$C$2,"{l}",IF(OR(G{r}>0,D{r}<=$C$2),"{w}","{p}")))'.format(
                r=r, d=lab("done"), l=lab("late"), w=lab("work"), p=lab("plan")))
        cell(9, ", ".join(a if not lag else "%s%+d" % (a, lag) for a, lag in t["after"]) or None, None, True)
        # working days after the baseline date, like Calendar.shift: a baseline date on a weekend does not give a shift of -1
        cell(12, '=IF(OR(J{r}="",K{r}=""),"",IF(E{r}=K{r},0,IF(E{r}>K{r},{a},-{b})))'.format(
            r=r, a=nwd("K%d+1" % r, "E%d" % r), b=nwd("E%d+1" % r, "K%d" % r)), "0")
        if t["milestone"]:
            cell(13, "◆")
            ws.cell(r, 13).alignment = Alignment(horizontal="center")
    for c, w in zip("ABCDEFGHIJKLMNO", (7, 40, 16, 12, 12, 13, 10, 13, 12, 15, 15, 8, 8, 2, 12)):
        ws.column_dimensions[c].width = w
    ws.row_dimensions[HEAD_ROW].height = 30
    ws.freeze_panes = "C%d" % FIRST
    ws.auto_filter.ref = "A%d:M%d" % (HEAD_ROW, last)
    red = Font(color=BAR["late"], bold=True)
    ws.conditional_formatting.add("L%d:L%d" % (FIRST, last), FormulaRule(
        formula=["AND(ISNUMBER(L%d),L%d>0)" % (FIRST, FIRST)], font=red))

    _gantt(wb, m, L, q, last, FormulaRule, Alignment, Font, PatternFill, col)
    wb.properties.keywords = MARK + os.path.abspath(plan_path)
    wb.properties.title = m.project
    wb.properties.creator = "pm-kit"
    stamp(wb)
    wb.calculation.fullCalcOnLoad = True  # Excel recalculates formulas on open
    wb.save(out)


def _put(ws, r, c, v, fmt=None, text=False):
    """Writes a cell; text=True is plan data (not a script formula): "=..." stays text."""
    if v is None:
        return
    cell = ws.cell(r, c, P.xml_clean(v) if isinstance(v, str) else v)
    if text:
        literal(cell)
    if fmt:
        cell.number_format = fmt


def _gantt(wb, m, L, q, last, FormulaRule, Alignment, Font, PatternFill, col):
    """Gantt sheet: rows refer to the Plan sheet, bars are conditional formatting by dates."""
    g = wb.create_sheet(L["gantt"])
    unit, cols = _axis(m)
    c0 = GANTT_FIXED + 1
    cl = col(c0 + len(cols) - 1)
    g["A1"] = m.project
    literal(g["A1"])
    g["A1"].font = Font(bold=True, size=14)
    g["B2"] = L["today"]
    g["B2"].alignment = Alignment(horizontal="right")
    g["C2"] = "=%s$C$2" % q
    g["C2"].number_format = DATE_FMT
    g["C2"].alignment = Alignment(horizontal="left")
    for j, h in enumerate(("", HEADERS[m.lang][3], HEADERS[m.lang][4], HEADERS[m.lang][7], HEADERS[m.lang][11],
                           HEADERS[m.lang][12]), 1):
        g.cell(HEAD_ROW, j, h or HEADERS[m.lang][1]).font = Font(bold=True)
    fmt = {"day": "DD.MM", "week": "DD.MM", "month": "MM.YY"}[unit]
    for i, d in enumerate(cols):
        c = g.cell(HEAD_ROW, c0 + i, d)
        c.number_format = fmt
        c.alignment = Alignment(text_rotation=90, horizontal="center")
        g.column_dimensions[col(c0 + i)].width = 3.2 if unit == "day" else 4.2
    g.row_dimensions[HEAD_ROW].height = 42
    # period end of a column: day is itself, week is +6, month is EOMONTH
    tail = {"day": "{h}", "week": "({h}+6)", "month": "EOMONTH({h},0)"}[unit]
    for k, t in enumerate(m.tasks):
        r = FIRST + k
        g.cell(r, 1, "=%sB%d" % (q, r)).alignment = Alignment(indent=t["level"])
        for j, src, fm in ((2, "D", DATE_FMT), (3, "E", DATE_FMT), (4, "H", None), (5, "L", "0")):
            c = g.cell(r, j, "=%s%s%d" % (q, src, r))
            if fm:
                c.number_format = fm
        g.cell(r, 6, '=IF(%sM%d="◆",1,0)' % (q, r))
        if t["summary"]:
            g.cell(r, 1).font = Font(bold=True)
        for i in range(len(cols)):
            h = "%s$%d" % (col(c0 + i), HEAD_ROW)
            g.cell(r, c0 + i, '=IF(AND($F%d=1,$B%d>=%s,$B%d<=%s),"◆","")' % (r, r, h, r, tail.format(h=h))).alignment = \
                Alignment(horizontal="center")
    g.column_dimensions["A"].width = 38
    g.column_dimensions["B"].width = g.column_dimensions["C"].width = 11
    for c in "DEF":
        g.column_dimensions[c].hidden = True
    g.freeze_panes = "%s%d" % (col(c0), FIRST)
    rng = "%s%d:%s%d" % (col(c0), FIRST, cl, last)
    h0 = "%s$%d" % (col(c0), HEAD_ROW)
    over = "AND($B%d<=%s,$C%d>=%s)" % (FIRST, tail.format(h=h0), FIRST, h0)
    lab = m.label
    fill = lambda c: PatternFill(start_color=c, end_color=c, fill_type="solid")
    rules = [
        ("AND(%s,$F%d=0,$D%d=\"%s\")" % (over, FIRST, FIRST, lab("done")), BAR["done"]),
        ("AND(%s,$F%d=0,OR($D%d=\"%s\",$D%d=\"%s\",AND(ISNUMBER($E%d),$E%d>0)))" % (
            over, FIRST, FIRST, lab("late"), FIRST, lab("risk"), FIRST, FIRST), BAR["late"]),
        ("AND(%s,$F%d=0,OR($D%d=\"%s\",$D%d=\"%s\"))" % (over, FIRST, FIRST, lab("work"), FIRST, lab("ok")), BAR["work"]),
        ("AND(%s,$F%d=0)" % (over, FIRST), BAR["plan"]),
    ]
    for f, color in rules:
        g.conditional_formatting.add(rng, FormulaRule(formula=[f], fill=fill(color), stopIfTrue=True))
    now = {"day": "$C$2=%s", "week": "AND($C$2>=%s,$C$2<=%s+6)", "month": "AND($C$2>=%s,$C$2<=EOMONTH(%s,0))"}[unit]
    g.conditional_formatting.add(rng, FormulaRule(
        formula=[now % ((h0,) if unit == "day" else (h0, h0))], fill=fill(BAR["today"])))
    g.page_setup.orientation = "landscape"
    from openpyxl.worksheet.properties import PageSetupProperties
    g.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    g.page_setup.fitToHeight = 0


# ---------------------------------------------------------------- import

_EXTRA = (
    ("bstart", ("базовое начало", "базовый старт", "baseline start", "base start")),
    ("bend", ("базовый конец", "базовое окончание", "baseline end", "base end", "baseline finish")),
    ("owner", ("ответственный", "исполнитель", "owner", "assignee", "responsible", "ресурс", "resource")),
    ("done", ("готово", "% выполн", "выполнено", "done", "complete", "% compl", "progress", "прогресс")),
    ("parent", ("родитель", "parent")),
)
_HOLIDAY = ("праздник", "holiday")


def _words():
    deck, _ = P.pptx_deck()
    return list(_EXTRA) + [(k, v) for k, v in deck.RoadmapBlock.COLUMN_WORDS.items()]


def _columns(head):
    """Columns by headers; None if there is no Task column and no dates."""
    head = [str(h).strip().lower() for h in head]
    col = {}
    for key, words in _words():
        for i, h in enumerate(head):
            if i not in col.values() and key not in col and h and any(h == w.strip() or h.startswith(w) for w in words):
                col[key] = i
    if "name" in col and ({"start", "end"} <= set(col) or "date" in col):
        return col
    return None


_DMY = re.compile(r"(\d{1,2})[./](\d{1,2})[./](\d{2}|\d{4})")


def _to_date(v, mdy=False):
    """Date from a cell; text "03/04/2027" is read as D.M.Y, or as M/D/Y when mdy=True."""
    if v is None or v == "":
        return None
    if isinstance(v, (datetime.datetime, datetime.date)):
        return P.parse_date(v)
    s = str(v).strip()
    m = _DMY.fullmatch(s)
    try:
        if m:
            y = int(m.group(3))
            a, b = (int(m.group(1)), int(m.group(2)))
            return datetime.date(y + 2000 if y < 100 else y, *((a, b) if mdy and "/" in s else (b, a)))
        return P.parse_date(s[:10])
    except ValueError:
        raise ValueError(s)


def _read_xlsx(path):
    """Plan sheet rows, indents and sheet name. Percent cells like 50 % arrive as the string "50%"."""
    wb = _openpyxl().load_workbook(path, data_only=True)
    names = [n for n in wb.sheetnames if n in (LABELS["ru"]["plan"], LABELS["en"]["plan"])] + wb.sheetnames
    for name in names:
        ws = wb[name]
        rows, ind = [], []
        for cells in ws.iter_rows():
            vals = []
            for c in cells:
                v = c.value
                if isinstance(v, (int, float)) and not isinstance(v, bool) and "%" in c.number_format.replace('"%"', ""):
                    v = "%g%%" % round(v * 100, 6)
                vals.append(v)
            rows.append(vals)
            ind.append([c.alignment.indent or 0 for c in cells])
        if any(_columns(r) for r in rows[:15]):
            return rows, ind, name
    raise P.PmError("no plan table found in %s: need columns Task and Start with End (or Milestone)"
                    % os.path.basename(path))


def read_plan(path):
    """Reads a plan from xlsx or csv. Returns (plan, Report); third-party tables are parsed by column headers."""
    rep = P.Report()
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        rows, indents, sheet = _read_xlsx(path)
    else:
        deck, _ = P.pptx_deck()
        try:
            rows, indents, sheet = deck.load_csv(path), None, os.path.basename(path)
        except UnicodeDecodeError:
            raise P.PmError("%s is not UTF-8; save the CSV as \"CSV UTF-8\"" % os.path.basename(path))
    hi = next((i for i, r in enumerate(rows[:15]) if _columns(r)), None)
    if hi is None:
        raise P.PmError("%s has no Task column with Start and End (or Milestone); first row: %s" % (
            os.path.basename(path), ", ".join(str(x) for x in rows[0] if x)))
    col = _columns(rows[hi])
    deck, _ = P.pptx_deck()
    cs = deck.cell_str
    get = lambda r, k: r[col[k]] if k in col and col[k] < len(r) else None
    mdy = {k: _month_first(rows[hi + 1:], col[k], rep, "%s!%s" % (sheet, cs(rows[hi][col[k]])))
           for k in ("start", "end", "bstart", "bend", "date") if k in col}

    recs = []
    for ri in range(hi + 1, len(rows)):
        r = rows[ri]
        name = cs(get(r, "name"))
        if not name:
            continue
        addr = "%s!row %d" % (sheet, ri + 1)
        ind = indents[ri][col["name"]] if indents and col["name"] < len(indents[ri]) else 0
        if not ind:
            ind = len(name) - len(name.lstrip(" "))
        rec = {"addr": addr, "indent": ind, "name": name.strip(), "id": cs(get(r, "id")), "owner": cs(get(r, "owner")),
               "after": cs(get(r, "after")), "parent": cs(get(r, "parent")), "lane": cs(get(r, "lane")),
               "milestone": False, "start": None, "end": None, "done": None, "baseline": None}

        def dt(k):
            try:
                return _to_date(get(r, k), mdy.get(k, False))
            except ValueError as e:
                rep.warn(addr, "\"%s\": date \"%s\" not parsed, use 31.03.2027 or 2027-03-31" % (rec["name"], e))
        rec["start"], rec["end"] = dt("start"), dt("end")
        mark = get(r, "date")
        if mark not in (None, ""):
            d = None
            try:
                d = _to_date(mark, mdy.get("date", False))
            except ValueError:
                pass
            if d:
                rec["start"], rec["end"], rec["milestone"] = d, d, True
            else:
                rec["milestone"] = True
        if rec["milestone"]:
            rec["end"] = rec["start"] = rec["start"] or rec["end"]
        raw = get(r, "done")
        if raw not in (None, ""):
            try:
                rec["done"] = float(str(raw).replace("%", "").replace(",", ".").strip())
                rec["done"] = int(rec["done"]) if rec["done"].is_integer() else rec["done"]
            except ValueError:
                rep.warn(addr, "\"%s\": done percent \"%s\" not parsed" % (rec["name"], raw))
        bs, be = dt("bstart"), dt("bend")
        if bs and be:
            rec["baseline"] = {"start": bs.isoformat(), "end": be.isoformat()}
        elif bs or be:
            rep.warn(addr, "\"%s\": the baseline needs both dates" % rec["name"])
        recs.append(rec)
    if not recs:
        raise P.PmError("the table has no tasks")

    _hierarchy(recs, rep)
    ids = {x["id"] for x in recs}
    parents = {x["parent"] for x in recs if x["parent"]}
    tasks = []
    for x in recs:
        t = {"id": x["id"], "name": x["name"]}
        if x["parent"]:
            t["parent"] = x["parent"]
        if x["owner"]:
            t["owner"] = x["owner"]
        if x["id"] not in parents:  # dates and percent of a summary task are calculated by the script
            if x["milestone"]:
                t["milestone"] = True
            if x["start"]:
                t["start"] = x["start"].isoformat()
            if x["end"] and not x["milestone"]:
                t["end"] = x["end"].isoformat()
            if x["done"] is not None:
                t["done"] = x["done"]
            if x["baseline"]:
                t["baseline"] = x["baseline"]
        after = _after(x["after"], ids)
        if after:
            t["after"] = after
        tasks.append(t)
    title = next((cs(v) for r in rows[:hi] for v in r[:1] if isinstance(v, str) and v.strip()), "")  # A1 above the header
    plan = {"project": title or os.path.splitext(os.path.basename(path))[0], "tasks": tasks, "source": os.path.abspath(path)}
    hol = _holidays(rows, hi)
    if hol:
        plan["calendar"] = {"workdays": list(P.DEFAULT_WORKDAYS), "holidays": hol}
    return plan, rep


def _month_first(rows, j, rep, where):
    """Order of day/month in dates of a column with a slash: True means M/D (somewhere the second number is above 12).
    Dates with a dot are always D.M.Y.

    If it cannot be told and there are dates with both numbers up to 12, a warning is added and D.M is taken.
    """
    pairs = []
    for r in rows:
        m = _DMY.fullmatch(r[j].strip()) if j < len(r) and isinstance(r[j], str) and "/" in r[j] else None
        if m:
            pairs.append((int(m.group(1)), int(m.group(2))))
    if any(a > 12 for a, _ in pairs):
        return False
    if any(b > 12 for _, b in pairs):
        return True
    if any(a != b for a, b in pairs):
        rep.warn(where, "date format is ambiguous (03/04/2027 is 3 April or 4 March), taken as D.M; "
                        "write dates as 2027-04-03 or 03.04.2027 if that is wrong")
    return False


def _holidays(rows, hi):
    for j, h in enumerate(rows[hi]):
        if h and str(h).strip().lower().startswith(_HOLIDAY):
            out = []
            for r in rows[hi + 1:]:
                try:
                    d = _to_date(r[j] if j < len(r) else None)
                except ValueError:
                    d = None
                if d:
                    out.append(d.isoformat())
            return out
    return []


def _hierarchy(recs, rep):
    """Sets parent and id: by the Parent column, indents, dotted ids ("1.2") or lanes; otherwise flat."""
    if any(x["parent"] for x in recs):
        pass
    elif any(x["indent"] for x in recs):
        levels = sorted({x["indent"] for x in recs})
        stack = []
        for x in recs:
            lv = levels.index(x["indent"])
            while stack and stack[-1][0] >= lv:
                stack.pop()
            x["_pos"] = (stack[-1][1] if stack else None)
            stack.append((lv, x))
        for x in recs:  # the parent id is known only after ids are assigned, so link by objects
            x["_par"] = x.pop("_pos")
    elif all(x["id"] for x in recs) and any("." in x["id"] for x in recs):
        have = {x["id"] for x in recs}
        for x in recs:
            p = x["id"].rsplit(".", 1)[0] if "." in x["id"] else ""
            x["parent"] = p if p in have else ""
    elif any(x["lane"] for x in recs):
        lanes = {}
        for x in recs:
            if x["lane"] and x["lane"] != x["name"]:
                lanes.setdefault(x["lane"], [])
        head = [{"addr": "", "indent": 0, "name": ln, "id": "", "owner": "", "after": "", "parent": "", "lane": "",
                 "milestone": False, "start": None, "end": None, "done": None, "baseline": None, "_lane": True}
                for ln in lanes]
        for h in head:
            lanes[h["name"]] = h
        for x in recs:
            x["_par"] = lanes.get(x["lane"]) if x["lane"] != x["name"] else None
        recs[:0] = head
        for x in recs:
            x.setdefault("_par", None)
    # id assignment: given ids stay, empty ones get a number inside the parent
    used = {x["id"] for x in recs if x["id"]}
    count = {}
    for x in recs:
        par = x.get("_par")
        if not x["id"]:
            x["id"] = _fresh(count, used, par["id"] if par else None)
        if par is not None:
            x["parent"] = par["id"]
        x.pop("_par", None)


def _fresh(count, used, parent):
    while True:
        count[parent] = count.get(parent, 0) + 1
        cand = "%s.%d" % (parent, count[parent]) if parent else str(count[parent])
        if cand not in used:
            used.add(cand)
            return cand


def _after(text, ids):
    """\"1.1, 1.2+2\" -> ["1.1", {"id": "1.2", "lag": 2}]; an id with a plus or minus inside stays whole."""
    out = []
    for tok in re.split(r"[;,\s]+", text or ""):
        if not tok:
            continue
        m = re.fullmatch(r"(.+?)([+-]\d+)[дd]?", tok)
        if tok not in ids and m and m.group(1) in ids:
            out.append({"id": m.group(1), "lag": int(m.group(2))})
        else:
            out.append(tok)
    return out
