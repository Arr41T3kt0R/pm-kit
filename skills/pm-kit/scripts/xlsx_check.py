"""Checks any .xlsx and compares its values with another file.

- `check(path, plan_path=None)` returns a Report: the file opens, no errors in values and formulas, sheet references
  are alive, dates and numbers are real, no empty rows inside the table, formatting stays within the table.
  For workbooks with the pm-kit marker it also compares structure and dates with plan.json.
- `compare(path, other, sheet=None)` returns a Report: cells of the Excel file and of another source (xlsx, csv, link,
  JSON `{"Sheet": [[...]]}`) match.
- `recalc(path)` is a context manager: a copy of the workbook recalculated by LibreOffice or Excel (macOS), or None.
"""
from __future__ import annotations

import contextlib
import datetime
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile
import uuid

import plan as P
import plan_xlsx as X

ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NULL!", "#NUM!"}
DATE_RE = re.compile(r"\s*(\d{1,2}[./-]\d{1,2}[./-]\d{2,4}|\d{4}-\d{1,2}-\d{1,2}([ T]\d{1,2}:\d{2}(:\d{2})?)?)\s*")
NUM_RE = re.compile(r"\s*[-+]?\d+([\s\u00a0]\d{3})*([.,]\d+)?\s*%?\s*")
SHEET_REF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_\u0400-\u04FF][\w.\u0400-\u04FF]*))!")
TIMEOUT = 60
LIMIT = 30  # lines of one kind in the report


def _ox():
    return X._openpyxl()


def _cap(rep, items, level, fmt):
    """At most LIMIT lines of one kind; the rest in one line."""
    for it in items[:LIMIT]:
        rep.add(level, *fmt(it))
    if len(items) > LIMIT:
        rep.add(level, "", "...and %d more of the same kind" % (len(items) - LIMIT))


# ---------------------------------------------------------------- formula recalculation

def _office():
    return shutil.which("soffice") or shutil.which("libreoffice") or \
        next(iter(glob.glob("/Applications/LibreOffice.app/Contents/MacOS/soffice")), None)


def _excel_recalc(src, tmp):
    """Opens a copy in Microsoft Excel (macOS), recalculates and saves it; returns the path or the failure reason."""
    work = os.path.expanduser("~/Documents/pm-kit-xlsx-check")  # sandboxed Excel writes only to its own folders
    os.makedirs(work, exist_ok=True)
    name = "check-%s.xlsx" % uuid.uuid4().hex[:8]
    dst = os.path.join(work, name)
    shutil.copy(src, dst)
    was = subprocess.run(["pgrep", "-x", "Microsoft Excel"], capture_output=True).returncode == 0
    # on failure close our copy so Excel is not left with a dangling workbook
    script = ('tell application "Microsoft Excel"\n set display alerts to false\n open POSIX file "%s"\n try\n'
              '  set wb to workbook "%s"\n  calculate full\n  save wb\n  close wb saving no\n on error m number n\n'
              '  try\n   close workbook "%s" saving no\n  end try\n  error m number n\n end try\nend tell' % (dst, name, name))
    try:
        r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=TIMEOUT)
        err = r.stderr.strip().splitlines()[-1][:120] if r.returncode and r.stderr.strip() else ""
    except subprocess.TimeoutExpired:
        err = "Excel did not respond within %d s" % TIMEOUT
    except OSError as e:
        err = str(e)
    if not was:
        try:
            subprocess.run(["osascript", "-e", 'tell application "Microsoft Excel" to quit saving no'],
                           capture_output=True, timeout=15)
        except (subprocess.TimeoutExpired, OSError):
            pass
    if err:
        if os.path.exists(dst):
            os.remove(dst)
        return None, err
    out = os.path.join(tmp, "excel.xlsx")
    shutil.move(dst, out)
    return out, None


@contextlib.contextmanager
def recalc(path):
    """Yields (path to the recalculated copy or None, note). The copy is deleted on leaving the block."""
    if os.environ.get("PM_KIT_NO_RECALC"):  # tests and quick runs: do not start Excel or LibreOffice
        yield None, "recalculation disabled by PM_KIT_NO_RECALC"
        return
    tmp = tempfile.mkdtemp(prefix="pm-kit-")
    try:
        office = _office()
        if office:
            src = os.path.join(tmp, "in.xlsx")
            shutil.copy(path, src)
            os.makedirs(os.path.join(tmp, "out"))
            try:
                subprocess.run([office, "--headless", "--convert-to", "xlsx", "--outdir", os.path.join(tmp, "out"), src],
                               capture_output=True, timeout=TIMEOUT)
            except (subprocess.TimeoutExpired, OSError):
                pass
            got = os.path.join(tmp, "out", "in.xlsx")
            yield (got, "LibreOffice") if os.path.isfile(got) else (None, "LibreOffice did not recalculate the file")
        elif sys.platform == "darwin" and os.path.isdir("/Applications/Microsoft Excel.app"):
            got, why = _excel_recalc(path, tmp)
            yield (got, "Excel") if got else (None, "Excel did not recalculate the file (%s)" % why)
        else:
            yield None, "no LibreOffice, and no Excel on Mac"
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------------------------------------------------------- check

def _formula(v):
    return v.text if hasattr(v, "text") else v


def _formulas(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.data_type == "f" and c.value is not None:
                yield c, _formula(c.value)


def _header_row(ws):
    """Header row: the first of the first 30 rows with at least 60% of the sheet maximum filled."""
    counts = [(r[0].row, sum(c.value is not None for c in r)) for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30))]
    top = max((n for _, n in counts), default=0)
    return next((row for row, n in counts if n and n >= 0.6 * top), 1)


def _kind(v):
    if isinstance(v, (datetime.date, datetime.datetime)):
        return "date"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return "num"
    return "str" if isinstance(v, str) else "other"


def check(path, plan_path=None):
    """Checks a workbook; plan_path (if known) replaces the path from the pm-kit marker."""
    rep = P.Report()
    ox = _ox()
    if not os.path.isfile(path):
        rep.err("", "file %s not found" % path)
        return rep
    try:
        wb = ox.load_workbook(path)
        wv = ox.load_workbook(path, data_only=True)
    except Exception as e:
        rep.err("", "the file does not open as Excel (%s: %s)" % (type(e).__name__, " ".join(str(e).split())[:120]))
        return rep
    rep.add("OK", "", "file opens, sheets: %d (%s)" % (len(wb.sheetnames), ", ".join("\"%s\"" % n for n in wb.sheetnames)))
    names = set(wb.sheetnames)

    nocache = 0
    for ws in wb.worksheets:
        for c, f in _formulas(ws):
            if not isinstance(f, str):
                continue
            if "#REF!" in f:
                rep.err("%s!%s" % (ws.title, c.coordinate), "the formula has a lost reference #REF!: %s" % f[:80])
            for m in SHEET_REF.finditer(f):
                n = (m.group(1) or m.group(2)).replace("''", "'")
                if n not in names and not n.startswith("["):
                    rep.err("%s!%s" % (ws.title, c.coordinate), "reference to sheet \"%s\" that is not in the workbook" % n)
            if wv[ws.title][c.coordinate].value is None:
                nocache += 1

    wbest = wv
    if nocache:
        with recalc(path) as (rc, how):
            if rc:
                wbest = ox.load_workbook(rc, data_only=True)
                rep.info("", "formulas without saved values: %d; workbook recalculated via %s, recalculated values checked" % (nocache, how))
            else:
                rep.info("", "no recalculation (%s): for formulas without saved values (%d) errors are visible only in the formula text; "
                             "open the file in Excel to check the values" % (how, nocache))
    errs = []
    for ws in wbest.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "e" or (isinstance(c.value, str) and c.value in ERRORS):
                    errs.append("%s!%s" % (ws.title, c.coordinate) + "\t" + str(c.value))
    _cap(rep, errs, "ERR", lambda s: (s.split("\t")[0], "cell error %s" % s.split("\t")[1]))
    _layout(wb, wv, rep)
    _plan_marker(wb, wbest, plan_path, rep)
    return rep


def _layout(wb, wv, rep):
    for ws in wb.worksheets:
        if ws.max_row <= 1 and ws.max_column <= 1 and ws["A1"].value is None:
            rep.info(ws.title, "sheet is empty")
            continue
        hdr = _header_row(ws)
        # value types in columns under the header
        cols = {}
        for row in wv[ws.title].iter_rows(min_row=hdr + 1):
            for c in row:
                if c.value is not None and c.data_type != "e":
                    cols.setdefault(c.column_letter, []).append((c, _kind(c.value)))
        for letter, items in cols.items():
            has_num = any(k == "num" for _, k in items)
            dates = [c for c, k in items if k == "str" and DATE_RE.fullmatch(c.value)]
            nums = [c for c, k in items if has_num and k == "str" and NUM_RE.fullmatch(c.value)]
            for lst, what, fix in ((dates, "date stored as text", "enter a real date"),
                                   (nums, "number stored as text", "enter a real number")):
                if lst:
                    rep.warn("%s!%s" % (ws.title, lst[0].coordinate), "%s \"%s\" (column %s has %d such cells, first: %s) - %s" % (
                        what, lst[0].value, letter, len(lst), ", ".join(c.coordinate for c in lst[:3]), fix))
        # empty rows inside the table
        filled = [r for r in range(hdr + 1, ws.max_row + 1) if any(c.value is not None for c in ws[r])]
        if filled:
            gaps = [r for r in range(hdr + 1, filled[-1] + 1) if r not in set(filled)]
            if gaps:
                rep.warn("%s!%d" % (ws.title, gaps[0]), "empty rows inside the table: %s - filters and pivots stop at an empty row" % (
                    ", ".join(str(g) for g in gaps[:5]) + ("…" if len(gaps) > 5 else "")))
        for mr in ws.merged_cells.ranges:
            if mr.max_row >= hdr:
                rep.warn("%s!%s" % (ws.title, mr.coord), "merged cells inside the table: filter and sort work poorly with them")
        end = "%s%d" % (ws.cell(1, ws.max_column).column_letter, ws.max_row)
        ranges = [("conditional formatting", r) for cf in ws.conditional_formatting for r in cf.sqref.ranges]
        ranges += [("data validation", r) for dv in ws.data_validations.dataValidation for r in dv.sqref.ranges]
        for what, r in ranges:
            if r.max_row > ws.max_row or r.max_col > ws.max_column:
                rep.warn("%s!%s" % (ws.title, r.coord), "%s goes beyond the table (data ends at %s)" % (what, end))


def _plan_marker(wb, wbest, plan_path, rep):
    """For pm-kit workbooks: sheet structure, task count and dates are compared with plan.json."""
    mark = wb.properties.keywords or ""
    if not mark.startswith(X.MARK):
        return
    path = plan_path or mark[len(X.MARK):]
    if not os.path.isfile(path):
        rep.info("", "the workbook was built from plan.json, but %s is not there - not compared with the plan" % path)
        return
    try:
        m = P.build_model(P.load(path))
    except P.PmError as e:
        rep.info("", "plan.json was not read, not compared with the plan: %s" % e)
        return
    L = X.LABELS[m.lang]
    for key in ("plan", "gantt"):
        if L[key] not in wb.sheetnames:
            rep.err("", "no sheet \"%s\"" % L[key])
    if L["plan"] not in wb.sheetnames or L["gantt"] not in wb.sheetnames:
        return
    ws, wv = wb[L["plan"]], wbest[L["plan"]]
    head = [ws.cell(X.HEAD_ROW, j).value for j in range(1, len(X.HEADERS[m.lang]) + 1)]
    if head != X.HEADERS[m.lang]:
        rep.err("%s!%d" % (L["plan"], X.HEAD_ROW), "columns do not match the expected ones: %s" % ", ".join(str(h) for h in head))
        return
    got = []
    for r in range(X.FIRST, ws.max_row + 1):
        if ws.cell(r, 1).value not in (None, ""):
            got.append((r, str(ws.cell(r, 1).value)))
    want = [t["id"] for t in m.tasks]
    if len(got) != len(want):
        rep.err(L["plan"], "tasks in Excel %d, in plan.json %d" % (len(got), len(want)))
    elif [i for _, i in got] != want:
        rep.err(L["plan"], "task order or ids do not match plan.json")
    gantt_rows = sum(1 for r in range(X.FIRST, wb[L["gantt"]].max_row + 1) if wb[L["gantt"]].cell(r, 1).value not in (None, ""))
    if gantt_rows != len(want):
        rep.err(L["gantt"], "rows on sheet \"%s\" %d, tasks in plan.json %d" % (L["gantt"], gantt_rows, len(want)))
    fmt = lambda d: d.strftime("%d.%m.%Y")
    by_id = {i: r for r, i in got}
    for t in m.tasks:
        r = by_id.get(t["id"])
        if r is None:
            continue
        for col, key, word in ((4, "start", "start"), (5, "end", "end")):
            v = wv.cell(r, col).value
            if v is None or t["summary"] and not isinstance(v, (datetime.date, datetime.datetime)):
                continue
            v = v.date() if isinstance(v, datetime.datetime) else v
            if v != t[key]:
                rep.warn("%s!%s%d" % (L["plan"], "DE"[col - 4], r), "task %s %s: Excel has %s, plan.json has %s - "
                         "was Excel edited by hand? Update plan.json with plan import" % (word, t["id"], fmt(v) if hasattr(v, "strftime") else v, fmt(t[key])))


# ---------------------------------------------------------------- comparison

class Num(float):
    """A number read from a string: decimals and the percent flag are needed for rounding."""
    dec = 0
    pct = False


def _norm(v):
    """Cell value in a comparable form: None, date, float (Num for strings), str."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, datetime.datetime):
        return v.date() if v.time() == datetime.time() else v.isoformat(sep=" ")
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("\u00a0", " ")
    m = DATE_RE.fullmatch(s)
    if m:
        for f in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%y", "%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S"):
            try:
                d = datetime.datetime.strptime(s, f)
                return d.date() if d.time() == datetime.time() else s
            except ValueError:
                pass
    if NUM_RE.fullmatch(s):
        body = s.rstrip("% ").replace(" ", "").replace(",", ".")
        n = Num(body)
        n.dec = len(body.split(".")[1]) if "." in body else 0
        n.pct = s.endswith("%")
        return n
    return s


def _close(x, y):
    return abs(x - y) <= 1e-9 * max(1.0, abs(x), abs(y))


def _eq(a, b):
    serial = lambda d: float((d - datetime.date(1899, 12, 30)).days)
    if isinstance(a, datetime.date) and isinstance(b, float):
        a = serial(a)
    elif isinstance(b, datetime.date) and isinstance(a, float):
        b = serial(b)
    if isinstance(a, float) and isinstance(b, float) and not isinstance(a, bool) and not isinstance(b, bool):
        for s, x in ((a, b), (b, a)):
            if isinstance(s, Num) and not isinstance(x, Num):
                return any(_close(round(c, s.dec), float(s)) for c in ((x, x * 100) if s.pct else (x,)))
        return _close(a, b)
    return a == b


def _show(v):
    if v is None:
        return "empty"
    if isinstance(v, datetime.date):
        return v.strftime("%d.%m.%Y")
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else ("%g" % v)
    return "«%s»" % v


def _values(path):
    """{sheet: value rows}, {sheet: formula cells without a value} and a recalculation note."""
    ox = _ox()
    wv = ox.load_workbook(path, data_only=True)
    wf = ox.load_workbook(path)
    unknown = {ws.title: {(c.row, c.column) for c, _ in _formulas(ws) if wv[ws.title][c.coordinate].value is None}
               for ws in wf.worksheets}
    note = ""
    if any(unknown.values()):
        with recalc(path) as (rc, how):
            if rc:
                wv = ox.load_workbook(rc, data_only=True)
                unknown = {k: set() for k in unknown}
                note = "formulas recalculated via %s" % how
            else:
                note = "no recalculation (%s)" % how
    rows = {ws.title: [[c.value for c in r] for r in ws.iter_rows()] for ws in wv.worksheets}
    return rows, unknown, note


def _other(other, first_sheet):
    """Other comparison source -> ({sheet: rows}, {sheet: unknown cells}, single_table, note)."""
    deck, sources = P.pptx_deck()
    src = other
    if sources.is_url(other):
        try:
            src = sources.fetch(other)
        except sources.SourceError as e:
            raise P.PmError(str(e))
    elif not os.path.isfile(other):
        raise P.PmError("file %s not found" % other)
    ext = os.path.splitext(src)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        rows, unknown, note = _values(src)
        return rows, unknown, False, note
    if ext == ".csv":
        return {first_sheet: deck.load_csv(src)}, {}, True, ""
    if ext == ".json":
        try:
            data = deck.read_json(src)
        except ValueError as e:
            raise P.PmError("%s: JSON cannot be parsed (%s)" % (other, e))
        if isinstance(data, dict) and isinstance(data.get("values"), list):
            data = data["values"]
        if isinstance(data, list):
            return {first_sheet: data}, {}, True, ""
        if isinstance(data, dict) and all(isinstance(v, list) for v in data.values()):
            return data, {}, False, ""
        raise P.PmError("the JSON export must look like {\"Sheet\": [[...], ...]}")
    raise P.PmError("cannot read %s: need xlsx, csv, JSON or a Google Sheets link" % other)


def _trim(rows):
    """Rows without empty tails (values stay as they are)."""
    rows = [list(r) for r in rows]
    while rows and all(_norm(c) is None for c in rows[-1]):
        rows.pop()
    return rows


def _same(x, y):
    """Two texts compare as text (ids "1.10" and "1.1" differ), the rest through _eq by value meaning."""
    if isinstance(x, str) and isinstance(y, str) and not (DATE_RE.fullmatch(x) and DATE_RE.fullmatch(y)):
        return x.replace("\u00a0", " ").strip() == y.replace("\u00a0", " ").strip()
    return _eq(_norm(x), _norm(y))


def compare(path, other, sheet=None):
    """Compares cell values of workbook path with another source."""
    rep = P.Report()
    a_rows, a_unknown, a_note = _values(path)
    first = sheet or next(iter(a_rows))
    if sheet and sheet not in a_rows:
        raise P.PmError("%s has no sheet \"%s\"; available: %s" % (os.path.basename(path), sheet, ", ".join(a_rows)))
    b_rows, b_unknown, single, b_note = _other(other, first)
    for n in (a_note, b_note):
        if n:
            rep.info("", n)
    for name in b_rows:
        if name not in a_rows:
            rep.err(name, "sheet exists only in the other file")
    diffs, skipped, cells = [], 0, 0
    for name, ar in a_rows.items():
        if name not in b_rows:
            if not single:
                rep.warn(name, "sheet not compared: it is not in the other file")
            continue
        if single and name != first:
            continue
        a, b = _trim(ar), _trim(b_rows[name])
        skip = a_unknown.get(name, set()) | b_unknown.get(name, set())
        for i in range(max(len(a), len(b))):
            ra, rb = a[i] if i < len(a) else [], b[i] if i < len(b) else []
            for j in range(max(len(ra), len(rb))):
                if (i + 1, j + 1) in skip:
                    skipped += 1
                    continue
                x = ra[j] if j < len(ra) else None
                y = rb[j] if j < len(rb) else None
                cells += 1
                if not _same(x, y):
                    diffs.append((name, i + 1, j + 1, _norm(x), _norm(y)))
    ox = _ox()
    _cap(rep, diffs, "ERR", lambda d: ("%s!%s%d" % (d[0], ox.utils.get_column_letter(d[2]), d[1]),
                                       "Excel has %s, the other file has %s" % (_show(d[3]), _show(d[4]))))
    if skipped:
        rep.info("", "formula cells without a value not compared: %d (no recalculation)" % skipped)
    if not diffs:
        rep.add("OK", "", "values match, cells compared: %d" % cells)
    return rep
