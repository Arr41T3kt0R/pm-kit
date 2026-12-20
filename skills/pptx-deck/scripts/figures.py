"""Numbers from sources: calculation, substitution into the spec, checking against sources, and origin.

The file is called figures, not numbers: the standard library has a numbers module, and decimal and
fractions break next to it. The module does not depend on deck.py and suits other scripts (letters, minutes).

Contract (functions are pure; errors are returned as lists of `(address, message)`, not raised):

- `compute(data, base_dir) -> Result`
  data is a dict name -> query: `{"csv": file or link, "sheet", "op": sum|count|avg|min|max|value, "col",
  "where": {column: value or list}, "by": slice column, "row": value of the first column}`,
  or `{"expr": "(a - b) / b * 100"}` (arithmetic over other names, parsed with ast, no eval),
  or a ready number `{"number": 62.5, "from": "status.json: facts.done_pct"}` (if from is `file.json: path.in.json`, the number
  is checked against the value in the file), or a ready slice
  `{"numbers": {"North": 60}, "from": "..."}` (the from field is required: it is shown in the trace).
  Result.values: name -> number (float) or slice (dict group -> number, in order of appearance).
  Result.queries: name -> query description for the trace. Result.errors: [("data.q1", text)].
  Result.origins: name -> origin for ready numbers (from, or "calc name").
- `substitute(obj, values, lang, failed=()) -> (new obj, errors)`
  In strings, `{name}`, `{name:1}`, `{name:%}`, `{name:1%}` are replaced by the number in the language format
  ("ru" uses a comma, anything else a point); a string that is entirely `"=name"` becomes a number, `"=slice"`
  a list of numbers, `"=slice.keys"` a list of group names. An unknown name is an error with an address
  like `slides[2].blocks[0].value`.
- `run_checks(checks, values) -> errors`: `{"sum": [names], "equals": name or number, "tol": number}`.
  The default tolerance is the larger of 0.5 % of the target value and 0.5.
- `source_files(spec) -> [paths]`: `sources`, files from `data` and the `csv` fields of blocks.
- `known_numbers(files, base_dir, result=None) -> (Known, errors)`: all numbers of the sources (table cells
  with address `file!sheet!A1`, numbers from the text of docx/pdf/md/txt/pptx) and of calculations.
- `slide_texts(spec) -> [(slide number, address, text)]`, `find_unverified(texts, known) -> [Found]`:
  numbers of the text that are not among the known ones; `trace_numbers(texts, known)` is all numbers with origin.
"""
from __future__ import annotations

import ast
import bisect
import csv
import datetime
import decimal
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)
import sources  # noqa: E402

OPS = ("sum", "count", "avg", "min", "max", "value")
QUERY_KEYS = {"csv", "sheet", "op", "col", "where", "by", "row", "expr", "number", "numbers", "from"}
NAME_RE = r"[^\W\d]\w*"
# keys whose values are not slide text: paths, colors, dates, formats
NOT_TEXT = {"type", "kind", "tone", "tones", "status", "csv", "sheet", "path", "theme", "template", "id", "after",
            "date", "start", "end", "today", "format", "direction", "lang", "from", "to", "number"}
NUM_KEYS = {"value", "values"}  # numbers typed into block fields are checked as text


class NumError(Exception):
    pass


class Result:
    def __init__(self):
        self.values, self.queries, self.origins, self.errors, self.failed = {}, {}, {}, [], set()
        self.warnings = []  # [(address, message)]: a number could not be checked, but the calculation goes on


# ---------------------------------------------------------------- reading tables

_cache = {}


def col_letter(i):
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _csv_rows(path):
    try:
        with open(path, newline="", encoding="utf-8-sig") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            except csv.Error:
                dialect = csv.excel
            return [list(r) for r in csv.reader(f, dialect)]
    except UnicodeDecodeError:
        raise NumError("%s is not UTF-8; save the CSV as \"CSV UTF-8\"" % os.path.basename(path))


def _xlsx_sheets(path):
    try:
        import openpyxl
    except ImportError:
        raise NumError("Excel needs openpyxl; save the sheet as CSV")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    finally:
        wb.close()


def is_table(path):
    return sources.is_project(path) or path.lower().endswith((".xlsx", ".xlsm", ".csv", ".tsv"))


def sheets_of(path):
    """Sheets of a file: [(sheet name or None, rows)]. Empty rows are kept, so a row number equals the number in the file."""
    st = os.stat(path)
    key = (os.path.abspath(path), st.st_mtime, st.st_size)
    if key not in _cache:
        if sources.is_project(path):
            try:
                out = [(None, sources.project_rows(path))]
            except sources.SourceError as e:
                raise NumError(str(e))
        elif path.lower().endswith((".xlsx", ".xlsm")):
            out = _xlsx_sheets(path)
        else:
            out = [(None, _csv_rows(path))]
        _cache[key] = out
    return _cache[key]


def table_of(path, sheet):
    if not os.path.isfile(path):
        raise NumError("file %s not found" % path)
    shs = sheets_of(path)
    if sheet:
        for name, rows in shs:
            if name == sheet:
                return name, rows
        raise NumError("%s has no sheet \"%s\"; available: %s" % (os.path.basename(path), sheet,
                                                                  ", ".join(str(n) for n, _ in shs if n)))
    return shs[0]


def parse_number(v):
    """Number from a cell: 1 234,5 / 12% / 1e3. Empty, a dash and text give None."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (datetime.date, datetime.datetime)):
        return None
    t = str(v).strip().replace("\u00a0", "").replace("\u202f", "").replace(" ", "").replace("%", "").replace("\u2212", "-")
    if not re.fullmatch(r"[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][+-]?\d+)?", t):
        return None
    return float(t.replace(",", "."))


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _find_col(header, name, where):
    want = _text(name).casefold()
    for i, h in enumerate(header):
        if _text(h).casefold() == want:
            return i
    raise NumError("%s: no column \"%s\"; available: %s" % (where, name, ", ".join(_text(h) for h in header if _text(h))))


# ---------------------------------------------------------------- expressions

_BIN = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b, ast.Mult: lambda a, b: a * b}
_FUNCS = {"round": round, "abs": abs}


def parse_expr(src):
    """Parses arithmetic with ast and a whitelist of nodes. Anything else is a NumError."""
    if not isinstance(src, str) or not src.strip():
        raise NumError("expr must be a non-empty string")
    if len(src) > 300:
        raise NumError("expr is longer than 300 characters; split it into several names")
    try:
        tree = ast.parse(src.strip(), mode="eval")
    except SyntaxError:
        raise NumError("cannot parse the expression \"%s\"" % src)

    def check(n):
        if isinstance(n, ast.Expression):
            return check(n.body)
        if isinstance(n, ast.BinOp) and isinstance(n.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            check(n.left), check(n.right)
        elif isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
            check(n.operand)
        elif isinstance(n, ast.Constant) and isinstance(n.value, (int, float)) and not isinstance(n.value, bool):
            pass
        elif isinstance(n, ast.Name):
            pass
        elif isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in _FUNCS and not n.keywords \
                and 1 <= len(n.args) <= (2 if n.func.id == "round" else 1):
            for a in n.args:
                check(a)
        else:
            raise NumError("%s is not allowed in the expression \"%s\"; allowed: numbers, names, + - * /, brackets, round(x, n), abs(x)"
                           % (type(n).__name__, src))
    check(tree)
    return tree


def eval_expr(src, names):
    """Value of an expression; names is name -> number. Division by zero and an unknown name are a NumError."""
    tree = parse_expr(src)

    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant):
            return n.value
        if isinstance(n, ast.Name):
            if n.id not in names:
                raise NumError("unknown name \"%s\"" % n.id)
            return names[n.id]
        if isinstance(n, ast.UnaryOp):
            return -ev(n.operand) if isinstance(n.op, ast.USub) else ev(n.operand)
        if isinstance(n, ast.BinOp):
            a, b = ev(n.left), ev(n.right)
            if isinstance(n.op, ast.Div):
                if b == 0:
                    raise NumError("division by zero in \"%s\"" % src)
                return a / b
            return _BIN[type(n.op)](a, b)
        return _FUNCS[n.func.id](*[ev(a) for a in n.args])
    return float(ev(tree))


def _expr_names(src):
    return [n.id for n in ast.walk(parse_expr(src)) if isinstance(n, ast.Name) and n.id not in _FUNCS]


# ---------------------------------------------------------------- data calculation

def _match(cell, want):
    a, b = parse_number(cell), parse_number(want)
    if a is not None and b is not None:
        return a == b
    return _text(cell).casefold() == _text(want).casefold()


def _query(q, base_dir, where):
    """One table query. Returns (value or slice, description)."""
    if not isinstance(q.get("csv"), str) or not q["csv"].strip():
        raise NumError("need one of: expr, number, numbers, or csv with op")
    op = q.get("op")
    if op not in OPS:
        raise NumError("unknown op \"%s\"; allowed: %s" % (op, ", ".join(OPS)))
    try:
        path = sources.local(base_dir, q["csv"])
    except sources.SourceError as e:
        raise NumError(str(e))
    sheet, rows = table_of(path, q.get("sheet"))
    base = q["csv"] if sources.is_url(q["csv"]) else os.path.basename(path)
    ri = next((i for i, r in enumerate(rows) if any(_text(c) for c in r)), None)
    if ri is None:
        raise NumError("table %s is empty" % base)
    header = rows[ri]
    body = [(i, r) for i, r in enumerate(rows) if i > ri and any(_text(c) for c in r)]

    def cell(r, j):
        return r[j] if j < len(r) else None

    if q.get("where") is not None and not isinstance(q["where"], dict):
        raise NumError("where must be a dict {column: value}")
    cond = dict(q.get("where") or {})
    if q.get("row") is not None:
        cond[_text(header[0]) or "A"] = q["row"]
    conds = []
    for name, want in cond.items():
        conds.append((_find_col(header, name, where), want if isinstance(want, list) else [want]))
    body = [(i, r) for i, r in body if all(any(_match(cell(r, j), w) for w in wants) for j, wants in conds)]
    desc = "%s(%s) · %s%s" % (op, q.get("col") or "", base, "!" + sheet if sheet else "")
    if cond:
        desc += " · where " + ", ".join("%s=%s" % (k, "|".join(map(str, v)) if isinstance(v, list) else v)
                                        for k, v in cond.items())
    if op == "value" and len(body) != 1:
        raise NumError("the condition of value matches %d rows, exactly one is needed. Refine row or where" % len(body))
    col = None
    if op != "count" or q.get("col"):
        if not q.get("col"):
            raise NumError("op \"%s\" needs the col column" % op)
        col = _find_col(header, q["col"], where)

    def agg(items):
        if op == "count":
            return float(len(items) if col is None else sum(1 for _, r in items if _text(cell(r, col))))
        nums = []
        for i, r in items:
            v = cell(r, col)
            if not _text(v):
                continue
            n = parse_number(v)
            if n is None:
                raise NumError("column \"%s\" has a non-number: \"%s\" (%s%d)" % (q["col"], _text(v), col_letter(col), i + 1))
            nums.append(n)
        if not nums:
            raise NumError("the condition leaves no numbers in column \"%s\"" % q["col"])
        return {"sum": sum, "avg": lambda x: sum(x) / len(x), "min": min, "max": max, "value": lambda x: x[0]}[op](nums)

    if q.get("by"):
        g = _find_col(header, q["by"], where)
        groups = {}
        for it in body:
            groups.setdefault(_text(cell(it[1], g)) or "(empty)", []).append(it)
        if not groups:
            raise NumError("the condition leaves no rows")
        return {k: agg(v) for k, v in groups.items()}, desc + " · by " + str(q["by"])
    if not body and op != "count":
        raise NumError("the condition leaves no rows (check where and the spelling of values)")
    return agg(body), desc


def _ready(q):
    """Ready number or slice with its origin: (value, from)."""
    src = q.get("from")
    if not isinstance(src, str) or not src.strip():
        raise NumError("say where the number comes from: the from field, for example \"status.json: facts.done_pct\"")

    def num(v):
        if isinstance(v, bool) or not isinstance(v, (int, float)):
            raise NumError("%r is not a number" % (v,))
        return float(v)
    if "number" in q:
        return num(q["number"]), src.strip()
    if not isinstance(q["numbers"], dict) or not q["numbers"]:
        raise NumError("numbers must be a dict {group: number}")
    return {str(k): num(v) for k, v in q["numbers"].items()}, src.strip()


_FROM_RE = re.compile(r"(.+?\.json):\s*(\S.*)", re.I)


def _check_from(val, origin, base_dir, where, res):
    """`from` like "file.json: path.in.json": the number must match the value at the path; no file or key is a warning."""
    m = _FROM_RE.fullmatch(origin)
    if not m or sources.is_url(m.group(1)):
        return
    name, path = m.group(1).strip(), m.group(2).strip()
    full = name if os.path.isabs(name) else os.path.join(base_dir, name)

    def warn(msg):
        res.warnings.append((where, "%s: %s; the number is not checked against the source" % (origin, msg)))
    if not os.path.isfile(full):
        return warn("file %s not found" % name)
    try:
        with open(full, encoding="utf-8-sig") as f:
            cur = json.load(f)
    except (OSError, ValueError):
        return warn("file %s cannot be read as JSON" % name)
    for tok in re.findall(r"\[\d+\]|[^.\[\]]+", path):
        try:
            cur = cur[int(tok[1:-1])] if tok.startswith("[") else cur[tok]
        except (KeyError, IndexError, TypeError):
            return warn("%s has no \"%s\"" % (name, tok))
    if isinstance(cur, dict) and "value" in cur:  # a status.json fact: {"value": ..., "from": ...}
        cur = cur["value"]
    if isinstance(cur, bool) or not isinstance(cur, (int, float)):
        return warn("the path does not point to a number")
    if abs(cur - val) > 1e-6 * max(1.0, abs(cur)):
        raise NumError("number %s does not match %s: the file has %s" % (fmt(val, None, False, "en"), origin,
                                                                       fmt(cur, None, False, "en")))


def compute(data, base_dir):
    """Computes all names from data. An error in one name does not stop the others."""
    res = Result()
    if data is None:
        return res
    if not isinstance(data, dict):
        res.errors.append(("data", "data must be a dict {name: query}"))
        return res

    def resolve(name, stack):
        if name in res.values:
            return res.values[name]
        if name in res.failed:
            raise NumError("\"%s\" was not computed (error above)" % name)
        if name not in data:
            raise NumError("unknown name \"%s\"; available: %s" % (name, ", ".join(data) or "—"))
        if name in stack:
            raise NumError("names refer to each other: %s" % " → ".join(stack + [name]))
        q, where = data[name], "data.%s" % name
        try:
            if not name.isidentifier() or name in _FUNCS:
                raise NumError("name \"%s\" must consist of letters, digits and _, must not start with a digit and must not be round or abs" % name)
            if not isinstance(q, dict):
                raise NumError("a query is a dict {csv, op, col, ...}, {expr}, {number, from} or {numbers, from}")
            bad = set(q) - QUERY_KEYS
            if bad:
                raise NumError("unknown fields %s; allowed: %s" % (sorted(bad), ", ".join(sorted(QUERY_KEYS))))
            origin = None
            if "number" in q or "numbers" in q:
                val, origin = _ready(q)
                desc = "from " + origin
                if "number" in q:
                    _check_from(val, origin, base_dir, where, res)
            elif "expr" in q:
                names = {}
                for n in _expr_names(q["expr"]):
                    v = resolve(n, stack + [name])
                    if isinstance(v, dict):
                        raise NumError("\"%s\" is a slice, but expr needs a single number" % n)
                    names[n] = v
                val, desc = eval_expr(q["expr"], names), "expr: %s" % q["expr"].strip()
            else:
                val, desc = _query(q, base_dir, where)
        except NumError as e:
            res.failed.add(name)
            if not str(e).endswith("(error above)") and not any(p == where for p, _ in res.errors):
                res.errors.append((where, str(e)))
            raise
        res.values[name], res.queries[name] = val, desc
        if origin:
            res.origins[name] = origin
        return val

    for name in data:
        try:
            resolve(name, [])
        except NumError:
            pass
    return res


# ---------------------------------------------------------------- checks

def _flat(v):
    return list(v.values()) if isinstance(v, dict) else [v]


def run_checks(checks, values):
    """Sum checks: `{"sum": [names], "equals": name or number, "tol": number}`. Returns a list of (address, message)."""
    errs = []
    if checks is None:
        return errs
    if not isinstance(checks, list):
        return [("checks", "checks must be a list of checks [{sum: [...], equals: ...}]")]
    for i, ck in enumerate(checks):
        where = "checks[%d]" % i
        try:
            if not isinstance(ck, dict) or "sum" not in ck or "equals" not in ck:
                raise NumError("a check is {\"sum\": [names], \"equals\": name or number}")
            names = ck["sum"] if isinstance(ck["sum"], list) else [ck["sum"]]
            total = 0.0
            for n in names:
                if n not in values:
                    raise NumError("unknown name \"%s\"" % n)
                total += sum(_flat(values[n]))
            eq = ck["equals"]
            if isinstance(eq, str):
                if eq not in values:
                    raise NumError("unknown name \"%s\"" % eq)
                if isinstance(values[eq], dict):
                    raise NumError("equals must be a single number, but \"%s\" is a slice" % eq)
                target = values[eq]
            elif isinstance(eq, (int, float)) and not isinstance(eq, bool):
                target = float(eq)
            else:
                raise NumError("equals must be a name from data or a number")
            try:
                tol = max(abs(target) * 0.005, 0.5) if ck.get("tol") is None else float(ck["tol"])
            except (TypeError, ValueError):
                raise NumError("tol must be a number")
        except NumError as e:
            errs.append((where, str(e)))
            continue
        if abs(total - target) > tol:
            errs.append((where, "sum %s = %s, expected %s (difference %s, tolerance %s)"
                         % (" + ".join(names), fmt(total, None, False, "ru"), fmt(target, None, False, "ru"),
                            fmt(abs(total - target), None, False, "ru"), fmt(tol, None, False, "ru"))))
    return errs


# ---------------------------------------------------------------- substitution

def fmt(v, dec, pct, lang):
    """Number in the language format. dec=None means sensible precision: integers without decimals, from 1000 rounded to an integer."""
    sep = "," if lang == "ru" else "."
    auto = dec is None
    if auto:
        a = abs(v)
        dec = 0 if (abs(v - round(v)) < 1e-9 or a >= 1000) else 1 if a >= 10 else 2
    q = decimal.Decimal(repr(float(v))).quantize(decimal.Decimal(1).scaleb(-dec), decimal.ROUND_HALF_UP)
    ip, _, frac = format(abs(q), "f").partition(".")
    if auto:
        frac = frac.rstrip("0")
    if len(ip) > 3:
        ip = format(int(ip), ",").replace(",", "\u00a0")
    s = ip + (sep + frac if frac else "") + ("%" if pct else "")
    return ("\u2212" + s) if q < 0 else s


def _plain(v):
    return int(v) if float(v).is_integer() else round(v, 10)


def substitute(obj, values, lang, failed=(), path="", skip_keys=("csv", "path", "template", "theme")):
    """Substitutes names from values into the strings of obj. Returns (new object, [(address, message)])."""
    errs = []
    inline = re.compile(r"\{(%s)(?::(\d*)(%%?))?\}" % NAME_RE)
    whole = re.compile(r"=(%s)(\.keys)?" % NAME_RE)

    def unknown(name, p):
        if name not in failed:  # the calculation error is already shown
            errs.append((p, "unknown name \"%s\"; available: %s" % (name, ", ".join(values) or "—")))

    def walk(o, p):
        if isinstance(o, dict):
            return {k: (v if k in skip_keys else walk(v, "%s.%s" % (p, k) if p else k)) for k, v in o.items()}
        if isinstance(o, list):
            return [walk(v, "%s[%d]" % (p, i)) for i, v in enumerate(o)]
        if not isinstance(o, str):
            return o
        m = whole.fullmatch(o.strip())
        if m:
            name, keys = m.group(1), m.group(2)
            if name not in values:
                unknown(name, p)
                return o
            v = values[name]
            if keys:
                if not isinstance(v, dict):
                    errs.append((p, "\"%s\" is a single number, it has no .keys" % name))
                    return o
                return list(v)
            return [_plain(x) for x in v.values()] if isinstance(v, dict) else _plain(v)

        def rep(m):
            name = m.group(1)
            if name not in values:
                unknown(name, p)
                return m.group(0)
            if isinstance(values[name], dict):
                errs.append((p, "\"%s\" is a slice: text needs a single number, put a slice into values as \"=%s\"" % (name, name)))
                return m.group(0)
            return fmt(values[name], int(m.group(2)) if m.group(2) else None, m.group(3) == "%", lang)
        return inline.sub(rep, o)
    return walk(obj, path), errs


# ---------------------------------------------------------------- numbers in text

_NUM = r"\d{1,3}(?:[ \u00a0\u202f,.]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?"
# Russian and English words for thousand/million/billion/trillion
_WORDS = (r"%|тыс(?:яч\w*|\.)?|млн\.?|миллион\w*|млрд\.?|миллиард\w*|трлн\.?|триллион\w*|"
          r"thousand|million|billion|bn")
NUM_RE = re.compile(r"(?P<num>%s)(?:\s?(?P<w>%s)(?!\w)|(?P<l>[kKMB])(?!\w))?" % (_NUM, _WORDS), re.I)
MULT = {"тыс": 1e3, "thousand": 1e3, "k": 1e3, "млн": 1e6, "миллион": 1e6, "million": 1e6, "m": 1e6,
        "млрд": 1e9, "миллиард": 1e9, "billion": 1e9, "bn": 1e9, "b": 1e9, "трлн": 1e12, "триллион": 1e12}
# date, time, version: numbers in them are not figures
SKIP_RE = re.compile(r"\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[./]\d{1,2}[./]\d{2,4}|\d{1,2}:\d{2}(?::\d{2})?|(?<!\d)\d+\.\d{1,2}\.\d+(?!\d)")
# month names, Russian and English
MONTH_RE = re.compile(r"\s*(?:янв|фев|мар|апр|ма[яй]|июн|июл|авг|сен|окт|ноя|дек|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)", re.I)

# a month before the number: "Jun 30", "июня 30"; the whole name, so that "Marketing 5" is not eaten
MONTH_BEFORE_RE = re.compile(
    r"(?<!\w)(?:янв(?:аря|арь)?|фев(?:раля|раль)?|мар(?:та|т)?|апр(?:еля|ель)?|ма[яй]|июн[яь]?|июл[яь]?|"
    r"авг(?:уста|уст)?|сен(?:тября|тябрь)?|окт(?:ября|ябрь)?|ноя(?:бря|брь)?|дек(?:абря|абрь)?|"
    r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|"
    r"oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?\s+$", re.I)
# headers of identifier columns: a number matching a row id does not confirm a figure
IDENT_RE = re.compile(r"(?:id|ид|№|#|no\.?|nr\.?|номер|№\s*п/п)", re.I)
# numbers in these fields are checked even when small (up to 10): a KPI value and a slide title
STRICT_RE = re.compile(r"^slides\[\d+\]\.title$|\.(?:%s)(?:\[\d+\])*$" % "|".join(sorted(NUM_KEYS)))


class Found:
    """A number of a text. n is how many known numbers matched, ident_only: all matches are in identifier columns."""

    def __init__(self, slide, path, raw, origin, skip=None, n=0, ident_only=False):
        self.slide, self.path, self.raw, self.origin, self.skip = slide, path, raw, origin, skip
        self.n, self.ident_only = n, ident_only


def _candidates(tok):
    """Values of a token as (number, decimals): "1,234" can be 1.234 or 1234."""
    if re.search(r"[\u00a0\u202f ]", tok):
        t = re.sub(r"[\u00a0\u202f ]", "", tok)
        m = re.search(r"[.,](\d+)$", t)
        return [(float(t.replace(",", ".")), len(m.group(1)) if m else 0)]
    seps = re.findall(r"[.,]", tok)
    if not seps:
        return [(float(tok), 0)]
    if len(seps) == 1:
        head, tail = re.split(r"[.,]", tok)
        out = [(float(head + "." + tail), len(tail))]
        if len(tail) == 3 and 1 <= len(head) <= 3 and not head.startswith("0"):
            out.append((float(head + tail), 0))
        return out
    if len(set(seps)) == 1:  # 1.234.567 or 1,234,567
        return [(float(re.sub(r"[.,]", "", tok)), 0)]
    i = max(tok.rfind(","), tok.rfind("."))  # 1.234,56: the last sign is the decimal one
    return [(float(re.sub(r"[.,]", "", tok[:i]) + "." + tok[i + 1:]), len(tok) - i - 1)]


def scan(text, skip_small=True):
    """Numbers of a text: list of (raw fragment, candidates, multiplier, percent, skip reason or None).

    skip_small=False does not skip numbers up to 10: this is how KPI values and slide titles are checked."""
    clean = text
    for m in SKIP_RE.finditer(text):
        clean = clean[:m.start()] + " " * (m.end() - m.start()) + clean[m.end():]
    out = []
    for m in NUM_RE.finditer(clean):
        tok, s, e = m.group("num"), m.start(), m.end()
        unit = (m.group("w") or m.group("l") or "").lower().rstrip(".")
        pct = unit == "%"
        mult = 1.0
        if unit and not pct:
            key = next((k for k in MULT if unit.startswith(k)), None)
            mult = MULT[key] if key else 1.0
        before = clean[max(0, s - 2):s]
        reason = None
        if before[-1:].isalpha() or (len(before) == 2 and before[0].isalpha() and before[1] in "-\u2013\u2212"):
            reason = "part of a word"
        elif clean[:s].rstrip()[-1:] in ("№", "#"):
            reason = "item number"
        elif re.match(r"-[^\W\d_]", clean[e:e + 2]):
            reason = "ordinal"
        elif not unit and (MONTH_RE.match(clean, e) or MONTH_BEFORE_RE.search(clean[:s])):  # "15 Mar" and "Mar 15"
            reason = "date"
        elif not unit and re.fullmatch(r"(19|20)\d\d|2100", tok):
            reason = "year"
        cands = _candidates(tok)
        if reason is None and skip_small and not unit and all(c[0] <= 10 for c in cands):
            reason = "small number"
        out.append((text[s:e].strip(), cands, mult, pct, reason))
    return out


class Known:
    """Known numbers: value -> origin. Lookup tolerates rounding to the shown precision."""

    def __init__(self):
        self.items = []
        self._sorted = None

    def add(self, value, origin, ident=False, calc=False):
        if value is not None and value == value:
            # знак на слайде сканер не читает («−0,05 млн», «экономия 0,05 млн»), поэтому сверяем по модулю
            self.items.append((abs(float(value)), len(self.items), origin, ident, calc))
            self._sorted = None

    def __len__(self):
        return len(self.items)

    def matches(self, cands, mult, pct):
        """All known numbers that match the token: [(index, origin, in an identifier column)] by ascending index."""
        if self._sorted is None:
            self._sorted = sorted(self.items)
            self._keys = [x[0] for x in self._sorted]
        # расчёт из data может быть уже в единицах подписи («{x_m} млн» при x_m = 0,9): его сверяем и без множителя
        for scale, m, only_calc in [(sc, mult, False) for sc in ((1.0, 100.0) if pct else (1.0,))] + (
                [(1.0, 1.0, True)] if mult != 1 else []):
            found = {}
            for num, d in cands:
                tol = 0.5 * 10 ** -d + 1e-9
                lo, hi = (num - tol) * m / scale, (num + tol) * m / scale
                a = bisect.bisect_left(self._keys, lo - 1e-9 * abs(lo))
                b = bisect.bisect_right(self._keys, hi + 1e-9 * abs(hi))
                for _, idx, origin, ident, calc in self._sorted[a:b]:
                    if calc or not only_calc:
                        found[idx] = (idx, origin, ident)
            if found:
                return [found[i] for i in sorted(found)]
        return []

    def find(self, cands, mult, pct):
        m = self.matches(cands, mult, pct)
        return m[0][1] if m else None


def source_files(spec):
    """Source files of a spec: sources, csv from data and from blocks, no repeats, in order of appearance."""
    out = []

    def add(p):
        if isinstance(p, str) and p.strip() and p not in out:
            out.append(p)
    srcs = spec.get("sources")
    for p in srcs if isinstance(srcs, list) else [srcs]:
        add(p)
    data = spec.get("data")
    for q in data.values() if isinstance(data, dict) else []:
        if isinstance(q, dict):
            add(q.get("csv"))

    def walk(o):
        if isinstance(o, dict):
            add(o.get("csv"))
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
    walk(spec.get("slides"))
    return out


def known_numbers(files, base_dir, result=None):
    """Numbers of calculations and files. Returns (Known, [(source address, message)])."""
    known, errs = Known(), []
    if result is not None:
        for name, v in result.values.items():
            origin = result.origins.get(name) or "calc %s" % name
            for k, x in (v.items() if isinstance(v, dict) else [(None, v)]):
                known.add(x, origin if k is None or name in result.origins else "calc %s[%s]" % (name, k), calc=True)
    for i, f in enumerate(files):
        where = "sources[%d]" % i
        try:
            path = sources.local(base_dir, f)
            if not os.path.isfile(path):
                raise NumError("file %s not found" % f)
            label = f if sources.is_url(f) else os.path.basename(f)
            if is_table(path):
                for name, rows in sheets_of(path):
                    pre = name + "!" if len(sheets_of(path)) > 1 and name else ""
                    hr = next((i for i, row in enumerate(rows) if any(_text(c) for c in row)), None)
                    ids = {c for c, h in enumerate(rows[hr]) if IDENT_RE.fullmatch(_text(h))} if hr is not None else set()
                    for r, row in enumerate(rows):
                        for c, v in enumerate(row):
                            n = parse_number(v)
                            if n is not None:
                                known.add(n, "%s!%s%s%d" % (label, pre, col_letter(c), r + 1), c in ids and r > hr)
            else:
                for raw, cands, mult, _, _ in scan(_read_text(path)):
                    for num, _ in cands:
                        known.add(num * mult, label)
        except (NumError, sources.SourceError) as e:
            errs.append((where, str(e)))
        except SystemExit as e:  # extract.py exits when pdftotext or pypdf is missing
            errs.append((where, str(e) or "cannot read %s" % f))
        except Exception as e:
            errs.append((where, "cannot read %s (%s)" % (f, type(e).__name__)))
    return known, errs


def _read_text(path):
    import extract
    low = path.lower()
    if low.endswith(".docx"):
        return extract.docx_dump(path)
    if low.endswith(".pdf"):
        return extract.pdf_dump(path)
    if low.endswith((".pptx", ".potx")):
        return extract.pptx_dump(path, False, None)
    with open(path, encoding="utf-8-sig", errors="replace") as f:
        return f.read()


def slide_texts(spec):
    """Slide texts and numbers in the value/values fields: [(slide number, address, text)]."""
    out = []

    def walk(o, slide, p, key=None):
        if isinstance(o, dict):
            for k, v in o.items():
                if k not in NOT_TEXT:
                    walk(v, slide, "%s.%s" % (p, k), k)
        elif isinstance(o, list):
            for i, v in enumerate(o):
                walk(v, slide, "%s[%d]" % (p, i), key)
        elif isinstance(o, str):
            out.append((slide, p, o))
        elif isinstance(o, (int, float)) and not isinstance(o, bool) and key in NUM_KEYS:
            out.append((slide, p, format(o, "f").rstrip("0").rstrip(".") if isinstance(o, float) else str(o)))
    for i, sd in enumerate(spec.get("slides") or []):
        walk(sd, i + 1, "slides[%d]" % i)
    if spec.get("footer"):
        walk(spec["footer"], 0, "footer")
    return out


def trace_numbers(texts, known):
    """All numbers of the texts: [Found]; origin None means not found, skip is the reason the number is not checked."""
    out = []
    for slide, path, text in texts:
        for raw, cands, mult, pct, reason in scan(text, not STRICT_RE.search(path)):
            ms = [] if reason else known.matches(cands, mult, pct)
            out.append(Found(slide, path, raw, ms[0][1] if ms else None, reason, len(ms), bool(ms) and all(x[2] for x in ms)))
    return out


def find_unverified(texts, known):
    """Numbers of the texts that are not in the sources or calculations."""
    return [f for f in trace_numbers(texts, known) if f.origin is None and not f.skip]
