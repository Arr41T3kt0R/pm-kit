"""RAID log: check raid.json, build an Excel file with one sheet per type, import from Excel.

Commands (via pm.py):
  pm.py raid check raid.json [--plan plan.json]   check the log
  pm.py raid build raid.json -o RAID.xlsx          Excel (sheets Risks, Assumptions, Issues, Decisions) and its check
  pm.py raid import RAID.xlsx -o raid.json         log from our own Excel or any table with recognizable headers

Functions for other modules: load_raid(path), check_raid(raid, plan_model=None, report=None), opt(args, name).
"""
from __future__ import annotations

import datetime
import json
import os
import re

import plan as P
import plan_xlsx as X

MARK = "pm-kit:raid:"
TYPES = ("risk", "assumption", "issue", "decision")
SHEETS = {"risk": "Risks", "assumption": "Assumptions", "issue": "Issues", "decision": "Decisions"}
LEVELS = ("high", "medium", "low")
STATUSES = ("open", "closed")
RU = {"high": "High", "medium": "Medium", "low": "Low", "open": "Open", "closed": "Closed"}  # shown in Excel; name kept
HEAD = ["ID", "Description", "Owner", "Impact", "Probability", "Mitigation", "Due", "Status", "Tasks", "Date",
        "Note"]
KEYS = ["id", "title", "owner", "impact", "probability", "mitigation", "due", "status", "tasks", "date", "note"]
# headers of foreign tables; order matters: "Date" must not take "Due date"
WORDS = (
    ("id", ("id", "№", "номер", "код")),
    ("type", ("тип", "type")),
    ("owner", ("ответствен", "owner", "responsible", "assignee", "принял")),
    ("impact", ("влияни", "impact", "severity", "критичност")),
    ("probability", ("вероятност", "probability", "likelihood")),
    ("mitigation", ("меры", "мера", "mitigation", "действия")),
    ("due", ("срок", "due", "deadline")),
    ("status", ("статус", "status", "состояние")),
    ("tasks", ("задачи", "задача", "tasks")),
    ("date", ("дата", "date")),
    ("note", ("примечание", "note", "комментар", "comment")),
    ("title", ("описание", "риск", "название", "суть", "title", "description", "risk", "issue", "проблема", "name",
               "допущение", "решение")),
)
PREFIX = {"risk": "R", "assumption": "A", "issue": "I", "decision": "D"}
SHEET_HINT = (("риск", "risk"), ("допущ", "assumption"), ("assum", "assumption"), ("проблем", "issue"),
              ("issue", "issue"), ("problem", "issue"), ("решен", "decision"), ("decision", "decision"))
TYPE_WORDS = (("risk", ("риск", "risk")), ("assumption", ("допущ", "assum")),
              ("issue", ("проблем", "issue", "problem")), ("decision", ("решен", "decision")))


def opt(args, name, flag=False):
    """Value of an option like `-o path` (or a presence flag if flag=True); finds it and removes it from args."""
    if name not in args:
        return False if flag else None
    i = args.index(name)
    if flag:
        del args[i]
        return True
    if i + 1 >= len(args) or args[i + 1].startswith("-"):
        raise P.PmError("%s needs a value" % name)
    val = args[i + 1]
    del args[i:i + 2]
    return val


# ---------------------------------------------------------------- load and check

def load_raid(path):
    """raid.json as a dict {"items": [...]}; a bare list is accepted too."""
    if not os.path.isfile(path):
        raise P.PmError("log file not found: %s" % path)
    deck, _ = P.pptx_deck()
    try:
        raid = deck.read_json(path)
    except json.JSONDecodeError as e:
        raise P.PmError("%s: cannot parse JSON, line %d, column %d: %s" % (path, e.lineno, e.colno, e.msg))
    if isinstance(raid, list):
        raid = {"items": raid}
    if not isinstance(raid, dict):
        raise P.PmError("the log must be an object {\"items\": [...]}")
    return raid


def _blank(v):
    return v is None or not str(v).strip()


def check_raid(raid, plan_model=None, report=None):
    """Checks from the RAID log section of DESIGN.md. Returns a Report (a passed one is extended)."""
    rep = report if report is not None else P.Report()
    items = raid.get("items") if isinstance(raid, dict) else None
    if not isinstance(items, list):
        rep.err("items", "need a list of items {\"items\": [...]}")
        return rep
    today = plan_model.today if plan_model else datetime.date.today()
    seen, counts = {}, dict.fromkeys(TYPES, 0)
    for i, it in enumerate(items):
        a = "items[%d]" % i
        if not isinstance(it, dict):
            rep.err(a, "an item must be an object")
            continue
        iid = str(it.get("id") or "").strip()
        if not iid:
            rep.err(a + ".id", "the item has no id")
        elif iid in seen:
            rep.err(a + ".id", "id \"%s\" is already in items[%d]" % (iid, seen[iid]))
        else:
            seen[iid] = i
        typ = it.get("type")
        if typ not in TYPES:
            rep.err(a + ".type", "type \"%s\" is unknown; allowed: %s" % (typ, ", ".join(TYPES)))
        else:
            counts[typ] += 1
        if _blank(it.get("title")):
            rep.err(a + ".title", "item %s has no description" % iid)
        for k, allowed in (("impact", LEVELS), ("probability", LEVELS), ("status", STATUSES)):
            if it.get(k) not in (None, "") and it[k] not in allowed:
                rep.err("%s.%s" % (a, k), "%s \"%s\" is unknown; allowed: %s" % (k, it[k], ", ".join(allowed)))
        dates = {}
        for k in ("due", "date"):
            if it.get(k) not in (None, ""):
                try:
                    dates[k] = P.parse_date(it[k])
                except ValueError:
                    rep.err("%s.%s" % (a, k), "date \"%s\" cannot be parsed, use YYYY-MM-DD" % it[k])
        tasks = it.get("tasks")
        if tasks is not None and not (isinstance(tasks, list) and all(isinstance(x, str) for x in tasks)):
            rep.err(a + ".tasks", "tasks is a list of task ids as strings, for example [\"1.2\"]")
            tasks = []
        label = "%s \"%s\"" % (iid, it.get("title") or "")
        closed = it.get("status") == "closed"
        if typ in ("risk", "issue"):
            if _blank(it.get("owner")):
                rep.warn(a + ".owner", "%s: no owner" % label)
            if _blank(it.get("mitigation")):
                high = typ == "risk" and it.get("impact") == "high"
                rep.warn(a + ".mitigation", "%s: %s" % (label, "high risk without mitigation" if high else "no mitigation"))
        if typ == "decision":
            if "date" not in dates:
                rep.warn(a + ".date", "%s: no decision date" % label)
            if _blank(it.get("owner")):
                rep.warn(a + ".owner", "%s: who made the decision is not given" % label)
        if not closed and "due" in dates and dates["due"] < today:
            rep.warn(a + ".due", "%s: due %s has passed, the item is open" % (label, dates["due"].isoformat()))
        if plan_model:
            for t in tasks or []:
                if t.strip() not in plan_model.by_id:
                    rep.warn(a + ".tasks", "%s: the plan has no task \"%s\"" % (label, t))
    rep.add("OK", "", "items: %d (%s)" % (len(items), ", ".join("%s %d" % (SHEETS[t].lower(), counts[t]) for t in TYPES)))
    return rep


# ---------------------------------------------------------------- Excel: build

def marker_of(path):
    return X.marker_of(path)


def _row(it):
    """Cell values of an item in KEYS order; the built file is compared by them."""
    out = []
    for k in KEYS:
        v = it.get(k)
        if k in ("due", "date"):
            try:
                v = P.parse_date(v) if v not in (None, "") else None
            except ValueError:
                v = str(v)
        elif k == "tasks":
            v = ", ".join(str(x) for x in v) if v else None
        elif v in (None, ""):
            v = None
        else:
            v = RU.get(v, str(v).strip()) if k in ("impact", "probability", "status") else str(v).strip()
        out.append(P.xml_clean(v) if isinstance(v, str) else v)
    return out


def build(raid, out, raid_path):
    ox = X._openpyxl()
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = ox.Workbook()
    wb.remove(wb.active)
    fill = lambda c: PatternFill("solid", start_color=c, end_color=c)
    for typ in TYPES:
        ws = wb.create_sheet(SHEETS[typ])
        ws.append(HEAD)
        rows = [it for it in raid["items"] if it.get("type") == typ]
        for it in rows:
            ws.append(_row(it))
            for c in ws[ws.max_row]:
                X.literal(c)  # text "=..." from the log does not become a formula
        last = max(len(rows), 1) + 1
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = fill("E8EAF0")
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for r in range(2, last + 1):
            for col in "BFK":
                ws[col + str(r)].alignment = Alignment(wrap_text=True, vertical="top")
            for col in "GJ":
                ws[col + str(r)].number_format = X.DATE_FMT
        for c, w in zip("ABCDEFGHIJK", (8, 44, 16, 12, 13, 40, 12, 10, 12, 12, 30)):
            ws.column_dimensions[c].width = w
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = "A1:K%d" % last
        if rows:  # xlsx-check treats rules outside the table as an error
            ws.conditional_formatting.add("D2:D%d" % last, FormulaRule(formula=['$D2="High"'], fill=fill("F8D7DA")))
            ws.conditional_formatting.add("D2:D%d" % last, FormulaRule(formula=['$D2="Medium"'], fill=fill("FFF3C4")))
            ws.conditional_formatting.add("G2:G%d" % last, FormulaRule(
                formula=['AND(ISNUMBER($G2),$G2<TODAY(),$H2="Open")'], fill=fill("F8D7DA"),
                font=Font(color="B42318", bold=True)))
    wb.properties.keywords = MARK + os.path.abspath(raid_path)
    wb.properties.title = "RAID"
    wb.properties.creator = "pm-kit"
    X.stamp(wb)
    wb.save(out)


# ---------------------------------------------------------------- Excel: read

def _columns(head):
    head = [str(h).strip().lower() if h is not None else "" for h in head]
    col, used = {}, set()
    for key, words in WORDS:
        for i, h in enumerate(head):
            if i not in used and key not in col and h and any(h == w or (len(w) >= 3 and h.startswith(w)) for w in words):
                col[key] = i
                used.add(i)
    return col if "title" in col and len(col) >= 3 else None


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _level(s):
    t = s.lower()
    for key, words in (("high", ("высок", "high", "крит")), ("medium", ("сред", "med")), ("low", ("низк", "low"))):
        if t.startswith(words):
            return key
    return s


def _status(s):
    t = s.lower()
    if t.startswith(("закр", "clos", "done", "выполн", "готов", "решен", "решён", "resolved")):
        return "closed"
    if not t or t.startswith(("откр", "open", "new", "в работе", "актив", "active", "in progress")):
        return "open"
    return s


def _type_of(s):
    t = s.lower()
    for key, words in TYPE_WORDS:
        if t.startswith(words):
            return key
    return None


def _date(v):
    if v is None or v == "":
        return None
    try:
        return X._to_date(v).isoformat()
    except ValueError:
        return str(v).strip()  # check_raid will show the unparsed date


def read_xlsx(path):
    """Items from our own workbook or any table with recognizable headers. Returns (raid, Report)."""
    rep = P.Report()
    wb = X._openpyxl().load_workbook(path, data_only=True)
    items = []
    for ws in wb.worksheets:
        rows = [[c.value for c in r] for r in ws.iter_rows()]
        found = next(((i, c) for i, c in ((i, _columns(r)) for i, r in enumerate(rows[:15])) if c), None)
        if not found:
            rep.info(ws.title, "sheet skipped: no table with a Description column and other RAID headers")
            continue
        hdr, col = found
        hint = next((t for w, t in SHEET_HINT if w in ws.title.lower()), None)
        for r in rows[hdr + 1:]:
            get = lambda k: _text(r[col[k]]) if k in col and col[k] < len(r) else ""
            if not get("title") and not get("id"):
                continue
            iid = get("id")
            m = re.match(r"^([RAID])\d", iid.upper())
            by_id = next((t for t, p in PREFIX.items() if m and p == m.group(1)), None)
            typ = _type_of(get("type")) or hint or by_id or "risk"
            it = {"id": iid, "type": typ, "title": get("title")}
            for k in ("owner", "mitigation", "note"):
                if get(k):
                    it[k] = get(k)
            for k in ("impact", "probability"):
                if get(k):
                    it[k] = _level(get(k))
            for k in ("due", "date"):
                if k in col and col[k] < len(r) and _date(r[col[k]]):
                    it[k] = _date(r[col[k]])
            tasks = [x for x in re.split(r"[,;\s]+", get("tasks")) if x]
            if tasks:
                it["tasks"] = tasks
            it["status"] = _status(get("status"))
            items.append(it)
    if not items:
        raise P.PmError("no RAID items found in %s: need a table with columns Description, Owner, "
                        "Impact, Status and so on" % os.path.basename(path))
    used = {it["id"] for it in items if it["id"]}
    for it in items:
        if not it["id"]:
            n = 1
            while "%s%d" % (PREFIX[it["type"]], n) in used:
                n += 1
            it["id"] = "%s%d" % (PREFIX[it["type"]], n)
            used.add(it["id"])
    return {"items": items}, rep


# ---------------------------------------------------------------- commands

def _plan_model(path):
    plan = P.load(path)
    rep = P.check(plan)
    if rep.count("ERR"):
        raise P.PmError("the plan has format errors, run `pm.py plan check %s` first" % path)
    return P.build_model(plan)


def cmd_check(args):
    plan_path = opt(args, "--plan")
    if len(args) != 1:
        raise P.PmError("pm.py raid check raid.json [--plan plan.json]")
    raid = load_raid(args[0])
    return check_raid(raid, _plan_model(plan_path) if plan_path else None).print(args[0])


def cmd_build(args):
    import xlsx_check
    out = opt(args, "-o")
    if len(args) != 1:
        raise P.PmError("pm.py raid build raid.json -o RAID.xlsx")
    path = args[0]
    raid = load_raid(path)
    rep = check_raid(raid)
    if rep.count("ERR"):
        return rep.print(path)
    out = out or os.path.splitext(path)[0] + ".xlsx"
    target, why = P.choose_out(out, MARK + os.path.abspath(path), marker_of, X.pristine)
    if why:
        rep.info("-o", why)
    build(raid, target, path)
    rep.extend(xlsx_check.check(target))
    back, _ = read_xlsx(target)
    want = {it["id"]: _row(it) for it in raid["items"]}
    got = {it["id"]: _row(it) for it in back["items"]}
    if want != got:
        rep.err("", "the built file does not match raid.json: items %s" % ", ".join(
            sorted(k for k in set(want) | set(got) if want.get(k) != got.get(k))[:5]))
    else:
        rep.add("OK", "", "file read back: all %d items match raid.json" % len(want))
    return rep.print(target)


def cmd_import(args):
    out = opt(args, "-o")
    if len(args) != 1:
        raise P.PmError("pm.py raid import RAID.xlsx -o raid.json")
    src = args[0]
    if not os.path.isfile(src):
        raise P.PmError("file %s not found" % src)
    raid, rep = read_xlsx(src)
    raid["source"] = os.path.abspath(src)
    out = out or os.path.join(os.path.dirname(raid["source"]), "raid.json")
    target, why = P.choose_out(out, raid["source"], lambda p: P.split_sha(load_raid(p).get("source"))[0],
                               lambda p: P.split_sha(load_raid(p).get("source"))[1] == P.json_sha(load_raid(p)))
    if why:
        rep.info("-o", why)
    check = check_raid(raid)
    rep.extend(check)
    raid["source"] += P.SHA_SEP + P.json_sha(raid)  # content hash: an edit of the JSON after import shows on the next import
    P.save_json(raid, target)
    if check.count("ERR"):
        rep.info("", "log written, but with errors: fix them in the JSON and run `raid check`")
    return rep.print(target)


def main(args):
    subs = {"check": cmd_check, "build": cmd_build, "import": cmd_import}
    if not args or args[0] not in subs:
        raise P.PmError("raid needs a command: %s" % ", ".join(subs))
    return subs[args[0]](list(args[1:]))
