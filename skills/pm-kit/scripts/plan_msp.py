"""MS Project XML (MSPDI) and GanttProject (.gan): writing a plan and reading it fully into plan.json.

- `write_mspdi(m, out, plan_path)` writes MSPDI: hierarchy, FS links with lag, percents, baseline,
  resources and assignments from `owner`, working calendar. The start of a leaf task is pinned with a
  "start no earlier than" constraint (ConstraintType 4) so MS Project does not move dates on open.
- `read_mspdi(path)` and `read_gan(path)` return (plan, Report). ProjectLibre and others also read MSPDI.
- `verify(m, plan2)` compares the plan read back with the model: tasks, dates, links, owners, baseline.
- `marker_of(path)` is the pm-kit marker from the first comment of the file; `pristine(path)` says the file was not edited
  after writing (the hash of the body is in the same comment).
- Files with `<!DOCTYPE` or `<!ENTITY` are not read: MSPDI and .gan do not use them, and entity expansion can eat memory.
"""
from __future__ import annotations

import datetime
import os
import re
from xml.etree import ElementTree as ET

import plan as P

NS = "http://schemas.microsoft.com/project"
MARK = "pm-kit:plan:"
DAY_MIN = 480  # minutes in an MSPDI working day; link lags are stored in tenths of a minute


def marker_of(path):
    with open(path, encoding="utf-8") as f:
        head = f.read(600)
    m = re.search(r"<!--\s*(pm-kit:plan:.*?)\s*-->", head)
    return P.split_sha(m.group(1))[0] if m else None


def pristine(path):
    with open(path, encoding="utf-8") as f:
        txt = f.read()
    m = re.search(r"<!--\s*(pm-kit:plan:.*?)\s*-->\s*\n", txt)
    return bool(m) and P.split_sha(m.group(1))[1] == P.text_sha(txt[m.end():])


def _parse(path):
    """XML file as a tree; a file with DOCTYPE or ENTITY is rejected before parsing."""
    _, sources = P.pptx_deck()
    try:
        sources.reject_dtd(path)
    except sources.SourceError as e:
        raise P.PmError(str(e))
    return ET.parse(path)


# ---------------------------------------------------------------- writing

def write_mspdi(m, out, plan_path):
    """Writes the model m to the MSPDI file out."""
    ET.register_namespace("", NS)

    def add(parent, tag, text=None):
        e = ET.SubElement(parent, "{%s}%s" % (NS, tag))
        if text is not None:
            e.text = P.xml_clean(str(text))
        return e

    day = lambda d, t="08:00:00": "%sT%s" % (d.isoformat(), t)
    dur = lambda n: "PT%dH0M0S" % (n * 8)
    root = ET.Element("{%s}Project" % NS)
    add(root, "SaveVersion", 14)
    add(root, "Name", os.path.splitext(os.path.basename(out))[0] + ".xml")
    add(root, "Title", m.project)
    add(root, "ScheduleFromStart", 1)
    add(root, "StartDate", day(min(t["start"] for t in m.tasks)))
    add(root, "FinishDate", day(max(t["end"] for t in m.tasks), "17:00:00"))
    add(root, "CalendarUID", 1)
    add(root, "DefaultStartTime", "08:00:00")
    add(root, "DefaultFinishTime", "17:00:00")
    add(root, "MinutesPerDay", DAY_MIN)
    add(root, "MinutesPerWeek", DAY_MIN * 5)
    add(root, "DaysPerMonth", 20)

    cal = add(add(root, "Calendars"), "Calendar")
    add(cal, "UID", 1)
    add(cal, "Name", "Standard")
    add(cal, "IsBaseCalendar", 1)
    wd = add(cal, "WeekDays")
    for dt in range(1, 8):  # DayType 1 is Sunday
        iso = 7 if dt == 1 else dt - 1
        w = add(wd, "WeekDay")
        add(w, "DayType", dt)
        working = iso in m.cal.workdays
        add(w, "DayWorking", int(working))
        if working:
            times = add(w, "WorkingTimes")
            for a, b in (("08:00:00", "12:00:00"), ("13:00:00", "17:00:00")):
                wt = add(times, "WorkingTime")
                add(wt, "FromTime", a)
                add(wt, "ToTime", b)
    if m.cal.holidays:
        ex = add(cal, "Exceptions")
        for h in sorted(m.cal.holidays):
            e = add(ex, "Exception")
            add(e, "EnteredByOccurrences", 0)
            tp = add(e, "TimePeriod")
            add(tp, "FromDate", day(h, "00:00:00"))
            add(tp, "ToDate", day(h, "23:59:00"))
            add(e, "Occurrences", 1)
            add(e, "Name", "Holiday")
            add(e, "Type", 1)
            add(e, "DayWorking", 0)

    uid = {t["id"]: i + 1 for i, t in enumerate(m.tasks)}
    outline, counters = {}, {}
    for t in m.tasks:
        n = counters[t["parent"]] = counters.get(t["parent"], 0) + 1
        outline[t["id"]] = (outline[t["parent"]] + "." if t["parent"] else "") + str(n)
    tasks = add(root, "Tasks")
    for t in m.tasks:
        e = add(tasks, "Task")
        add(e, "UID", uid[t["id"]])
        add(e, "ID", uid[t["id"]])
        add(e, "Name", t["name"])
        add(e, "Type", 0)
        add(e, "IsNull", 0)
        add(e, "WBS", t["id"])  # the source plan id: used when reading back
        add(e, "OutlineNumber", outline[t["id"]])
        add(e, "OutlineLevel", t["level"] + 1)
        add(e, "Priority", 500)
        add(e, "Start", day(t["start"]))
        add(e, "Finish", day(t["end"], "08:00:00" if t["milestone"] else "17:00:00"))
        add(e, "Duration", dur(t["dur"]))
        add(e, "DurationFormat", 7)
        add(e, "Milestone", int(t["milestone"]))
        add(e, "Summary", int(t["summary"]))
        add(e, "PercentComplete", round(t["done"]))
        if not t["summary"]:
            add(e, "ConstraintType", 4)
            add(e, "CalendarUID", -1)
            add(e, "ConstraintDate", day(t["start"]))
        for pid, lag in t["after"]:
            link = add(e, "PredecessorLink")
            add(link, "PredecessorUID", uid[pid])
            add(link, "Type", 1)
            add(link, "CrossProject", 0)
            add(link, "LinkLag", lag * DAY_MIN * 10)
            add(link, "LagFormat", 7)
        if t["base_start"]:
            b = add(e, "Baseline")
            add(b, "Number", 0)
            add(b, "Start", day(t["base_start"]))
            add(b, "Finish", day(t["base_end"], "17:00:00"))
            add(b, "Duration", dur(max(m.cal.count(t["base_start"], t["base_end"]), 0)))

    owners = list(dict.fromkeys(t["owner"] for t in m.tasks if t["owner"]))
    if owners:
        people = m.plan.get("people") if isinstance(m.plan.get("people"), dict) else {}
        res = add(root, "Resources")
        for i, name in enumerate(owners, 1):
            r = add(res, "Resource")
            add(r, "UID", i)
            add(r, "ID", i)
            add(r, "Name", name)
            add(r, "Type", 1)
            add(r, "IsNull", 0)
            cap = (people.get(name) or {}).get("capacity", 1) if isinstance(people.get(name), dict) else 1
            add(r, "MaxUnits", cap)
        asg = add(root, "Assignments")
        for k, t in enumerate((t for t in m.tasks if t["owner"]), 1):
            a = add(asg, "Assignment")
            add(a, "UID", k)
            add(a, "TaskUID", uid[t["id"]])
            add(a, "ResourceUID", owners.index(t["owner"]) + 1)
            add(a, "Units", 1)
    ET.indent(root)
    body = ET.tostring(root, encoding="unicode")
    with open(out, "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<!-- %s%s%s%s -->\n%s\n' % (
            MARK, os.path.abspath(plan_path), P.SHA_SEP, P.text_sha(body), body))


# ---------------------------------------------------------------- reading MSPDI

def _num(v):
    f = float(v)
    return int(f) if f.is_integer() else f


def read_mspdi(path):
    """MSPDI -> (plan, Report). Hierarchy from OutlineLevel, links from PredecessorLink, owner from assignments."""
    rep = P.Report()
    try:
        root = _parse(path).getroot()
    except ET.ParseError as e:
        raise P.PmError("%s cannot be read as XML (%s)" % (os.path.basename(path), e))
    if root.tag.split("}")[-1] != "Project":
        raise P.PmError("%s is not an MS Project file (no Project root)" % os.path.basename(path))
    ns = root.tag[:-len("Project")]
    get = lambda el, name: (el.findtext(ns + name) or "").strip()
    per_day = int(get(root, "MinutesPerDay") or DAY_MIN) * 10

    raw = []
    for el in root.iter(ns + "Task"):
        level = int(get(el, "OutlineLevel") or 1)
        if get(el, "UID") == "0" or level == 0 or not get(el, "Name") or get(el, "IsNull") == "1":
            continue  # UID 0 is the project summary task
        raw.append((el, level))
    # task ids: WBS if set and unique for all, otherwise OutlineNumber, otherwise UID
    ids = {}
    for key in ("WBS", "OutlineNumber", "UID"):
        vals = [get(el, key) for el, _ in raw]
        if all(vals) and len(set(vals)) == len(vals):
            ids = {get(el, "UID"): get(el, key) for el, _ in raw}
            break
    if not ids:
        ids = {get(el, "UID"): str(i + 1) for i, (el, _) in enumerate(raw)}

    owners = _owners(root, ns, get)
    tasks, stack = [], []
    has_kids = set()
    for el, level in raw:
        stack = [s for s in stack if s[0] < level]
        if stack:
            has_kids.add(stack[-1][1])
        stack.append((level, ids[get(el, "UID")]))
    stack = []
    for el, level in raw:
        tid = ids[get(el, "UID")]
        stack = [s for s in stack if s[0] < level]
        t = {"id": tid, "name": get(el, "Name")}
        if stack:
            t["parent"] = stack[-1][1]
        stack.append((level, tid))
        res = owners.get(get(el, "UID"))
        if res:
            t["owner"] = res
        if tid not in has_kids:
            start, fin = get(el, "Start")[:10], get(el, "Finish")[:10]
            ms = get(el, "Milestone") == "1" or (get(el, "Duration").startswith("PT0H") and bool(start))
            if start:
                t["start"] = start
            if ms:
                t["milestone"] = True
            elif fin:
                t["end"] = fin
            pc = get(el, "PercentComplete")
            if pc:
                t["done"] = _num(pc)
            base = next((b for b in el.findall(ns + "Baseline") if get(b, "Start") and get(b, "Number") in ("", "0")), None)
            if base is not None:
                t["baseline"] = {"start": get(base, "Start")[:10], "end": get(base, "Finish")[:10]}
        after = []
        for ln in el.findall(ns + "PredecessorLink"):
            pu = get(ln, "PredecessorUID")
            if pu not in ids:
                rep.warn(tid, "link to unknown task UID %s skipped" % pu)
                continue
            if get(ln, "Type") not in ("", "1"):
                rep.info(tid, "link to %s of type %s taken as finish-to-start" % (ids[pu], {"0": "FF", "2": "SF", "3": "SS"}.get(get(ln, "Type"), "?")))
            lag = round(float(get(ln, "LinkLag") or 0) / per_day)
            after.append({"id": ids[pu], "lag": lag} if lag else ids[pu])
        if after:
            t["after"] = after
        tasks.append(t)
    if not tasks:
        raise P.PmError("no tasks in %s" % os.path.basename(path))
    title = get(root, "Title") or re.sub(r"\.(xml|mpp)$", "", get(root, "Name"), flags=re.I) or \
        os.path.splitext(os.path.basename(path))[0]
    plan = {"project": title, "tasks": tasks, "source": os.path.abspath(path)}
    years = [int(t[k][:4]) for t in tasks for k in ("start", "end") if str(t.get(k, ""))[:4].isdigit()]
    cal = _calendar(root, ns, get, (min(years), max(years)) if years else (datetime.date.today().year,) * 2, rep)
    if cal:
        plan["calendar"] = cal
    people = _people(root, ns, get, {t.get("owner") for t in tasks})
    if people:
        plan["people"] = people
    return plan, rep


def _owners(root, ns, get):
    """Task UID -> names of assigned resources, comma-separated."""
    names = {get(r, "UID"): get(r, "Name") for r in root.iter(ns + "Resource") if get(r, "Name")}
    out = {}
    for a in root.iter(ns + "Assignment"):
        n = names.get(get(a, "ResourceUID"))
        if n and n not in out.setdefault(get(a, "TaskUID"), []):
            out[get(a, "TaskUID")].append(n)
    return {k: ", ".join(v) for k, v in out.items()}


def _people(root, ns, get, used):
    out = {}
    for r in root.iter(ns + "Resource"):
        n = get(r, "Name")
        if n and n in used:
            try:
                out[n] = {"capacity": _num(get(r, "MaxUnits") or 1)}
            except ValueError:
                out[n] = {"capacity": 1}
    return out


def _calendar(root, ns, get, years, rep):
    """Working weekdays and holidays of the project base calendar; None if they are default or missing."""
    cals = list(root.iter(ns + "Calendar"))
    uid = get(root, "CalendarUID")
    cal = next((c for c in cals if get(c, "UID") == uid), None) or next((c for c in cals if get(c, "IsBaseCalendar") == "1"), None)
    if cal is None:
        return None
    days = {}
    holidays = set()
    for w in cal.iter(ns + "WeekDay"):
        dt = get(w, "DayType")
        working = get(w, "DayWorking") != "0"
        if dt in "1234567" and dt:
            days[7 if dt == "1" else int(dt) - 1] = working
        elif dt == "0" and not working:
            holidays |= _period(w, ns, get, years, rep)
    for e in cal.iter(ns + "Exception"):
        if get(e, "DayWorking") == "0":
            holidays |= _period(e, ns, get, years, rep)
    workdays = sorted(d for d, ok in days.items() if ok) or list(P.DEFAULT_WORKDAYS)
    keep = sorted(h for h in holidays if h.isoweekday() in workdays)  # a holiday on a day off changes nothing
    if tuple(workdays) == P.DEFAULT_WORKDAYS and not keep:
        return None
    return {"workdays": workdays, "holidays": [h.isoformat() for h in keep]}


def _period(el, ns, get, years, rep):
    """Dates of a calendar exception. One-off: FromDate..ToDate; yearly (Type 6-8): by the plan years; other recurring ones are skipped."""
    tp = el.find(ns + "TimePeriod")
    if tp is None:
        return set()
    try:
        a, b = datetime.date.fromisoformat(get(tp, "FromDate")[:10]), datetime.date.fromisoformat(get(tp, "ToDate")[:10])
    except ValueError:
        return set()
    if b < a:
        return set()
    span = lambda x: {x + datetime.timedelta(days=i) for i in range(min((b - a).days + 1, 366))}
    typ, occ = get(el, "Type"), get(el, "Occurrences")
    if typ in ("6", "7", "8"):
        out = set()
        for y in range(max(a.year, years[0]), years[1] + 1):
            try:
                out |= span(a.replace(year=y))
            except ValueError:  # 29 February in a non-leap year
                pass
        return out
    if typ not in ("", "1") or occ not in ("", "0", "1"):
        rep.warn("calendar", "exception \"%s\" (from %s) is recurring (Type %s, Occurrences %s): skipped, "
                             "check the holidays by hand" % (get(el, "Name"), a.isoformat(), typ or "-", occ or "-"))
        return set()
    return span(a)


# ---------------------------------------------------------------- reading .gan

def read_gan(path):
    """GanttProject (.gan) -> (plan, Report). A duration in days becomes an end date by the working calendar."""
    rep = P.Report()
    try:
        root = _parse(path).getroot()
    except ET.ParseError as e:
        raise P.PmError("%s cannot be read as a GanttProject plan (%s)" % (os.path.basename(path), e))
    cal = P.Calendar()
    tasks, after = [], {}
    names = {r.get("id"): r.get("name") for r in root.iter("resource")}
    owner = {}
    for a in root.iter("allocation"):
        n = names.get(a.get("resource-id"))
        if n and n not in owner.setdefault(a.get("task-id"), []):
            owner[a.get("task-id")].append(n)

    def walk(el, parent):
        for x in el.findall("task"):
            tid = x.get("id")
            kids = x.findall("task")
            for d in x.findall("depend"):  # GanttProject stores the link on the predecessor task, id is the successor
                if d.get("type") not in (None, "2"):
                    rep.info(d.get("id"), "link to %s of type %s taken as finish-to-start" % (tid, d.get("type")))
                lag = int(d.get("difference") or 0)
                after.setdefault(d.get("id"), []).append({"id": tid, "lag": lag} if lag else tid)
            t = {"id": tid, "name": (x.get("name") or "").strip()}
            if parent:
                t["parent"] = parent
            if owner.get(tid):
                t["owner"] = ", ".join(owner[tid])
            if not kids:
                try:
                    start = datetime.date.fromisoformat(x.get("start", "")[:10])
                except ValueError:
                    start = None
                n = int(float(x.get("duration") or 0))
                if start:
                    t["start"] = start.isoformat()
                    if x.get("meeting") == "true" or n <= 0:
                        t["milestone"] = True
                    else:
                        t["end"] = cal.add(start, n - 1).isoformat()
                t["done"] = _num(x.get("complete") or 0)
            tasks.append(t)
            walk(x, tid)

    walk(root.find("tasks") if root.find("tasks") is not None else root, None)
    for t in tasks:
        if t["id"] in after:
            t["after"] = [a for a in after[t["id"]]]
    if not tasks:
        raise P.PmError("no tasks in %s" % os.path.basename(path))
    return {"project": root.get("name") or os.path.splitext(os.path.basename(path))[0], "tasks": tasks,
            "source": os.path.abspath(path)}, rep


# ---------------------------------------------------------------- verification

def verify(m, plan2):
    """Compares the model m with the plan read back from the file: differences are ERR."""
    rep = P.Report()
    try:
        m2 = P.build_model(plan2, m.today)
    except P.PmError as e:
        rep.err("read-back", str(e))
        return rep
    a, b = {t["id"] for t in m.tasks}, {t["id"] for t in m2.tasks}
    if a != b:
        rep.err("read-back", "task set differs: missing %s, extra %s" % (sorted(a - b), sorted(b - a)))
        return rep
    for t in m.tasks:
        u = m2.by_id[t["id"]]
        for k in ("name", "parent", "owner", "start", "end", "base_start", "base_end"):
            if t[k] != u[k]:
                rep.err(t["id"], "after read-back %s: was %s, now %s" % (k, t[k], u[k]))
        if round(t["done"]) != round(u["done"]):
            rep.err(t["id"], "after read-back done: was %s, now %s" % (t["done"], u["done"]))
        if sorted(t["after"]) != sorted(u["after"]):
            rep.err(t["id"], "after read-back links: was %s, now %s" % (t["after"], u["after"]))
    work = lambda c: {h for h in c.holidays if h.isoweekday() in c.workdays}  # a holiday on a day off changes nothing
    if (m.cal.workdays, work(m.cal)) != (m2.cal.workdays, work(m2.cal)):
        rep.err("calendar", "working calendar changed after read-back")
    return rep
