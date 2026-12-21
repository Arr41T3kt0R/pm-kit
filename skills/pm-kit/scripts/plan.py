"""Project plan model: loading and checking plan.json, working calendar, summary task rollup,
calculated status, critical path, file versions.

The module prints nothing: checks return a `Report`, user errors raise `PmError`.
It is used by plan_xlsx, plan_msp, xlsx_check and the review, status, note commands.

Typical use:
    plan = load("plan.json")
    rep = check(plan)               # Report; the plan is usable when rep.count("ERR") == 0
    m = build_model(plan)           # Model: m.tasks (tree in order), m.by_id, m.cal, m.today
    cp = critical_path(m)           # slack and critical tasks
"""
from __future__ import annotations

import datetime
import hashlib
import json
import os
import re
import sys
import unicodedata

HERE = os.path.dirname(os.path.abspath(__file__))
ONE = datetime.timedelta(days=1)
STATUSES = ("done", "work", "plan", "late", "risk", "ok")
DEFAULT_WORKDAYS = (1, 2, 3, 4, 5)
STATUS_LABELS = {
    "ru": {"done": "Выполнено", "work": "В работе", "plan": "В плане", "late": "Просрочено",
           "risk": "Риск", "ok": "По плану"},
    "en": {"done": "Done", "work": "In progress", "plan": "Planned", "late": "Late",
           "risk": "At risk", "ok": "On track"},
}
SHOW_LABELS = {
    "ru": {"head": ["ID", "Задача", "Исполнитель", "Начало", "Конец", "Готово", "Статус", "Сдвиг", "Запас"],
           "title": "Проект: %s. Сегодня: %s%s. Задач: %d (суммарных %d, вех %d). Готово: %d%%.",
           "clock": " (по часам)", "none": "нет",
           "crit": "Критический путь (цепочка до конца проекта): %s. Конец проекта %s, %d р. дн."},
    "en": {"head": ["ID", "Task", "Owner", "Start", "End", "Done", "Status", "Shift", "Slack"],
           "title": "Project: %s. Today: %s%s. Tasks: %d (summary %d, milestones %d). Done: %d%%.",
           "clock": " (system clock)", "none": "none",
           "crit": "Critical path (the chain to the project end): %s. Project ends %s, %d wd."},
}
VERSION_RE = re.compile(r"^(.*?)[ _-]v(\d+)$", re.I)


class PmError(Exception):
    """An error shown to the user as is (file not found, sibling skill missing, etc.)."""


# ---------------------------------------------------------------- report

class Report:
    """Lines `LEVEL address: message` and a result line, as in deck.py."""

    def __init__(self):
        self.items = []

    def add(self, level, addr, msg):
        self.items.append((level, addr, msg))

    def err(self, addr, msg):
        self.add("ERR", addr, msg)

    def warn(self, addr, msg):
        self.add("WARN", addr, msg)

    def info(self, addr, msg):
        self.add("INFO", addr, msg)

    def extend(self, other):
        self.items.extend(other.items)

    def count(self, level):
        return sum(1 for i in self.items if i[0] == level)

    def lines(self):
        return [("%-4s %s: %s" % (lv, a, m)) if a else ("%-4s %s" % (lv, m)) for lv, a, m in self.items]

    def print(self, file):
        """Prints the lines and the result; returns the exit code (1 if any ERR)."""
        if not self.items:
            print("OK   no issues")
        for line in self.lines():
            print(line)
        print("Result: errors %d, warnings %d. File: %s" % (self.count("ERR"), self.count("WARN"), file))
        return 1 if self.count("ERR") else 0


# ---------------------------------------------------------------- files and versions

def helpers():
    """The util (JSON, CSV, encoding, self-installing packages) and sources (links, project plans) modules.

    They are in this scripts folder when the skill is installed alone, or in the sibling pptx-deck skill in the whole set.
    """
    for path in (HERE, os.path.normpath(os.path.join(HERE, "..", "..", "pptx-deck", "scripts"))):
        if os.path.isfile(os.path.join(path, "util.py")):
            if path not in sys.path:
                sys.path.insert(0, path)
            import sources
            import util
            return util, sources
    raise PmError("the pptx-deck skill is not next to this one, install the whole pm-kit set")


def load(path):
    """plan.json as a dict; read errors become PmError."""
    if not os.path.isfile(path):
        raise PmError("plan file not found: %s" % path)
    util, _ = helpers()
    try:
        plan = util.read_json(path)
    except json.JSONDecodeError as e:
        raise PmError("%s: cannot parse JSON: line %d, column %d: %s" % (path, e.lineno, e.colno, e.msg))
    if not isinstance(plan, dict):
        raise PmError("the plan must be an object {\"tasks\": [...]}, the file has %s" % type(plan).__name__)
    return plan


def save_json(plan, path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(plan, f, ensure_ascii=False, indent=2)
        f.write("\n")


def next_version(path):
    """Path of the next version in the same folder (Plan.xlsx -> Plan_v2.xlsx), like edit.next_version in pptx-util."""
    folder, name = os.path.split(os.path.abspath(path))
    stem, ext = os.path.splitext(name)
    m = VERSION_RE.match(stem)
    root, cur = (m.group(1), int(m.group(2))) if m else (stem, 1)
    # macOS returns names in NFD, the command line gives NFC; macOS and Windows ignore case
    norm = lambda t: unicodedata.normalize("NFC", t).casefold()
    top = cur
    for f in os.listdir(folder):
        fs, fe = os.path.splitext(f)
        mm = VERSION_RE.match(fs)
        if mm and norm(fe) == norm(ext) and norm(mm.group(1)) == norm(root):
            top = max(top, int(mm.group(2)))
    n = top + 1
    while os.path.exists(os.path.join(folder, "%s_v%d%s" % (root, n, ext))):
        n += 1
    return os.path.join(folder, "%s_v%d%s" % (root, n, ext))


SHA_SEP = " | sha:"
# control characters XML 1.0 forbids (all below 0x20 except \t \n \r) and the noncharacters U+FFFE, U+FFFF
_XML_FORBIDDEN = dict.fromkeys([*range(0x09), 0x0B, 0x0C, *range(0x0E, 0x20), 0xFFFE, 0xFFFF])


def xml_clean(s):
    """Text without control characters that XML 1.0 forbids (except \\t \\n \\r): otherwise Word and MS Project cannot open the file."""
    return s.translate(_XML_FORBIDDEN)


def text_sha(s):
    """Hash of a text ignoring \\r and trailing whitespace: an editor may change line endings or add a blank line."""
    return hashlib.sha1(s.replace("\r\n", "\n").rstrip().encode("utf-8")).hexdigest()[:12]


def json_sha(obj):
    """Hash of the JSON content without the `source` key (it holds the hash itself)."""
    body = {k: v for k, v in obj.items() if k != "source"} if isinstance(obj, dict) else obj
    return text_sha(json.dumps(body, ensure_ascii=False, sort_keys=True))


def split_sha(s):
    """"marker | sha:hash" -> (marker, hash or None)."""
    head, sep, tail = (s or "").partition(SHA_SEP)
    return head, (tail.strip() or None) if sep else None


def md_stamp(body, marker):
    """Text of an md file with the marker line at the end: marker and the hash of the text above it."""
    body = body.rstrip("\n")
    return "%s\n\n<!-- %s%s%s -->\n" % (body, marker, SHA_SEP, text_sha(body))


def md_pristine(path):
    """The md file was written by md_stamp and has not been edited since."""
    with open(path, encoding="utf-8") as f:
        txt = f.read()
    m = re.search(r"\n*<!--\s*(pm-kit:[^>]*?)\s*-->\s*$", txt)
    return bool(m) and split_sha(m.group(1))[1] == text_sha(txt[:m.start()])


def choose_out(out, marker, marker_of, pristine_of=None):
    """Where to write the result: our earlier build from the same JSON is overwritten, a foreign or edited file is left alone.

    marker_of(path) reads the marker from a file; pristine_of(path) is True if the file was not edited after the build
    (without it edits are not checked). Returns (path, explanation or None).
    """
    if not os.path.exists(out):
        return out, None

    def mine(p):
        try:
            return marker_of(p) == marker
        except Exception:
            return False

    def clean(p):
        try:
            return pristine_of is None or bool(pristine_of(p))
        except Exception:
            return False
    own = mine(out)
    if own and clean(out):
        return out, None
    new = next_version(out)
    # rebuild after the file moved us to _vN: write to our own version instead of making new ones
    folder, name = os.path.split(os.path.abspath(out))
    stem, ext = os.path.splitext(name)
    top = int(os.path.splitext(os.path.basename(new))[0].rsplit("_v", 1)[1])
    for n in range(top - 1, 1, -1):
        cand = os.path.join(folder, "%s_v%d%s" % (stem, n, ext))
        if os.path.exists(cand) and mine(cand) and clean(cand):
            return cand, ("file %s was edited after the build, result updated in %s" if own else
                          "file %s was not built from this JSON, result updated in %s") % (out, cand)
    if own:
        return new, "file %s was edited after the build; new version next to it: %s" % (out, new)
    return new, "file %s already exists and was not built from this JSON; not overwriting, result saved as %s" % (out, new)


# ---------------------------------------------------------------- dates and calendar

def parse_date(v):
    """ISO date `YYYY-MM-DD` from a string (or date/datetime); otherwise ValueError."""
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v.strip()):
        return datetime.date.fromisoformat(v.strip())
    raise ValueError(v)


def iso(d):
    return d.isoformat() if d else None


class Calendar:
    """Working weekdays (1 = Mon ... 7 = Sun) and holidays; counting works like NETWORKDAYS in Excel."""

    def __init__(self, workdays=DEFAULT_WORKDAYS, holidays=()):
        self.workdays = set(workdays) or set(DEFAULT_WORKDAYS)
        self.holidays = set(holidays)

    @classmethod
    def from_plan(cls, plan):
        """Calendar of the plan; unparsable fields are skipped (check reports them)."""
        cal = plan.get("calendar") if isinstance(plan.get("calendar"), dict) else {}
        wd = cal.get("workdays")
        wd = [x for x in wd if isinstance(x, int) and 1 <= x <= 7] if isinstance(wd, list) else []
        hol = []
        for h in cal.get("holidays") or []:
            try:
                hol.append(parse_date(h))
            except ValueError:
                pass
        return cls(wd or DEFAULT_WORKDAYS, hol)

    def is_work(self, d):
        return d.isoweekday() in self.workdays and d not in self.holidays

    def next_work(self, d):
        while not self.is_work(d):
            d += ONE
        return d

    def add(self, d, n):
        """Date n working days after d (n >= 0); a non-working d counts from the nearest working day."""
        d = self.next_work(d)
        for _ in range(n):
            d = self.next_work(d + ONE)
        return d

    def count(self, a, b):
        """Working days from a to b inclusive; negative when b < a (like NETWORKDAYS)."""
        if b < a:
            return -self.count(b, a)
        n, d = 0, a
        while d <= b:
            n += self.is_work(d)
            d += ONE
        return n

    def shift(self, base, d):
        """By how many working days d is later than base (negative: earlier).

        Counts working days after base, so a base date on a weekend does not give a shift of -1.
        """
        if d == base:
            return 0
        return self.count(base + ONE, d) if d > base else -self.count(d + ONE, base)

    def index(self, base, d, floor=False):
        """Working-day number of d from base (0 = first working day). A non-working d maps to the next working day, with floor to the previous one."""
        n = self.count(base, d - ONE) if d > base else 0
        if floor and not self.is_work(d):
            n -= 1
        return n

    def date_at(self, base, i):
        d, k = base, -1
        while True:
            if self.is_work(d):
                k += 1
                if k >= i:
                    return d
            d += ONE


def lang(plan):
    """Label language from the plan text: Cyrillic in names means ru, otherwise en."""
    text = str(plan.get("project", "")) + " ".join(str(t.get("name", "")) for t in plan.get("tasks", [])
                                                   if isinstance(t, dict))
    return "ru" if re.search("[А-Яа-яЁё]", text) else "en"


def after_list(task):
    """Task links as [(id, lag)]: an `after` item is a string or {"id": .., "lag": ..}."""
    out = []
    for a in task.get("after") or []:
        if isinstance(a, dict):
            out.append((str(a.get("id")), a.get("lag") or 0))
        else:
            out.append((str(a), 0))
    return out


# ---------------------------------------------------------------- format check

def check(plan):
    """Format checks of plan.json (section "Project plan" in DESIGN.md). Returns a Report."""
    r = Report()
    if not isinstance(plan, dict):
        r.err("", "the plan must be an object {\"tasks\": [...]}")
        return r
    tasks = plan.get("tasks")
    if not isinstance(tasks, list) or not tasks:
        r.err("tasks", "a non-empty task list is required")
        return r
    if "today" in plan:
        try:
            parse_date(plan["today"])
        except ValueError:
            r.err("today", "date \"%s\" cannot be parsed, use YYYY-MM-DD" % plan["today"])
    cal = plan.get("calendar")
    if cal is not None:
        if not isinstance(cal, dict):
            r.err("calendar", "calendar is an object {\"workdays\": [...], \"holidays\": [...]}")
        else:
            wd = cal.get("workdays", list(DEFAULT_WORKDAYS))
            if not (isinstance(wd, list) and wd and all(isinstance(x, int) and 1 <= x <= 7 for x in wd)):
                r.err("calendar.workdays", "a non-empty list of numbers 1-7 is required (1 = Monday)")
            for i, h in enumerate(cal.get("holidays") or []):
                try:
                    parse_date(h)
                except ValueError:
                    r.err("calendar.holidays[%d]" % i, "date \"%s\" cannot be parsed, use YYYY-MM-DD" % h)

    ids, valid = {}, []
    for i, t in enumerate(tasks):
        a = "tasks[%d]" % i
        if not isinstance(t, dict):
            r.err(a, "a task must be an object")
            continue
        tid = str(t.get("id", "")).strip()
        if not tid:
            r.err(a + ".id", "the task has no id")
            continue
        if tid in ids:
            r.err(a + ".id", "id \"%s\" already exists in tasks[%d]" % (tid, ids[tid]))
            continue
        ids[tid] = i
        valid.append((i, tid, t))

    parent_of = {}
    for i, tid, t in valid:
        p = t.get("parent")
        if p not in (None, ""):
            parent_of[tid] = str(p)
    children = {}
    for tid, p in parent_of.items():
        children.setdefault(p, []).append(tid)

    for i, tid, t in valid:
        a = "tasks[%d]" % i
        if not isinstance(t.get("name"), str) or not t["name"].strip():
            r.err(a + ".name", "task %s has no name" % tid)
        if tid in parent_of:
            if parent_of[tid] == tid:
                r.err(a + ".parent", "a task cannot be its own parent")
            elif parent_of[tid] not in ids:
                r.err(a + ".parent", "parent \"%s\" not found among the tasks" % parent_of[tid])
        if t.get("after") is not None and not isinstance(t["after"], list):
            r.err(a + ".after", "after is a list of predecessor ids")
        else:
            for j, (pid, lag) in enumerate(after_list(t)):
                if pid not in ids:
                    r.err("%s.after[%d]" % (a, j), "predecessor \"%s\" not found among the tasks" % pid)
                elif pid == tid:
                    r.err("%s.after[%d]" % (a, j), "a task cannot follow itself")
                if not isinstance(lag, int) or isinstance(lag, bool):
                    r.err("%s.after[%d].lag" % (a, j), "lag is an integer number of working days")
        done = t.get("done")
        if done is not None and (isinstance(done, bool) or not isinstance(done, (int, float)) or not 0 <= done <= 100):
            r.err(a + ".done", "done is a number from 0 to 100, not \"%s\"" % done)
        if t.get("status") is not None and t["status"] not in STATUSES:
            r.err(a + ".status", "status \"%s\" is unknown; allowed: %s" % (t["status"], ", ".join(STATUSES)))
        dates = {}
        for k in ("start", "end"):
            if t.get(k) not in (None, ""):
                try:
                    dates[k] = parse_date(t[k])
                except ValueError:
                    r.err("%s.%s" % (a, k), "date \"%s\" cannot be parsed, use YYYY-MM-DD" % t[k])
        if len(dates) == 2 and dates["start"] > dates["end"] and not t.get("milestone"):
            r.err(a + ".end", "end %s is before start %s" % (t["end"], t["start"]))
        b = t.get("baseline")
        if b is not None:
            if not isinstance(b, dict):
                r.err(a + ".baseline", "baseline is an object {\"start\": .., \"end\": ..}")
            else:
                bd = {}
                for k in ("start", "end"):
                    try:
                        bd[k] = parse_date(b.get(k))
                    except ValueError:
                        r.err("%s.baseline.%s" % (a, k), "a date YYYY-MM-DD is required, not \"%s\"" % b.get(k))
                if len(bd) == 2 and bd["start"] > bd["end"]:
                    r.err(a + ".baseline.end", "baseline end is before baseline start")
        if tid in children:
            if dates:
                r.info(a, "summary task %s: dates are taken from the subtasks, dates set by hand are ignored" % tid)
        elif t.get("milestone"):
            if "start" not in dates:
                r.err(a + ".start", "milestone %s has no start date" % tid)
            elif t.get("end") not in (None, "") and dates.get("end") != dates["start"]:
                r.info(a + ".end", "a milestone ends when it starts, the given end is ignored")
        elif len(dates) < 2:
            r.err(a, "task %s has no start and end dates and is not a milestone" % tid)

    # cycles by parent and by after: one walk with "in path" and "done" marks
    def find_cycles(edges, label):
        state = {}
        for start in edges:
            if start in state:
                continue
            stack = [(start, iter(edges.get(start, ())))]
            state[start] = 1
            path = [start]
            while stack:
                node, it = stack[-1]
                nxt = next(it, None)
                if nxt is None:
                    state[node] = 2
                    stack.pop()
                    path.pop()
                elif state.get(nxt) == 1:
                    cyc = path[path.index(nxt):] + [nxt]
                    r.err("tasks[%d].%s" % (ids[nxt], label), "cycle: %s" % " → ".join(cyc))
                elif nxt not in state and nxt in edges:
                    state[nxt] = 1
                    path.append(nxt)
                    stack.append((nxt, iter(edges.get(nxt, ()))))
    find_cycles({k: [v] for k, v in parent_of.items() if v in ids and v != k}, "parent")
    find_cycles({tid: [p for p, _ in after_list(t) if p in ids and p != tid] for _, tid, t in valid
                 if isinstance(t.get("after"), list)}, "after")
    return r


# ---------------------------------------------------------------- plan model

def calc_status(done, start, end, today):
    """Calculated status: done at 100, late if the end has passed, work if started, otherwise plan."""
    if done >= 100:
        return "done"
    if end < today:
        return "late"
    if done > 0 or start <= today:
        return "work"
    return "plan"


class Model:
    """Plan with calculations. tasks are dicts in tree order; fields:
    id, name, parent, owner, level, children, leaves (leaf ids), summary, milestone, start, end, dur,
    done, status, status_set, after [(id, lag)], base_start, base_end, raw (source task)."""

    def __init__(self, plan, today):
        self.plan = plan
        self.project = plan.get("project") or "Project"
        self.today = today
        self.today_given = "today" in plan
        self.cal = Calendar.from_plan(plan)
        self.lang = lang(plan)
        self.tasks = []
        self.by_id = {}
        self.report = Report()

    def shift(self, t):
        """Shift of the task end against the baseline, working days; None without a baseline."""
        if t["base_end"] is None:
            return None
        return self.cal.shift(t["base_end"], t["end"])

    def label(self, status):
        return STATUS_LABELS[self.lang][status]


def build_model(plan, today=None):
    """Plan calculation: tree, dates and percent of summary tasks, statuses. Raises PmError if check found an ERR."""
    rep = check(plan)
    if rep.count("ERR"):
        first = next(line for (lv, _, _), line in zip(rep.items, rep.lines()) if lv == "ERR")
        raise PmError("the plan has format errors, run `pm.py plan check` first. First one: " + first)
    if today is None:
        today = parse_date(plan["today"]) if "today" in plan else datetime.date.today()
    m = Model(plan, today)
    m.report = rep
    raw = {str(t["id"]).strip(): t for t in plan["tasks"]}
    kids = {}
    for t in plan["tasks"]:
        p = t.get("parent")
        if p not in (None, ""):
            kids.setdefault(str(p), []).append(str(t["id"]).strip())
    roots = [str(t["id"]).strip() for t in plan["tasks"] if t.get("parent") in (None, "")]

    def visit(tid, level):
        t = raw[tid]
        v = {"id": tid, "name": t["name"], "parent": str(t["parent"]) if t.get("parent") not in (None, "") else None,
             "owner": t.get("owner") or "", "level": level, "children": kids.get(tid, []), "leaves": [],
             "summary": tid in kids, "milestone": bool(t.get("milestone")) and tid not in kids,
             "start": None, "end": None, "dur": 0, "done": 0.0, "status_set": t.get("status"),
             "after": after_list(t), "base_start": None, "base_end": None, "raw": t}
        if t.get("baseline"):
            v["base_start"], v["base_end"] = parse_date(t["baseline"]["start"]), parse_date(t["baseline"]["end"])
        m.tasks.append(v)
        m.by_id[tid] = v
        for c in v["children"]:
            visit(c, level + 1)
        if v["summary"]:
            ch = [m.by_id[c] for c in v["children"]]
            v["start"] = min(c["start"] for c in ch)
            v["end"] = max(c["end"] for c in ch)
            v["leaves"] = [x for c in ch for x in (c["leaves"] if c["summary"] else [c["id"]])]
            lv = [m.by_id[i] for i in v["leaves"]]  # weight is the duration of leaves, like done_pct in status.py
            w = sum(x["dur"] for x in lv)
            v["done"] = (sum(x["dur"] * x["done"] for x in lv) / w) if w else sum(c["done"] for c in ch) / len(ch)
            # a summary task has baseline dates only if all its subtasks have them (otherwise the shift would be false)
            if all(c["base_start"] for c in ch):
                v["base_start"], v["base_end"] = min(c["base_start"] for c in ch), max(c["base_end"] for c in ch)
        else:
            v["start"] = parse_date(t["start"])
            v["end"] = v["start"] if v["milestone"] else parse_date(t["end"])
            v["done"] = float(t.get("done") or 0)
        v["dur"] = 0 if v["milestone"] else max(m.cal.count(v["start"], v["end"]), 0)
        v["status"] = v["status_set"] or calc_status(v["done"], v["start"], v["end"], today)

    for rid in roots:
        visit(rid, 0)
    return m


# ---------------------------------------------------------------- critical path

def _fin(es, dur, i):
    """Last working day of a task by index; for a milestone, its own day."""
    return es[i] + max(dur[i], 1) - 1


def _gap(dur, i, j):
    """Days between the end of i and the start of j: 1, and 0 for a milestone j, which stands on the end day of i (as LINK_VIOLATION in review.py)."""
    return 0 if dur[j] == 0 else 1


def critical_path(m):
    """Early and late dates from `after` links and durations in working days.

    Returns {"rows": {id: {es, ef, ls, lf (dates), slack (working days), critical}}, "order": [ids of the driving chain to the project end],
    "end": date of the last task, "days": project length in working days}. The planned start of a task is the lower bound
    of its early start. Summary tasks do not take part: a link to a summary task applies to all its leaves.
    """
    leaves = [t for t in m.tasks if not t["summary"]]
    cal = m.cal
    base = min(t["start"] for t in leaves)
    s0, dur = {}, {}
    for t in leaves:
        s0[t["id"]] = cal.index(base, t["start"])
        # a milestone takes no time: it stands on its date and does not push the successor by an extra day
        dur[t["id"]] = 0 if t["milestone"] else max(cal.index(base, t["end"], floor=True) - s0[t["id"]] + 1, 1)
    preds = {}
    for t in leaves:
        lst, node = [], t
        while node:  # links of the task itself and of all its parents
            for pid, lag in node["after"]:
                p = m.by_id[pid]
                for x in (p["leaves"] if p["summary"] else [pid]):
                    if x != t["id"]:
                        lst.append((x, lag))
            node = m.by_id.get(node["parent"])
        preds[t["id"]] = lst
    succ = {i: [] for i in preds}
    indeg = {i: 0 for i in preds}
    for i, ps in preds.items():
        for p, lag in ps:
            succ[p].append((i, lag))
            indeg[i] += 1
    queue = [i for i in preds if indeg[i] == 0]
    order, es = [], dict(s0)
    while queue:
        i = queue.pop()
        order.append(i)
        for j, lag in succ[i]:
            es[j] = max(es[j], _fin(es, dur, i) + _gap(dur, i, j) + lag)
            indeg[j] -= 1
            if indeg[j] == 0:
                queue.append(j)
    ef = {i: _fin(es, dur, i) for i in es}
    end = max(ef.values())
    lf, ls = {}, {}
    for i in reversed(order):
        lf[i] = min([ls[j] - _gap(dur, i, j) - lag for j, lag in succ[i] if j in ls] or [end])
        ls[i] = lf[i] - max(dur[i], 1) + 1
    for i in es:  # tasks in a cycle (check rejects them) got no late dates
        lf.setdefault(i, end)
        ls.setdefault(i, end - max(dur[i], 1) + 1)
    rows = {}
    for t in leaves:
        i = t["id"]
        rows[i] = {"es": cal.date_at(base, es[i]), "ef": cal.date_at(base, ef[i]), "ls": cal.date_at(base, ls[i]),
                   "lf": cal.date_at(base, lf[i]), "slack": ls[i] - es[i], "critical": ls[i] - es[i] <= 0}
    # путь — ведущая цепочка от последней задачи назад: у каждого шага тот предшественник, что держит раннее начало.
    # Только задачи с нулевым запасом дают пустой путь, когда вехи стоят в плановых датах с зазором.
    i = max(es, key=lambda x: (ef[x], es[x], x))
    crit = [i]
    while preds[i]:
        i = max(preds[i], key=lambda p: (_fin(es, dur, p[0]) + _gap(dur, p[0], i) + p[1], es[p[0]]))[0]
        if i in crit:
            break
        crit.append(i)
    crit.reverse()
    return {"rows": rows, "order": crit, "end": cal.date_at(base, end), "days": end + 1}


# ---------------------------------------------------------------- text preview

def show(m):
    """Plan as text: task tree, dates, owners, status, critical path."""
    cp = critical_path(m)
    ln = lambda d: d.isoformat() if d else ""
    L = SHOW_LABELS[m.lang]
    head = L["head"]
    rows = []
    for t in m.tasks:
        sh = m.shift(t)
        slack = cp["rows"].get(t["id"], {}).get("slack")
        rows.append([t["id"], "  " * t["level"] + ("◆ " if t["milestone"] else "") + t["name"], t["owner"],
                     ln(t["start"]), ln(t["end"]), "%d%%" % round(t["done"]), m.label(t["status"]),
                     "" if sh is None else "%+d" % sh if sh else "0", "" if slack is None else str(slack)])
    widths = [max(len(r[i]) for r in rows + [head]) for i in range(len(head))]
    fmt = lambda r: "  ".join(c.ljust(w) for c, w in zip(r, widths)).rstrip()
    total = sum(t["dur"] * t["done"] for t in m.tasks if not t["summary"])
    weight = sum(t["dur"] for t in m.tasks if not t["summary"])
    out = [L["title"] % (
        m.project, m.today.isoformat(), "" if m.today_given else L["clock"], len(m.tasks),
        sum(t["summary"] for t in m.tasks), sum(t["milestone"] for t in m.tasks),
        round(total / weight) if weight else 0), "", fmt(head)]
    out += [fmt(r) for r in rows]
    names = " → ".join(cp["order"])
    out += ["", L["crit"] % (names or L["none"], cp["end"].isoformat(), cp["days"])]
    return "\n".join(out)
