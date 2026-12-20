"""Plan review: links, owners, dates, workload, critical path; a report and mechanical fixes.

  pm.py review plan.json [--raid raid.json] [-o Review.md] [--json] [--fix] [--max-days N]

review(plan, raid, max_days) returns the findings as a list of dicts for other modules.
"""
from __future__ import annotations

import json
import os

import plan as P
import raid as R

ORDER = {"ERR": 0, "WARN": 1, "INFO": 2}
TITLES = {"ERR": "Errors", "WARN": "Warnings", "INFO": "For your information"}
CONTENT = "## Content notes"
PLACEHOLDER = ("_The agent fills in this section after reading the plan: phases, approvals, buffer before milestones, "
               "dependence on people, measures for high risks._")


def _chain(m, t):
    """A task and all its parents: parent links apply to nested tasks."""
    while t:
        yield t
        t = m.by_id.get(t["parent"])


def review(plan, raid=None, max_days=20):
    """Returns (items, m, cp): findings {level, code, addr, task, label, msg, fix}, the plan model and the critical path.

    On format errors m and cp are None: nothing more to compute.
    """
    items = []
    pos = {str(t.get("id", "")).strip(): i for i, t in enumerate(plan.get("tasks") or []) if isinstance(t, dict)}

    def add(level, code, addr, task, label, msg, fix):
        items.append({"level": level, "code": code, "addr": addr, "task": task, "label": label, "msg": msg, "fix": fix})

    rep = P.check(plan)
    for lv, a, msg in rep.items:
        add(lv, "FORMAT", a, None, "", msg, "fix the plan format; other checks do not run while it has errors"
            if lv == "ERR" else "")
    if rep.count("ERR"):
        return items, None, None
    m = P.build_model(plan)
    cp = P.critical_path(m)
    cal, today = m.cal, m.today
    leaves = [t for t in m.tasks if not t["summary"]]
    work = [t for t in leaves if not t["milestone"]]

    def at(t, field=""):
        return "tasks[%d]%s" % (pos[t["id"]], field)

    def task(level, code, t, msg, fix, field=""):
        add(level, code, at(t, field), t["id"], "%s \"%s\"" % (t["id"], t["name"]), msg, fix)

    for t in work:
        if not t["owner"]:
            task("WARN", "NO_OWNER", t, "no owner", "assign an owner", ".owner")
        if t["dur"] > max_days:
            task("WARN", "LONG", t, "lasts %d workdays (limit %d)" % (t["dur"], max_days),
                 "split into phases of 1-3 weeks, each with a checkable result")

    targets = {pid for t in m.tasks for pid, _ in t["after"]}
    lo, hi = min(t["start"] for t in leaves), max(t["end"] for t in leaves)
    for t in work:
        has_in = any(x["after"] for x in _chain(m, t))
        has_out = any(x["id"] in targets for x in _chain(m, t))
        if not (has_in or has_out) and t["start"] != lo and t["end"] != hi:
            task("WARN", "NO_LINKS", t, "no links before or after",
                 "say what the task starts after and what waits for its result")
    for t in leaves:
        if t["milestone"] and not any(x["after"] for x in _chain(m, t)):
            task("WARN", "MILESTONE_NO_INPUT", t, "nothing leads to the milestone", "link the milestone to the tasks whose result it marks", ".after")

    base = lo
    for t in leaves:
        for node in _chain(m, t):
            for pid, lag in node["after"]:
                p = m.by_id[pid]
                x = max((m.by_id[i] for i in p["leaves"]) if p["summary"] else [p], key=lambda y: y["end"])
                if x is t:
                    continue
                # a milestone may fall on the predecessor's end day, a regular task only from the next workday
                need = cal.index(base, x["end"], floor=True) + (0 if t["milestone"] else 1) + lag
                if cal.index(base, t["start"]) < need:
                    task("ERR", "LINK_VIOLATION", t, "starts %s, but predecessor %s ends %s%s" % (
                        t["start"].isoformat(), x["id"], x["end"].isoformat(), " (lag %d d)" % lag if lag else ""),
                        "set the start no earlier than %s or fix the link" % cal.date_at(base, need).isoformat(), ".after")

    for t in leaves:
        late = t["end"] < today and t["done"] < 100
        if late:
            d = t["end"].isoformat()
            task("WARN", "OVERDUE", t, ("the milestone was due %s but is not marked done" % d) if t["milestone"] else
                 "due date %s has passed, %d%% done" % (d, round(t["done"])),
                 "update progress or move the date and tell the team", ".end")
        elif not t["milestone"] and t["start"] < today and t["done"] == 0:
            task("WARN", "NOT_STARTED", t, "started %s, but 0%% done" % t["start"].isoformat(),
                 "ask the owner whether work has started, then update progress or dates", ".done")
        sh = m.shift(t)
        if sh is not None and sh > 0:
            task("WARN", "SLIP", t, "end is %d workdays later than the baseline (%s → %s)" % (
                sh, t["base_end"].isoformat(), t["end"].isoformat()), "find the cause of the slip and say what it means for milestones", ".end")
        for k in ("start", "end"):
            if not cal.is_work(t[k]):
                task("INFO", "NONWORKDAY", t, "%s falls on a non-working day (%s)" % (
                    "start" if k == "start" else "end", t[k].isoformat()), "move to a workday unless intended", "." + k)

    people = plan.get("people") if isinstance(plan.get("people"), dict) else {}
    by_owner = {}
    for t in work:
        if t["owner"] and t["done"] < 100:
            by_owner.setdefault(t["owner"], []).append(t)
    for owner, ts in by_owner.items():
        cap = (people.get(owner) or {}).get("capacity", 1) if isinstance(people.get(owner), dict) else 1
        cap = cap if isinstance(cap, (int, float)) and not isinstance(cap, bool) else 1
        sets = {frozenset(x["id"] for x in ts if x["start"] <= d <= x["end"]) for d in {x["start"] for x in ts}}
        sets = [s for s in sets if len(s) > cap and not any(s < o for o in sets)]
        for s in sorted(sets, key=sorted):
            part = [m.by_id[i] for i in s]
            first = min(part, key=lambda y: pos[y["id"]])
            task("WARN", "OVERLOAD", first, "%s has %d tasks at once (%s) from %s to %s, but can handle %g" % (
                owner, len(s), ", ".join(sorted(s)), max(y["start"] for y in part).isoformat(),
                min(y["end"] for y in part).isoformat(), cap), "reassign some tasks or schedule them one after another")

    if not any(t["milestone"] for t in m.tasks):
        add("WARN", "NO_MILESTONES", "tasks", None, "", "the plan has no milestones",
            "add milestones: key results and dates discussed with the client")
    if cp["order"]:
        add("INFO", "CRITICAL", "tasks", None, "", "critical path (the chain that sets the end date): %s. Project end %s" % (
            " → ".join(cp["order"]), cp["end"].isoformat()), "a slip in a task with no float moves the end at once: see the float of each task in plan show")

    for i, it in enumerate((raid or {}).get("items") or []):
        if not isinstance(it, dict):
            continue
        label = "%s \"%s\"" % (it.get("id"), it.get("title") or "")
        refs = [str(x) for x in it.get("tasks") or []] if isinstance(it.get("tasks"), list) else []
        for x in refs:
            if x.strip() not in m.by_id:
                add("WARN", "RAID_BAD_TASK", "raid.items[%d].tasks" % i, it.get("id"), label,
                    "refers to task \"%s\", which is not in the plan" % x, "fix the task id in the log")
        if it.get("type") == "risk" and it.get("impact") == "high" and it.get("status") != "closed" and not refs:
            add("WARN", "RAID_NO_TASKS", "raid.items[%d]" % i, it.get("id"), label, "high risk is open, no mitigation tasks in the plan",
                "add a mitigation task to the plan and put its id in the log")

    items.sort(key=lambda x: ORDER[x["level"]])
    return items, m, cp


def _summary(items):
    n = lambda lv: sum(1 for x in items if x["level"] == lv)
    return "errors %d, warnings %d, for information %d" % (n("ERR"), n("WARN"), n("INFO"))


def _head(path):
    with open(path, encoding="utf-8") as f:
        line = f.readline().strip()
    return line[4:-3].strip() if line.startswith("<!--") and line.endswith("-->") else ""


def _md_marker(path):
    return P.split_sha(_head(path))[0] or None


def _generated(txt):
    """Report text between the marker line and the content section: the script writes it, the agent edits the section below."""
    return txt.split("\n", 1)[-1].split(CONTENT, 1)[0]


def _md_pristine(path):
    """The generated part of the report was not edited: edits in the content section do not count."""
    with open(path, encoding="utf-8") as f:
        txt = f.read()
    return P.split_sha(_head(path))[1] == P.text_sha(_generated(txt))


def write_md(plan_path, plan, items, m, cp, out):
    """Writes Review.md; updates its own earlier report, leaves a foreign file alone."""
    mark = "pm-kit:review:" + os.path.abspath(plan_path)
    target, why = P.choose_out(out, mark, _md_marker, _md_pristine)
    kept = PLACEHOLDER
    # keep the agent's edits in the content section: take them from the file being overwritten, or from the earlier one for a new version
    for old_path in (target, out):
        if os.path.exists(old_path) and _md_marker(old_path) == mark:
            with open(old_path, encoding="utf-8") as f:
                old = f.read().split(CONTENT + "\n", 1)
            if len(old) == 2 and old[1].strip():
                kept = old[1].strip()
            break
    lines = ["", "", "# Plan review: %s" % (plan.get("project") or "project"), "",
             "**Summary:** %s." % _summary(items), ""]
    for lv in ("ERR", "WARN", "INFO"):
        group = [x for x in items if x["level"] == lv]
        if group:
            lines += ["## " + TITLES[lv], ""]
            for x in group:
                head = "**%s** — " % x["label"] if x["label"] else ""
                lines.append("- %s%s.%s" % (head, x["msg"], " What to do: %s." % x["fix"] if x["fix"] else ""))
            lines.append("")
    if cp is not None:
        names = " → ".join("%s \"%s\"" % (i, m.by_id[i]["name"]) for i in cp["order"]) or "none"
        lines += ["## Critical path", "", "%s. Project end %s, %d workdays." % (names, cp["end"].isoformat(), cp["days"]), ""]
    gen = "\n".join(lines)[1:]  # what _md_pristine reads after the marker line
    lines += [CONTENT, "", kept, ""]
    with open(target, "w", encoding="utf-8") as f:
        f.write("<!-- %s%s%s -->" % (mark, P.SHA_SEP, P.text_sha(gen)) + "\n".join(lines))
    return target, why


def fix_plan(path):
    """Mechanics from DESIGN.md: links to missing tasks, dates of summary tasks, end = start for milestones."""
    plan = P.load(path)
    tasks = plan.get("tasks")
    if not isinstance(tasks, list):
        raise P.PmError("the plan has no tasks list")
    rows = [t for t in tasks if isinstance(t, dict)]
    ids = {str(t.get("id", "")).strip() for t in rows}
    parents = {str(t["parent"]).strip() for t in rows if t.get("parent") not in (None, "")}
    rep = P.Report()
    for i, t in enumerate(tasks):
        if not isinstance(t, dict):
            continue
        if isinstance(t.get("after"), list):
            keep = []
            for a in t["after"]:
                pid = str(a.get("id") if isinstance(a, dict) else a).strip()
                if pid in ids:
                    keep.append(a)
                else:
                    rep.add("OK", "tasks[%d].after" % i, "removed a link to the missing task \"%s\"" % pid)
            if len(keep) != len(t["after"]):
                t["after"] = keep
                if not keep:
                    del t["after"]
        if str(t.get("id", "")).strip() in parents:
            for k in ("start", "end"):
                if k in t:
                    del t[k]
                    rep.add("OK", "tasks[%d].%s" % (i, k), "removed the date of a summary task: the script computes it")
        elif t.get("milestone") and t.get("start") not in (None, "") and t.get("end") not in (None, "") \
                and t["end"] != t["start"]:
            t["end"] = t["start"]
            rep.add("OK", "tasks[%d].end" % i, "milestone end set equal to its start")
    if not rep.items:
        rep.info("", "nothing to fix: no mechanical errors found")
        return rep.print(path)
    target = P.next_version(path)
    P.save_json(plan, target)
    return rep.print(target)


def main(args):
    out, raid_path, days = R.opt(args, "-o"), R.opt(args, "--raid"), R.opt(args, "--max-days")
    as_json, fix = R.opt(args, "--json", True), R.opt(args, "--fix", True)
    if len(args) != 1:
        raise P.PmError("pm.py review plan.json [--raid raid.json] [-o Review.md] [--json] [--fix] [--max-days N]")
    path = args[0]
    try:
        max_days = int(days) if days is not None else 20
    except ValueError:
        max_days = 0
    if max_days < 1:
        raise P.PmError("--max-days is a whole number of workdays, for example 20")
    if fix:
        return fix_plan(path)
    plan = P.load(path)
    raid = R.load_raid(raid_path) if raid_path else None
    items, m, cp = review(plan, raid, max_days)
    files = [path]
    if out:
        target, why = write_md(path, plan, items, m, cp, out)
        files.append(target)
        if why:
            items.append({"level": "INFO", "code": "OUT", "addr": "-o", "task": None, "label": "", "msg": why, "fix": ""})
    code = 1 if any(x["level"] == "ERR" for x in items) else 0
    if as_json:
        print(json.dumps({"summary": _summary(items), "items": items, "critical_path": cp["order"] if cp else []},
                         ensure_ascii=False, indent=2))
        return code
    rep = P.Report()
    for x in items:
        rep.add(x["level"], x["addr"], ("%s — %s" % (x["label"], x["msg"])) if x["label"] else x["msg"])
    return rep.print(", ".join(files))
