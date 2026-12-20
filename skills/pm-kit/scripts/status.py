"""Project status: facts from the plan and the log (`status`) and a draft of slides (`status-deck`).

Commands (called by pm.py):
  status plan.json [--raid raid.json] [--prev plan_old.json] [--date YYYY-MM-DD] -o status.json
  status-deck status.json -o spec.json [--prev-spec old_spec.json] [--plan plan.json]

status.json: {"facts": {name: {"value", "from"}}, "lists": {...}, "rag": {"value", "why", "rule"}, ...}.
Every number has a source; numbers go into the deck spec `data` as ready numbers with `from`,
and into slide texts by substitution `{name}`. Slides built by the script are marked `"auto": "<kind>"`.
"""
from __future__ import annotations

import copy
import datetime
import hashlib
import json
import os

import plan as P

DAYS_SINCE = 7        # without --prev, "done" is counted over these days
HORIZON = 28          # milestones ahead, days
RED_SLIP = 10         # milestone slip after which the status is red, working days
MONTHS = {"ru": ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября",
                 "октября", "ноября", "декабря"],
          "en": ["January", "February", "March", "April", "May", "June", "July", "August", "September",
                 "October", "November", "December"]}
RAG_WORD = {"ru": {"green": "зелёный", "amber": "жёлтый", "red": "красный"},
            "en": {"green": "green", "amber": "amber", "red": "red"}}

# labels set by the script; everything else in the files is plan data
T = {
    "ru": {
        "rule": "красный — просрочена веха или сдвиг вехи больше %d рабочих дней; жёлтый — есть просроченные задачи, "
                "сдвиги или открытые высокие риски; иначе зелёный" % RED_SLIP,
        "why_ms_late": "веха «%s» (%s) не достигнута, срок прошёл",
        "why_ms_slip": "веха «%s» сдвинута на %d раб. дн.",
        "why_late": "просрочено задач: %d", "why_slip": "сдвинуто задач относительно плана: %d",
        "why_risk": "открытых рисков с высоким влиянием: %d", "why_ok": "просрочек, сдвигов и открытых высоких рисков нет",
        "f_done_pct": "%s: листовые задачи, процент взвешен по длительности в рабочих днях",
        "f_total": "%s: листовые задачи без вех", "f_done": "%s: задачи с done = 100",
        "f_late": "%s: срок прошёл до %s, задача не выполнена",
        "f_since_prev": "%s и %s: задачи, выполненные с даты прошлого статуса %s",
        "f_since_days": "%s: задачи, закончившиеся за %d дней до %s",
        "f_slip_base": "%s: конец задачи позже baseline", "f_slip_prev": "%s и %s: конец позже, чем в прошлой версии",
        "f_ms_next": "%s: вехи с датой от %s до %s, ещё не достигнутые",
        "f_risks": "%s: открытые риски с влиянием high", "f_issues": "%s: открытые проблемы",
        "f_decisions_prev": "%s: решения с датой после %s", "f_decisions_days": "%s: решения за %d дней до %s",
        "f_end": "%s: самая поздняя дата окончания", "f_end_slip_base": "%s: конец проекта против baseline, раб. дн.",
        "f_end_slip_prev": "%s и %s: конец проекта против прошлой версии, раб. дн.",
        "default_project": "Проект",
    },
    "en": {
        "rule": "red: a milestone is overdue or slipped by more than %d working days; amber: overdue tasks, slips or "
                "open high risks; otherwise green" % RED_SLIP,
        "why_ms_late": "milestone \"%s\" (%s) not reached, date passed",
        "why_ms_slip": "milestone \"%s\" slipped by %d working days",
        "why_late": "overdue tasks: %d", "why_slip": "tasks slipped against the plan: %d",
        "why_risk": "open high-impact risks: %d", "why_ok": "no overdue tasks, slips or open high risks",
        "f_done_pct": "%s: leaf tasks, percent weighted by working-day duration",
        "f_total": "%s: leaf tasks, milestones excluded", "f_done": "%s: tasks with done = 100",
        "f_late": "%s: end date before %s, task not done",
        "f_since_prev": "%s and %s: tasks completed since the previous status date %s",
        "f_since_days": "%s: tasks that ended in the %d days before %s",
        "f_slip_base": "%s: task end later than baseline", "f_slip_prev": "%s and %s: end later than in the previous version",
        "f_ms_next": "%s: milestones dated %s to %s, not yet reached",
        "f_risks": "%s: open risks with impact high", "f_issues": "%s: open issues",
        "f_decisions_prev": "%s: decisions dated after %s", "f_decisions_days": "%s: decisions in the %d days before %s",
        "f_end": "%s: latest end date", "f_end_slip_base": "%s: project end against baseline, working days",
        "f_end_slip_prev": "%s and %s: project end against the previous version, working days",
        "default_project": "Project",
    },
}


# ---------------------------------------------------------------- shared (note.py uses it too)

def fmt_date(d, lang):
    if isinstance(d, str):
        d = P.parse_date(d)
    if lang == "en":
        return "%s %d, %d" % (MONTHS["en"][d.month - 1], d.day, d.year)
    return "%d %s %d" % (d.day, MONTHS["ru"][d.month - 1], d.year)


def fmt_day(d, lang):
    """Date without the year: "25 июня" / "June 25"."""
    if isinstance(d, str):
        d = P.parse_date(d)
    return "%s %d" % (MONTHS["en"][d.month - 1], d.day) if lang == "en" else "%d %s" % (d.day, MONTHS["ru"][d.month - 1])


def fnum(v, lang="en"):
    """Number for text: an integer without a tail, otherwise one decimal place."""
    s = ("%d" % round(v)) if abs(v - round(v)) < 0.05 else ("%.1f" % v)
    return s.replace(".", ",") if lang == "ru" else s


def take_opt(args, name, count=1):
    """Value(s) of a key; None if the key is absent. Removes the key and values from args."""
    if name not in args:
        return None
    i = args.index(name)
    vals = args[i + 1:i + 1 + count]
    if len(vals) < count or any(v.startswith("-") for v in vals):
        raise P.PmError("%s needs %d value(s)" % (name, count))
    del args[i:i + 1 + count]
    return vals[0] if count == 1 else vals


def read_json(path, what):
    if not os.path.isfile(path):
        raise P.PmError("%s not found: %s" % (what, path))
    deck, _ = P.pptx_deck()
    try:
        return deck.read_json(path)
    except json.JSONDecodeError as e:
        raise P.PmError("%s: JSON cannot be parsed - line %d, column %d: %s" % (path, e.lineno, e.colno, e.msg))


def sha(obj):
    return hashlib.sha1(json.dumps(obj, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()[:12]


# ---------------------------------------------------------------- log

def load_raid(path):
    """Log items as a list of dicts; lenient: foreign and broken records are skipped."""
    data = read_json(path, "RAID log")
    items = data.get("items") if isinstance(data, dict) else data
    return [x for x in (items or []) if isinstance(x, dict)]


def raid_item(x):
    return {"id": str(x.get("id", "")), "title": str(x.get("title", "")), "owner": str(x.get("owner") or ""),
            "impact": str(x.get("impact") or ""), "due": str(x.get("due") or ""),
            "mitigation": str(x.get("mitigation") or ""), "date": str(x.get("date") or "")}


# ---------------------------------------------------------------- facts

def reached(m, t):
    """Milestone reached: done = 100 or all its predecessors are done."""
    if t["done"] >= 100:
        return True
    preds = [m.by_id[p] for p, _ in t["after"] if p in m.by_id]
    return bool(preds) and all(p["done"] >= 100 for p in preds)


def short(t, m, **extra):
    d = {"id": t["id"], "name": t["name"], "owner": t["owner"]}
    d.update(extra)
    return d


def _prev_status_date(prev_path):
    """Date of the previous status from status.json beside the previous plan; None if there is no file or date."""
    try:
        return P.parse_date(read_json(os.path.join(os.path.dirname(os.path.abspath(prev_path)), "status.json"),
                                      "status.json").get("date"))
    except (P.PmError, ValueError, AttributeError):
        return None


def compute(plan_path, raid_path, prev_path, date_s):
    plan = P.load(plan_path)
    today = P.parse_date(date_s) if date_s else None
    try:
        m = P.build_model(plan, today)
    except ValueError:
        raise P.PmError("date \"%s\" cannot be parsed, use YYYY-MM-DD" % date_s)
    L = T[m.lang]
    today, cal = m.today, m.cal
    pn = os.path.basename(plan_path)
    prev, prev_day = None, None
    rep = P.Report()
    if prev_path:
        prev = P.build_model(P.load(prev_path))
        prev_day = prev.today if prev.today_given else _prev_status_date(prev_path)
        if prev_day is None:
            rep.info("--prev", "the previous plan has no today and there is no status.json with a date beside it: \"done\" "
                               "and decisions are counted for %d days before %s" % (DAYS_SINCE, today.isoformat()))
    prev_n = os.path.basename(prev_path) if prev_path else ""

    leaves = [t for t in m.tasks if not t["summary"] and not t["milestone"]]
    miles = [t for t in m.tasks if t["milestone"]]
    facts, lists = {}, {}

    def fact(name, value, src):
        facts[name] = {"value": value, "from": src}

    total_w = sum(t["dur"] for t in leaves)
    pct = sum(t["dur"] * t["done"] for t in leaves) / total_w if total_w else (
        sum(t["done"] for t in leaves) / len(leaves) if leaves else 0.0)
    done = [t for t in leaves if t["done"] >= 100]
    late = [t for t in leaves if t["end"] < today and t["done"] < 100]  # by dates: a manual status does not hide an overdue task
    fact("done_pct", round(pct, 1), L["f_done_pct"] % pn)
    fact("tasks_total", len(leaves), L["f_total"] % pn)
    fact("tasks_done", len(done), L["f_done"] % pn)
    fact("tasks_late", len(late), L["f_late"] % (pn, today.isoformat()))
    lists["late"] = [short(t, m, end=t["end"].isoformat(), days=max(cal.shift(t["end"], today), 0)) for t in late]

    if prev and prev_day:
        before = {t["id"]: t["done"] for t in prev.tasks if not t["summary"] and not t["milestone"]}
        since = [t for t in done if before.get(t["id"], 0) < 100]
        fact("done_since", len(since), L["f_since_prev"] % (pn, prev_n, prev_day.isoformat()))
    else:
        since = [t for t in done if today - datetime.timedelta(days=DAYS_SINCE) <= t["end"] <= today]
        fact("done_since", len(since), L["f_since_days"] % (pn, DAYS_SINCE, today.isoformat()))
    lists["done_since"] = [short(t, m, end=t["end"].isoformat()) for t in since]

    # slips: from baseline, and for tasks without it from the previous version; since_prev is the slip over the period if --prev is given
    slipped = []
    for t in leaves + miles:
        pt = prev.by_id.get(t["id"]) if prev else None
        ref, vs = (t["base_end"], "baseline") if t["base_end"] else ((pt["end"], "prev") if pt else (None, ""))
        if ref is None:
            continue
        days = cal.shift(ref, t["end"])
        if days > 0:
            slipped.append(short(t, m, was=ref.isoformat(), now=t["end"].isoformat(), days=days, vs=vs,
                                 milestone=t["milestone"],
                                 since_prev=cal.shift(pt["end"], t["end"]) if pt else None))
    slipped.sort(key=lambda s: -s["days"])
    lists["slipped"] = slipped
    src_slip = (L["f_slip_base"] % pn) if any(s["vs"] == "baseline" for s in slipped) or not prev else (
        L["f_slip_prev"] % (pn, prev_n))
    fact("slipped_count", len(slipped), src_slip)
    fact("max_slip_days", max([s["days"] for s in slipped] or [0]), src_slip)

    horizon = today + datetime.timedelta(days=HORIZON)
    nxt = [t for t in miles if today <= t["start"] <= horizon and not reached(m, t)]
    lists["milestones_next"] = [short(t, m, date=t["start"].isoformat()) for t in nxt]
    lists["milestones_passed"] = [short(t, m, date=t["start"].isoformat(), reached=reached(m, t))
                                  for t in miles if t["start"] < today]
    fact("milestones_next", len(nxt), L["f_ms_next"] % (pn, today.isoformat(), horizon.isoformat()))
    soon = [t for t in leaves if t["done"] < 100 and t["status"] != "late" and t["start"] <= horizon]
    soon.sort(key=lambda t: (t["end"], t["id"]))
    lists["next_tasks"] = [short(t, m, end=t["end"].isoformat()) for t in soon[:6]]

    # log
    raid = None
    if raid_path:
        raid = load_raid(raid_path)
        rn = os.path.basename(raid_path)
        opn = [x for x in raid if x.get("status", "open") != "closed"]
        risks = [x for x in opn if x.get("type") == "risk"]
        issues = [x for x in opn if x.get("type") == "issue"]
        order = {"high": 0, "medium": 1, "low": 2}
        risks.sort(key=lambda x: order.get(x.get("impact"), 3))
        fact("risks_high_open", sum(1 for x in risks if x.get("impact") == "high"), L["f_risks"] % rn)
        fact("issues_open", len(issues), L["f_issues"] % rn)
        if prev and prev_day:
            ref = prev_day.isoformat()
            new = [x for x in raid if x.get("type") == "decision" and str(x.get("date") or "") > ref]
            src = L["f_decisions_prev"] % (rn, ref)
        else:
            ref = (today - datetime.timedelta(days=DAYS_SINCE)).isoformat()
            new = [x for x in raid if x.get("type") == "decision" and str(x.get("date") or "") > ref]
            src = L["f_decisions_days"] % (rn, DAYS_SINCE, today.isoformat())
        fact("decisions_new", len(new), src)
        lists["risks"] = [raid_item(x) for x in risks]
        lists["issues"] = [raid_item(x) for x in issues]
        lists["decisions"] = [raid_item(x) for x in new]

    # project end
    all_t = leaves + miles
    if all_t:
        end = max(t["end"] for t in all_t)
        fact("end_date", fmt_date(end, m.lang), L["f_end"] % pn)
        facts["end_date"]["iso"] = end.isoformat()
        based = [t for t in all_t if t["base_end"]]
        if based:
            fact("end_slip_days", cal.shift(max(t["base_end"] for t in based), end), L["f_end_slip_base"] % pn)
            if len(based) < len(all_t):
                rep.info("baseline", "%d tasks have no baseline: the project end slip is counted over tasks with a baseline" %
                         (len(all_t) - len(based)))
        elif prev:
            pe = max(t["end"] for t in prev.tasks if not t["summary"])
            fact("end_slip_days", cal.shift(pe, end), L["f_end_slip_prev"] % (pn, prev_n))

    # status (RAG)
    red, amber = [], []
    for t in miles:
        if t["start"] < today and not reached(m, t):
            red.append(L["why_ms_late"] % (t["name"], fmt_date(t["start"], m.lang)))
    for s in slipped:
        if s["milestone"] and s["days"] > RED_SLIP:
            red.append(L["why_ms_slip"] % (s["name"], s["days"]))
    if late:
        amber.append(L["why_late"] % len(late))
    if slipped:
        amber.append(L["why_slip"] % len(slipped))
    if facts.get("risks_high_open", {}).get("value"):
        amber.append(L["why_risk"] % facts["risks_high_open"]["value"])
    value = "red" if red else "amber" if amber else "green"
    why = (red + amber) or [L["why_ok"]]
    return {"project": m.project, "lang": m.lang, "date": today.isoformat(), "plan": os.path.abspath(plan_path),
            "prev": os.path.abspath(prev_path) if prev_path else None,
            "raid": os.path.abspath(raid_path) if raid_path else None,
            "facts": facts, "lists": lists, "rag": {"value": value, "why": why, "rule": L["rule"]}}, rep


def marker(plan_path):
    return "pm-kit:status:" + os.path.abspath(plan_path)


def status_marker_of(path):
    return read_json(path, "status.json").get("marker")


def main_status(args):
    out = take_opt(args, "-o")
    raid, prev, date = take_opt(args, "--raid"), take_opt(args, "--prev"), take_opt(args, "--date")
    if len(args) != 1:
        raise P.PmError("missing arguments: pm.py status plan.json [--raid raid.json] [--prev plan_old.json] "
                        "[--date YYYY-MM-DD] -o status.json")
    plan_path = args[0]
    st, rep = compute(plan_path, raid, prev, date)
    st["marker"] = marker(plan_path)
    out = out or "status.json"
    target, why = P.choose_out(out, st["marker"], status_marker_of)
    if why:
        rep.info("-o", why)
    P.save_json(st, target)
    f = st["facts"]
    rep.add("OK", "", "status: %s; done %s%%, overdue tasks %d, slips %d" % (
        RAG_WORD[st["lang"]][st["rag"]["value"]], fnum(f["done_pct"]["value"], st["lang"]),
        f["tasks_late"]["value"], f["slipped_count"]["value"]))
    if not raid:
        rep.info("--raid", "no log given: no facts about risks, issues and decisions")
    if "end_slip_days" not in f:
        rep.info("", "no baseline and no --prev: project end slip was not calculated")
    return rep.print(target)


# ---------------------------------------------------------------- slide draft

ORDER = ["cover", "summary", "milestones", "plan", "slips", "risks", "asks", "next"]
TONE = {"green": "green", "amber": "orange", "red": "red"}
D = {  # slide labels
    "ru": {"draft": "ЧЕРНОВИК: ", "kicker": "Статус", "status_on": "Статус на %s", "footer": "%s · статус на %s",
           "done": "Выполнено", "of": "%s из %s задач", "late": "Просрочено задач", "slipped": "Сдвинуто относительно плана",
           "max": "максимум %s раб. дн.", "ms_next": "Вех в ближайшие 4 недели", "rag": "Светофор: %s",
           "why": "Почему", "made": "Завершено с прошлого статуса", "none": "ничего",
           "s_summary": "Итог: проект %s", "s_ms": "Вехи: ближайшие 4 недели — %s", "s_plan": "План проекта",
           "s_slips": "Сдвиги сроков: %s, максимум %s раб. дн.", "s_risks": "Риски, проблемы и решения",
           "s_asks": "Что нужно от слушателей", "s_next": "Следующие шаги",
           "task": "Задача", "was": "Было", "now": "Стало", "days": "Сдвиг, раб. дн.", "owner": "Ответственный",
           "kind": "Тип", "title": "Что", "impact": "Влияние", "due": "Срок", "risk": "Риск", "issue": "Проблема",
           "decisions": "Новые решения", "late_ms": "срок прошёл", "ask": "Решить: %s", "ask_none": "укажите, что нужно от слушателей",
           "note": "Заголовок — черновик с темой слайда. Перепишите его в вывод и уберите слово «ЧЕРНОВИК». Слайд собран скриптом (auto: %s): при обновлении он будет заменён.",
           "milestones": "Вехи", "rest": "Прочее", "more": "и ещё %s", "next_h": "Ближайшие задачи",
           "rule": "Правило светофора: %s"},
    "en": {"draft": "DRAFT: ", "kicker": "Status", "status_on": "Status as of %s", "footer": "%s · status as of %s",
           "done": "Done", "of": "%s of %s tasks", "late": "Overdue tasks", "slipped": "Slipped against the plan",
           "max": "up to %s working days", "ms_next": "Milestones in the next 4 weeks", "rag": "Status: %s",
           "why": "Why", "made": "Completed since the last status", "none": "nothing",
           "s_summary": "Summary: project is %s", "s_ms": "Milestones: next 4 weeks — %s", "s_plan": "Project plan",
           "s_slips": "Schedule slips: %s, up to %s working days", "s_risks": "Risks, issues and decisions",
           "s_asks": "What we need from you", "s_next": "Next steps",
           "task": "Task", "was": "Was", "now": "Now", "days": "Slip, working days", "owner": "Owner",
           "kind": "Type", "title": "What", "impact": "Impact", "due": "Due", "risk": "Risk", "issue": "Issue",
           "decisions": "New decisions", "late_ms": "date passed", "ask": "Resolve: %s", "ask_none": "state what you need from the audience",
           "note": "The title is a draft with the slide topic. Rewrite it as a conclusion and remove the word DRAFT. The slide is built by the script (auto: %s) and will be replaced on update.",
           "milestones": "Milestones", "rest": "Other", "more": "and %s more", "next_h": "Upcoming tasks",
           "rule": "Status rule: %s"},
}
LEVEL = {"ru": {"high": "высокое", "medium": "среднее", "low": "низкое"},
         "en": {"high": "high", "medium": "medium", "low": "low"}}


def lanes_of(m, lang):
    """Roadmap lanes from the plan: each top-level summary task is a lane; milestones and single tasks form one more lane."""
    D_ = D[lang]
    lanes, loose = [], []

    def item(t):
        if t["milestone"]:
            return {"date": t["start"].isoformat(), "text": t["name"]}
        return {"start": t["start"].isoformat(), "end": t["end"].isoformat(), "text": t["name"], "status": t["status"]}

    for t in m.tasks:
        if t["level"] != 0:
            continue
        if t["summary"]:
            lanes.append({"name": t["name"], "items": [item(m.by_id[i]) for i in t["leaves"]]})
        else:
            loose.append(t)
    if loose:
        lanes.append({"name": D_["milestones"] if all(t["milestone"] for t in loose) else D_["rest"],
                      "items": [item(t) for t in loose]})
    return lanes


def build_slides(st, plan_path, rep):
    """Draft slides as {kind: slide} and data (name -> ready number with from)."""
    lang = st["lang"]
    d = D[lang]
    f, ls, rag = st["facts"], st["lists"], st["rag"]
    sname = st.get("_name", "status.json")
    data = {}
    for name, x in f.items():
        if isinstance(x["value"], (int, float)):
            data[name] = {"number": x["value"], "from": "%s: facts.%s" % (sname, name)}
    note = lambda kind: d["note"] % kind
    draft = lambda s: d["draft"] + s
    word = RAG_WORD[lang][rag["value"]]
    slides = {}

    slides["cover"] = {"auto": "cover", "type": "cover", "title": st["project"],
                       "subtitle": d["status_on"] % fmt_date(st["date"], lang), "kicker": d["kicker"]}

    done_names = [x["name"] for x in ls["done_since"]]
    summary = {"auto": "summary", "title": draft(d["s_summary"] % word), "kicker": d["kicker"], "notes": note("summary"),
               "rows": [[
                   {"type": "kpi", "value": "{done_pct:%}", "label": d["done"],
                    "text": d["of"] % ("{tasks_done}", "{tasks_total}")},
                   {"type": "kpi", "value": "{tasks_late}", "label": d["late"],
                    "tone": "red" if f["tasks_late"]["value"] else "green"},
                   {"type": "kpi", "value": "{slipped_count}", "label": d["slipped"],
                    "text": d["max"] % "{max_slip_days}", "tone": "orange" if f["slipped_count"]["value"] else "green"},
                   {"type": "kpi", "value": "{milestones_next}", "label": d["ms_next"], "tone": "blue"}],
                   [{"type": "text", "tone": TONE[rag["value"]], "tag": d["rag"] % word, "heading": d["why"],
                     "text": list(rag["why"]), "w": 1},
                    {"type": "text", "heading": d["made"] + ": {done_since}",
                     "text": done_names[:6] or d["none"], "w": 1}]]}
    slides["summary"] = summary

    ms = ls["milestones_passed"][-2:] + ls["milestones_next"]
    ms = ms[:6]
    if ms:
        items = []
        for x in ms:
            passed = "reached" in x
            if passed:
                status, text = ("done", "") if x["reached"] else ("work", d["late_ms"])
            else:
                status, text = "plan", ""
            items.append({"date": fmt_day(x["date"], lang), "title": x["name"], "text": text or x["owner"],
                          "status": status})
        slides["milestones"] = {"auto": "milestones", "title": draft(d["s_ms"] % "{milestones_next}"),
                                "kicker": d["kicker"], "notes": note("milestones"),
                                "rows": [[{"type": "timeline", "items": items}]]}

    if plan_path and os.path.isfile(plan_path):
        m = P.build_model(P.load(plan_path), P.parse_date(st["date"]))
        slides["plan"] = {"auto": "plan", "title": draft(d["s_plan"]), "kicker": d["kicker"], "notes": note("plan"),
                          "rows": [[{"type": "roadmap", "today": st["date"], "lanes": lanes_of(m, lang)}]]}
    else:
        rep.info("--plan", "plan %s not found: the plan slide is skipped" % (plan_path or "-"))

    slips = ls["slipped"]
    if slips:
        rows = []
        for i, s in enumerate(slips[:8]):
            data["slip_%d" % (i + 1)] = {"number": s["days"], "from": "%s: lists.slipped[%d].days" % (sname, i)}
            rows.append([s["name"], fmt_day(s["was"], lang), fmt_day(s["now"], lang), "{slip_%d}" % (i + 1)])
        extra = len(slips) - 8
        slides["slips"] = {"auto": "slips", "kicker": d["kicker"], "notes": note("slips"),
                           "title": draft(d["s_slips"] % ("{slipped_count}", "{max_slip_days}")),
                           "rows": [[{"type": "table", "columns": [d["task"], d["was"], d["now"], d["days"]],
                                      "rows": rows}]]}
        if extra > 0:
            slides["slips"]["rows"][0][0]["subtitle"] = d["more"] % extra

    if "risks" in ls:
        kinds = [(d["risk"], x) for x in ls["risks"][:6]] + [(d["issue"], x) for x in ls["issues"][:4]]
        row = []
        if kinds:
            row.append({"type": "table", "w": 2, "columns": [d["kind"], d["title"], d["owner"], d["impact"], d["due"]],
                        "rows": [[k, x["title"], x["owner"], LEVEL[lang].get(x["impact"], x["impact"]),
                                  fmt_day(x["due"], lang) if x["due"] else ""] for k, x in kinds]})
        if ls["decisions"]:
            row.append({"type": "text", "heading": d["decisions"],
                        "text": [x["title"] + (" — " + x["owner"] if x["owner"] else "") for x in ls["decisions"][:6]]})
        if row:
            slides["risks"] = {"auto": "risks", "title": draft(d["s_risks"]), "kicker": d["kicker"],
                               "notes": note("risks"), "rows": [row]}

    asks = [d["ask"] % (x["title"] + (", " + x["owner"] if x["owner"] else "") +
                        (", " + fmt_day(x["due"], lang) if x["due"] else ""))
            for x in ls.get("issues", []) + [r for r in ls.get("risks", []) if r["impact"] == "high"]][:5]
    slides["asks"] = {"auto": "asks", "title": draft(d["s_asks"]), "kicker": d["kicker"], "notes": note("asks"),
                      "rows": [[{"type": "text", "tone": "blue", "tag": d["s_asks"], "text": asks or [d["ask_none"]]}]]}

    nxt = ["%s%s, %s" % (x["name"], (" — " + x["owner"]) if x["owner"] else "", fmt_day(x["end"], lang))
           for x in ls["next_tasks"]]
    slides["next"] = {"auto": "next", "title": draft(d["s_next"]), "kicker": d["kicker"], "notes": note("next"),
                      "rows": [[{"type": "text", "heading": d["next_h"], "text": nxt or d["none"]}]]}
    return slides, data


DRAFTS = tuple(d["draft"] for d in D.values())


def merge(prev, slides, data):
    """Updates the previous spec: slides with the same auto mark are replaced, manual ones stay in place."""
    out = copy.deepcopy(prev)
    res, pending = [], dict(slides)
    for s in prev.get("slides") or []:
        kind = s.get("auto") if isinstance(s, dict) else None
        if kind in pending:
            new = pending.pop(kind)
            title = s.get("title")  # a title already rewritten into a conclusion is not overwritten by the draft
            if isinstance(title, str) and title.strip() and not title.startswith(DRAFTS):
                new = dict(new, title=title)
            res.append(new)
        elif kind in ORDER:
            continue  # no such slide in the new status (for example, no more slips)
        else:
            res.append(s)
    for kind in [k for k in ORDER if k in pending]:
        before = ORDER[:ORDER.index(kind)]
        pos = 0
        for i, s in enumerate(res):
            if isinstance(s, dict) and s.get("auto") in before:
                pos = i + 1
        res.insert(pos, pending[kind])
    out["slides"] = res
    old = {k: v for k, v in (prev.get("data") or {}).items()
           if not (isinstance(v, dict) and (".json: facts." in str(v.get("from")) or ".json: lists." in str(v.get("from"))))}
    old.update(data)
    out["data"] = old
    return out


def spec_pristine(path, source):
    """The file was built by this script from the same status.json and not edited since: safe to overwrite."""
    try:
        s = read_json(path, "spec")
        return s["pm_kit"]["source"] == source and s["pm_kit"]["sha"] == sha({"slides": s["slides"], "data": s.get("data")})
    except Exception:
        return False


def main_deck(args):
    out, prev_spec, plan_opt = take_opt(args, "-o"), take_opt(args, "--prev-spec"), take_opt(args, "--plan")
    if len(args) != 1:
        raise P.PmError("missing arguments: pm.py status-deck status.json -o spec.json [--prev-spec old_spec.json] "
                        "[--plan plan.json]")
    st = read_json(args[0], "status.json")
    if not isinstance(st, dict) or "facts" not in st or "rag" not in st:
        raise P.PmError("%s does not look like status.json: no facts and rag, run `pm.py status`" % args[0])
    st["_name"] = os.path.basename(args[0])
    rep = P.Report()
    slides, data = build_slides(st, plan_opt or st.get("plan"), rep)
    spec = {"title": "%s — %s" % (st["project"], D[st["lang"]]["status_on"] % fmt_date(st["date"], st["lang"])),
            "lang": st["lang"], "footer": D[st["lang"]]["footer"] % (st["project"], fmt_date(st["date"], st["lang"])),
            "data": data, "slides": [slides[k] for k in ORDER if k in slides]}
    if prev_spec:
        spec = merge(read_json(prev_spec, "previous spec"), slides, data)
        rep.info("--prev-spec", "slides with the auto mark are updated, the others are kept")
    source = os.path.abspath(args[0])
    spec["pm_kit"] = {"source": source, "sha": sha({"slides": spec["slides"], "data": spec["data"]})}
    out = out or "spec.json"
    target = out
    if os.path.exists(out) and not spec_pristine(out, source):
        target = P.next_version(out)
        rep.info("-o", "file %s was edited after the build or built from another status.json - not overwritten, result saved as %s" % (out, target))
    with open(target, "w", encoding="utf-8") as fh:
        json.dump(spec, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    drafts = sum(1 for s in spec["slides"] if str(s.get("title", "")).startswith(D[st["lang"]]["draft"]))
    rep.add("OK", "", "slides: %d, draft titles: %d (rewrite them as conclusions), numbers in data: %d" % (
        len(spec["slides"]), drafts, len(spec["data"])))
    return rep.print(target)
