"""Status e-mail and meeting minutes (MoM).

  note email status.json -o Letter.md
  note mom meeting.json -o MoM.md [--docx MoM.docx] [--apply plan.json raid.json]

The e-mail is built only from the numbers and lists of status.json. The minutes come only from meeting.json (format in
references/meeting.md). `--apply` adds actions as tasks to a new version of the plan and decisions as items to a new
version of the RAID log; the source files are not changed. Language: e-mail from status.json (lang), minutes from the
meeting text. Nothing is sent.
"""
from __future__ import annotations

import os
import re

import docx_out
import plan as P
from status import RAG_WORD, fmt_date, fmt_day, fnum, read_json, take_opt

EMAIL_MARK = "pm-kit:email:"
MOM_MARK = "pm-kit:mom:"
SUMMARY_NAME = {"ru": "Поручения со встреч", "en": "Meeting actions"}
APPLY_DAYS = 5  # an action without due gets this many working days from the meeting

T = {
    "ru": {
        "subject": "Тема", "subj": "Статус: %s — %s, %s",
        "lead": "Светофор %s. Выполнено %s%% (%s из %s задач), просрочено задач: %s, сдвинуто относительно плана: %s.",
        "done": "Сделано", "next": "Дальше", "slips": "Сдвиги", "risks": "Риски", "issues": "Проблемы, нужна помощь",
        "decisions": "Решения", "ms": "Веха %s: %s", "slip": "%s: было %s, стало %s (+%s раб. дн.)", "due": "до %s",
        "mom_date": "Дата", "mom_people": "Участники", "agenda": "Повестка", "dec": "Решения", "act": "Поручения",
        "notes": "Ключевые моменты", "what": "Что", "who": "Ответственный", "when": "Срок", "accepted": "принял: %s",
        "e_title": "нет названия встречи (title)", "e_date": "нет даты встречи (date)",
        "e_date_fmt": "дата «%s» не разбирается, нужен формат ГГГГ-ММ-ДД",
        "w_owner": "у поручения «%s» нет ответственного", "w_due": "у поручения «%s» нет срока",
        "e_due_fmt": "срок «%s» не разбирается, нужен формат ГГГГ-ММ-ДД",
        "w_due_early": "срок %s раньше даты встречи %s", "w_dec_owner": "у решения «%s» не указано, кто принял",
        "w_text": "пустой текст", "w_end_default": "у поручения «%s» нет срока, в план поставлено +%d раб. дн.: %s",
        "w_end_fix": "срок поручения «%s» раньше даты встречи, в план поставлена дата встречи",
        "i_dup": "поручение «%s» уже есть в плане, пропущено", "i_dup_dec": "решение «%s» уже есть в журнале, пропущено",
        "ok_plan": "поручений добавлено в план: %d", "ok_raid": "решений добавлено в журнал: %d",
        "i_no_act": "поручений нет: план не менялся", "i_no_dec": "решений нет: журнал не менялся",
        "i_raid_new": "журнала %s не было, создан новый",
    },
    "en": {
        "subject": "Subject", "subj": "Status: %s — %s, %s",
        "lead": "Status %s. Done %s%% (%s of %s tasks), overdue tasks: %s, slipped against the plan: %s.",
        "done": "Done", "next": "Next", "slips": "Slips", "risks": "Risks", "issues": "Issues, help needed",
        "decisions": "Decisions", "ms": "Milestone %s: %s", "slip": "%s: was %s, now %s (+%s working days)", "due": "by %s",
        "mom_date": "Date", "mom_people": "Attendees", "agenda": "Agenda", "dec": "Decisions", "act": "Actions",
        "notes": "Key points", "what": "What", "who": "Owner", "when": "Due", "accepted": "decided by: %s",
        "e_title": "meeting title is missing (title)", "e_date": "meeting date is missing (date)",
        "e_date_fmt": "date \"%s\" cannot be parsed, use YYYY-MM-DD",
        "w_owner": "action \"%s\" has no owner", "w_due": "action \"%s\" has no due date",
        "e_due_fmt": "due date \"%s\" cannot be parsed, use YYYY-MM-DD",
        "w_due_early": "due date %s is before the meeting date %s", "w_dec_owner": "decision \"%s\" does not say who decided",
        "w_text": "empty text", "w_end_default": "action \"%s\" has no due date, the plan gets +%d working days: %s",
        "w_end_fix": "due date of action \"%s\" is before the meeting, the plan gets the meeting date",
        "i_dup": "action \"%s\" is already in the plan, skipped", "i_dup_dec": "decision \"%s\" is already in the log, skipped",
        "ok_plan": "actions added to the plan: %d", "ok_raid": "decisions added to the log: %d",
        "i_no_act": "no actions: the plan is unchanged", "i_no_dec": "no decisions: the log is unchanged",
        "i_raid_new": "log %s did not exist, a new one is created",
    },
}


def text_lang(*parts):
    return "ru" if re.search("[А-Яа-яЁё]", " ".join(parts)) else "en"


def marker_tail(path):
    """Build marker from the last line of the md file: `<!-- ... -->`."""
    with open(path, encoding="utf-8") as f:
        tail = f.read()[-400:]
    m = re.search(r"<!--\s*(pm-kit:[^>]*?)\s*-->\s*$", tail)
    return P.split_sha(m.group(1))[0] if m else None


def write_md(out, marker, text):
    target, why = P.choose_out(out, marker, marker_tail, P.md_pristine)
    with open(target, "w", encoding="utf-8") as f:
        f.write(P.md_stamp(text, marker))
    return target, why


# ---------------------------------------------------------------- e-mail

def email(st, lang):
    L, f, ls = T[lang], st["facts"], st["lists"]
    v = lambda name: f[name]["value"]
    n = lambda x: fnum(x, lang)
    word = RAG_WORD[lang][st["rag"]["value"]]
    date = fmt_date(st["date"], lang)
    out = ["%s: %s" % (L["subject"], L["subj"] % (st["project"], word, date)), "",
           L["lead"] % (word, n(v("done_pct")), n(v("tasks_done")), n(v("tasks_total")), n(v("tasks_late")),
                        n(v("slipped_count")))]

    def section(title, lines):
        if lines:
            out.extend(["", "**%s**" % title] + ["- " + x for x in lines])

    def who(x, with_due=False):
        parts = [x["owner"]] if x.get("owner") else []
        if with_due and x.get("due"):
            parts.append(L["due"] % fmt_day(x["due"], lang))
        return " (%s)" % ", ".join(parts) if parts else ""

    section(L["done"], [x["name"] + who(x) for x in ls.get("done_since", [])])
    section(L["next"], [L["ms"] % (fmt_day(x["date"], lang), x["name"]) for x in ls.get("milestones_next", [])] +
            ["%s%s — %s" % (x["name"], who(x), L["due"] % fmt_day(x["end"], lang)) for x in ls.get("next_tasks", [])[:3]])
    section(L["slips"], [L["slip"] % (x["name"], fmt_day(x["was"], lang), fmt_day(x["now"], lang), x["days"])
                         for x in ls.get("slipped", [])[:5]])
    section(L["risks"], [x["title"] + who(x, True) for x in ls.get("risks", []) if x["impact"] == "high"])
    section(L["issues"], [x["title"] + who(x, True) for x in ls.get("issues", [])])
    section(L["decisions"], [x["title"] + who(x) for x in ls.get("decisions", [])])
    return "\n".join(out)


def main_email(args):
    out = take_opt(args, "-o")
    if len(args) != 1:
        raise P.PmError("missing arguments: pm.py note email status.json -o Letter.md")
    st = read_json(args[0], "status.json")
    if not isinstance(st, dict) or "facts" not in st or "rag" not in st:
        raise P.PmError("%s does not look like status.json: run `pm.py status`" % args[0])
    lang = st.get("lang", "en")
    out = out or os.path.join(os.path.dirname(os.path.abspath(args[0])), "Письмо.md" if lang == "ru" else "Letter.md")
    target, why = write_md(out, EMAIL_MARK + os.path.abspath(args[0]), email(st, lang))
    rep = P.Report()
    if why:
        rep.info("-o", why)
    rep.add("OK", "", "e-mail draft built from status.json, nothing sent")
    return rep.print(target)


# ---------------------------------------------------------------- minutes

def check_meeting(mt, lang, rep):
    """Minutes checks; returns the meeting date or None."""
    L = T[lang]
    date = None
    if not str(mt.get("title") or "").strip():
        rep.err("title", L["e_title"])
    if not str(mt.get("date") or "").strip():
        rep.err("date", L["e_date"])
    else:
        try:
            date = P.parse_date(mt["date"])
        except ValueError:
            rep.err("date", L["e_date_fmt"] % mt["date"])
    for i, a in enumerate(mt.get("actions") or []):
        txt = str(a.get("text") or "").strip() if isinstance(a, dict) else ""
        if not txt:
            rep.err("actions[%d].text" % i, L["w_text"])
            continue
        if not str(a.get("owner") or "").strip():
            rep.warn("actions[%d]" % i, L["w_owner"] % txt)
        if not str(a.get("due") or "").strip():
            rep.warn("actions[%d]" % i, L["w_due"] % txt)
        else:
            try:
                due = P.parse_date(a["due"])
                if date and due < date:
                    rep.warn("actions[%d].due" % i, L["w_due_early"] % (a["due"], mt["date"]))
            except ValueError:
                rep.err("actions[%d].due" % i, L["e_due_fmt"] % a["due"])
    for i, d in enumerate(mt.get("decisions") or []):
        txt = str(d.get("text") or "").strip() if isinstance(d, dict) else ""
        if not txt:
            rep.err("decisions[%d].text" % i, L["w_text"])
        elif not str(d.get("owner") or "").strip():
            rep.warn("decisions[%d]" % i, L["w_dec_owner"] % txt)
    return date


def mom_blocks(mt, lang):
    """Minutes as blocks for md and docx: ("h1"|"h2"|"p"|"ul"|"table"|"ol", ...)."""
    L = T[lang]
    b = [("h1", mt["title"]), ("p", "%s: %s" % (L["mom_date"], fmt_date(mt["date"], lang)))]
    if mt.get("participants"):
        b.append(("p", "%s: %s" % (L["mom_people"], ", ".join(mt["participants"]))))
    if mt.get("agenda"):
        b += [("h2", L["agenda"]), ("ul", list(mt["agenda"]))]
    decs = [d for d in mt.get("decisions") or [] if isinstance(d, dict)]
    if decs:
        b += [("h2", L["dec"]), ("ul", [d["text"] + (" — " + L["accepted"] % d["owner"] if d.get("owner") else "")
                                         for d in decs])]
    acts = [a for a in mt.get("actions") or [] if isinstance(a, dict)]
    if acts:
        rows = [[L["what"], L["who"], L["when"]]]
        for a in acts:
            rows.append([a.get("text", ""), a.get("owner") or "—",
                         fmt_date(a["due"], lang) if _is_date(a.get("due")) else "—"])
        b += [("h2", L["act"]), ("table", rows)]
    if mt.get("notes"):
        b += [("h2", L["notes"]), ("ul", list(mt["notes"]))]
    return b


def _is_date(v):
    try:
        P.parse_date(v)
        return True
    except ValueError:
        return False


def blocks_md(blocks):
    out = []
    for kind, val in blocks:
        if kind == "h1":
            out.append("# " + val)
        elif kind == "h2":
            out.append("## " + val)
        elif kind == "p":
            out.append(val)
        elif kind == "ul":
            out.append("\n".join("- " + x for x in val))
        elif kind == "table":
            esc = lambda r: "| " + " | ".join(str(c).replace("|", "\\|") for c in r) + " |"
            out.append("\n".join([esc(val[0]), "|" + "---|" * len(val[0])] + [esc(r) for r in val[1:]]))
    return "\n\n".join(out)


def apply_actions(mt, date, plan_path, lang, rep):
    L = T[lang]
    acts = [a for a in mt.get("actions") or [] if isinstance(a, dict) and str(a.get("text") or "").strip()]
    if not acts:
        rep.info("--apply", L["i_no_act"])
        return None
    plan = P.load(plan_path)
    tasks = plan.setdefault("tasks", [])
    cal = P.Calendar.from_plan(plan)
    ids = {str(t.get("id")) for t in tasks if isinstance(t, dict)}
    names = set(SUMMARY_NAME.values())
    parent = next((t for t in tasks if isinstance(t, dict) and t.get("name") in names), None)
    if parent is None:
        pid, k = "M", 1
        while pid in ids:
            k += 1
            pid = "M%d" % k
        parent = {"id": pid, "name": SUMMARY_NAME[P.lang(plan)]}
        tasks.append(parent)
        ids.add(pid)
    pid = str(parent["id"])
    have = {(t.get("name"), t.get("owner") or "") for t in tasks if isinstance(t, dict) and str(t.get("parent")) == pid}
    n, added = 0, 0
    for i, a in enumerate(acts):
        txt, owner = str(a["text"]).strip(), str(a.get("owner") or "").strip()
        if (txt, owner) in have:
            rep.info("actions[%d]" % i, L["i_dup"] % txt)
            continue
        start = date
        if str(a.get("due") or "").strip() and _is_date(a["due"]):
            end = P.parse_date(a["due"])
            if end < start:
                end = start
                rep.warn("actions[%d].due" % i, L["w_end_fix"] % txt)
        else:
            end = cal.add(start, APPLY_DAYS)
            rep.warn("actions[%d].due" % i, L["w_end_default"] % (txt, APPLY_DAYS, end.isoformat()))
        n += 1
        while "%s.%d" % (pid, n) in ids:
            n += 1
        tid = "%s.%d" % (pid, n)
        ids.add(tid)
        task = {"id": tid, "parent": pid, "name": txt, "start": start.isoformat(), "end": end.isoformat(), "done": 0}
        if owner:
            task["owner"] = owner
        tasks.append(task)
        added += 1
    if not added:
        return None
    chk = P.check(plan)
    if chk.count("ERR"):
        rep.extend(chk)
        rep.err("--apply", "the plan fails the check after adding actions, the new version is not saved")
        return None
    target = P.next_version(plan_path)
    P.save_json(plan, target)
    rep.add("OK", "", L["ok_plan"] % added)
    return target


def apply_decisions(mt, date, raid_path, lang, rep):
    L = T[lang]
    decs = [d for d in mt.get("decisions") or [] if isinstance(d, dict) and str(d.get("text") or "").strip()]
    if not decs:
        rep.info("--apply", L["i_no_dec"])
        return None
    existed = os.path.isfile(raid_path)
    raid = read_json(raid_path, "RAID log") if existed else {"items": []}
    if not existed:
        rep.info("--apply", L["i_raid_new"] % raid_path)
    if isinstance(raid, list):
        raid = {"items": raid}
    items = raid.setdefault("items", [])
    nums = [int(m.group(1)) for x in items if isinstance(x, dict)
            for m in [re.fullmatch(r"D(\d+)", str(x.get("id", "")))] if m]
    seq = max(nums or [0])
    have = {(x.get("title"), x.get("date")) for x in items if isinstance(x, dict) and x.get("type") == "decision"}
    added = 0
    for i, d in enumerate(decs):
        txt = str(d["text"]).strip()
        if (txt, date.isoformat()) in have:
            rep.info("decisions[%d]" % i, L["i_dup_dec"] % txt)
            continue
        seq += 1
        item = {"id": "D%d" % seq, "type": "decision", "title": txt, "date": date.isoformat(), "status": "closed"}
        if str(d.get("owner") or "").strip():
            item["owner"] = str(d["owner"]).strip()
        items.append(item)
        added += 1
    if not added:
        return None
    target = P.next_version(raid_path) if existed else raid_path
    P.save_json(raid, target)
    rep.add("OK", "", L["ok_raid"] % added)
    return target


def main_mom(args):
    out, docx = take_opt(args, "-o"), take_opt(args, "--docx")
    apply = take_opt(args, "--apply", 2)
    if len(args) != 1:
        raise P.PmError("missing arguments: pm.py note mom meeting.json -o MoM.md [--docx MoM.docx] "
                        "[--apply plan.json raid.json]")
    mt = read_json(args[0], "meeting.json")
    if not isinstance(mt, dict):
        raise P.PmError("meeting.json must be an object {\"title\": ..., \"date\": ...}")
    lang = text_lang(str(mt.get("title", "")), " ".join(str(a.get("text", "")) for a in mt.get("actions") or []
                                                         if isinstance(a, dict)),
                     " ".join(str(d.get("text", "")) for d in mt.get("decisions") or [] if isinstance(d, dict)),
                     " ".join(str(x) for x in mt.get("agenda") or []), " ".join(str(x) for x in mt.get("notes") or []))
    rep = P.Report()
    date = check_meeting(mt, lang, rep)
    if rep.count("ERR"):
        return rep.print(args[0])
    blocks = mom_blocks(mt, lang)
    marker = MOM_MARK + os.path.abspath(args[0])
    out = out or os.path.splitext(args[0])[0] + ".md"
    target, why = write_md(out, marker, blocks_md(blocks))
    files = [target]
    if why:
        rep.info("-o", why)
    if docx:
        dt, why = P.choose_out(docx, marker, docx_out.marker_of, docx_out.pristine)
        if why:
            rep.info("--docx", why)
        docx_out.write_docx(dt, blocks, marker, mt["title"])
        files.append(dt)
    if apply:
        for f in (apply[0],):
            if not os.path.isfile(f):
                raise P.PmError("plan file not found: %s" % f)
        for t in (apply_actions(mt, date, apply[0], lang, rep), apply_decisions(mt, date, apply[1], lang, rep)):
            if t:
                files.append(t)
    return rep.print(", ".join(files))


def main(args):
    if not args or args[0] not in ("email", "mom"):
        raise P.PmError("note needs a command: email, mom")
    return (main_email if args[0] == "email" else main_mom)(args[1:])
