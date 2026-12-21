#!/usr/bin/env python3
"""The pm-kit engine: project plan, Excel with a Gantt chart, MS Project XML, xlsx check.

The model writes only JSON; the script builds the files and answers with a report: lines `OK`, `INFO`, `WARN`, `ERR`
with an address in the JSON and a final line "Result: errors N, warnings M. File: ...". Exit code 1 on ERR.

Commands:
  pm.py plan check plan.json                       check the plan format
  pm.py plan build plan.json -o Plan.xlsx [--xml Plan.xml]   Excel (sheets Plan and Gantt); with --xml also MS Project XML
  pm.py plan import FILE -o plan.json              plan from xlsx, csv, MS Project XML, .gan or a link
  pm.py plan baseline plan.json                    save the baseline (a new file version)
  pm.py plan show plan.json                        the plan as text: tree, dates, statuses, critical path
  pm.py xlsx-check FILE.xlsx                       check any Excel file
  pm.py xlsx-compare FILE.xlsx OTHER [--sheet SHEET]   compare values with xlsx, csv, a link or JSON {"Sheet": [[...]]}
  pm.py review plan.json [--raid raid.json] [-o Review.md] [--json] [--fix] [--max-days N]   plan review, report; --fix applies mechanical fixes in a new version
  pm.py raid check raid.json [--plan plan.json]    check the RAID log
  pm.py raid build raid.json -o RAID.xlsx           Excel with a sheet per type and a file check
  pm.py raid import RAID.xlsx -o raid.json          log from our Excel or any table with clear headers
  pm.py status plan.json [--raid raid.json] [--prev plan_old.json] [--date YYYY-MM-DD] -o status.json   status facts and the traffic light
  pm.py status-deck status.json -o spec.json [--prev-spec old_spec.json] [--plan plan.json]   slide draft for pptx-deck
  pm.py note email status.json -o Letter.md         draft status e-mail
  pm.py note mom meeting.json -o MoM.md [--docx MoM.docx] [--apply plan.json raid.json]   meeting minutes; --apply writes actions into the plan and decisions into RAID (new versions)
"""
from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)
# util and sources: in this folder for a skill installed alone, in the sibling pptx-deck skill in the whole set
sys.path.insert(0, os.path.join(HERE, "..", "..", "pptx-deck", "scripts"))

import plan as P  # noqa: E402

# commands from separate modules: a module loads only when its command runs; main(args) -> exit code
MODULES = {"review": ("review", "main"), "raid": ("raid", "main"), "status": ("status", "main_status"),
           "status-deck": ("status", "main_deck"), "note": ("note", "main")}


def opt(args, name):
    """Value of a key such as `-o path`; None if the key is absent. Removes the key and value from args."""
    if name not in args:
        return None
    i = args.index(name)
    if i + 1 >= len(args) or args[i + 1].startswith("-"):
        raise P.PmError("%s needs a value" % name)
    val = args[i + 1]
    del args[i:i + 2]
    return val


def need(args, n, usage):
    if len(args) < n:
        raise P.PmError("missing arguments: " + usage)
    return args[:n]


def load_checked(path):
    """plan.json and the format check report."""
    plan = P.load(path)
    return plan, P.check(plan)


def cmd_check(args):
    path, = need(args, 1, "pm.py plan check plan.json")
    _, rep = load_checked(path)
    return rep.print(path)


def cmd_show(args):
    path, = need(args, 1, "pm.py plan show plan.json")
    plan, rep = load_checked(path)
    if rep.count("ERR"):
        return rep.print(path)
    print(P.show(P.build_model(plan)))
    return 0


def cmd_build(args):
    import plan_msp
    import plan_xlsx
    import xlsx_check
    out, xml = opt(args, "-o"), opt(args, "--xml")
    path, = need(args, 1, "pm.py plan build plan.json -o Plan.xlsx [--xml Plan.xml]")
    plan, rep = load_checked(path)
    if rep.count("ERR"):
        return rep.print(path)
    m = P.build_model(plan)
    out = out or os.path.splitext(path)[0] + ".xlsx"
    files = []
    target, why = P.choose_out(out, plan_xlsx.MARK + os.path.abspath(path), plan_xlsx.marker_of, plan_xlsx.pristine)
    if why:
        rep.info("-o", why)
    plan_xlsx.build(m, target, path)
    files.append(target)
    rep.extend(xlsx_check.check(target, path))
    if xml:
        xt, why = P.choose_out(xml, plan_msp.MARK + os.path.abspath(path), plan_msp.marker_of, plan_msp.pristine)
        if why:
            rep.info("--xml", why)
        plan_msp.write_mspdi(m, xt, path)
        files.append(xt)
        back, back_rep = plan_msp.read_mspdi(xt)
        rep.extend(back_rep)
        rep.extend(plan_msp.verify(m, back))
        if not any(i[0] == "ERR" and i[1] in ("read-back",) for i in rep.items):
            rep.add("OK", "", "MS Project XML read back: tasks, dates, links, owners and baseline match")
    return rep.print(", ".join(files))


def cmd_import(args):
    import plan_msp
    import plan_xlsx
    _, sources = P.helpers()
    out = opt(args, "-o")
    src, = need(args, 1, "pm.py plan import FILE -o plan.json")
    try:
        local = sources.fetch(src) if sources.is_url(src) else src
    except sources.SourceError as e:
        raise P.PmError(str(e))
    if not os.path.isfile(local):
        raise P.PmError("file %s not found" % src)
    ext = os.path.splitext(local)[1].lower()
    if ext in (".xlsx", ".xlsm", ".csv"):
        plan, rep = plan_xlsx.read_plan(local)
    elif ext == ".gan":
        plan, rep = plan_msp.read_gan(local)
    elif ext in (".mpp", ".mpx", ".pod"):
        try:
            sources.project_rows(local)
        except sources.SourceError as e:
            raise P.PmError(str(e))
        raise P.PmError("format %s cannot be read" % ext)
    elif ext == ".xml" and sources.is_project(local):
        plan, rep = plan_msp.read_mspdi(local)
    else:
        raise P.PmError("do not know how to read %s: need xlsx, csv, MS Project XML, .gan or a link to such a file" % src)
    plan["source"] = src if sources.is_url(src) else os.path.abspath(src)
    if sources.is_url(src):  # a temp file name is not a project name
        plan["project"] = plan["project"] if not plan["project"].startswith("pptx-deck-") else "Project"
    out = out or os.path.join(os.getcwd() if sources.is_url(src) else os.path.dirname(os.path.abspath(src)), "plan.json")
    target, why = P.choose_out(out, plan["source"], lambda p: P.split_sha(P.load(p).get("source"))[0],
                               lambda p: P.split_sha(P.load(p).get("source"))[1] == P.json_sha(P.load(p)))
    if why:
        rep.info("-o", why)
    rep.extend(P.check(plan))
    plan["source"] += P.SHA_SEP + P.json_sha(plan)  # content hash: an edit of the JSON after import shows on the next import
    P.save_json(plan, target)
    if rep.count("ERR"):
        rep.info("", "plan saved, but with errors: fix them in the JSON and run `plan check`")
    else:
        rep.add("OK", "", "tasks imported: %d" % len(plan["tasks"]))
    return rep.print(target)


def cmd_baseline(args):
    path, = need(args, 1, "pm.py plan baseline plan.json")
    plan, rep = load_checked(path)
    if rep.count("ERR"):
        return rep.print(path)
    m = P.build_model(plan)
    n = 0
    for t in plan["tasks"]:
        v = m.by_id[str(t["id"]).strip()]
        if not v["summary"]:
            t["baseline"] = {"start": v["start"].isoformat(), "end": v["end"].isoformat()}
            n += 1
    target = P.next_version(path)
    P.save_json(plan, target)
    rep = P.Report()
    rep.add("OK", "", "baseline saved for tasks: %d (summary tasks take baseline dates from their subtasks)" % n)
    return rep.print(target)


def cmd_plan(args):
    subs = {"check": cmd_check, "build": cmd_build, "import": cmd_import, "baseline": cmd_baseline, "show": cmd_show}
    if not args or args[0] not in subs:
        raise P.PmError("plan needs a command: %s" % ", ".join(subs))
    return subs[args[0]](args[1:])


def cmd_xlsx_check(args):
    import xlsx_check
    path, = need(args, 1, "pm.py xlsx-check FILE.xlsx")
    return xlsx_check.check(path).print(path)


def cmd_xlsx_compare(args):
    import xlsx_check
    sheet = opt(args, "--sheet")
    path, other = need(args, 2, "pm.py xlsx-compare FILE.xlsx OTHER [--sheet SHEET]")
    return xlsx_check.compare(path, other, sheet).print("%s and %s" % (path, other))


# engine modules: a skill installed alone has only the ones it needs
ENGINE = {"plan_xlsx", "plan_msp", "xlsx_check", "raid", "review", "status", "note", "docx_out", "extract"}

COMMANDS = {"plan": cmd_plan, "xlsx-check": cmd_xlsx_check, "xlsx-compare": cmd_xlsx_compare}


def main(argv):
    try:
        util, _ = P.helpers()
    except P.PmError as e:
        print("ERR  %s" % e)
        return 1
    util.setup_stdio()
    if len(argv) < 2 or argv[1] in ("-h", "--help"):
        print(__doc__)
        return 0
    cmd = argv[1]
    if cmd in MODULES and cmd not in COMMANDS:
        import importlib
        mod, fn = MODULES[cmd]
        try:
            COMMANDS[cmd] = getattr(importlib.import_module(mod), fn)
        except ModuleNotFoundError as e:
            if e.name not in ENGINE:
                raise
            print("ERR  the «%s» command is not part of this skill" % cmd)
            return 2
    if cmd not in COMMANDS:
        print("ERR  unknown command \"%s\". Commands: %s\n" % (cmd, ", ".join(list(COMMANDS) + list(MODULES))))
        print(__doc__)
        return 2
    try:
        return COMMANDS[cmd](list(argv[2:]))
    except ModuleNotFoundError as e:  # a skill installed alone has no modules of other skills: such a command is an error, not a traceback
        if e.name not in ENGINE:
            raise
        print("ERR  the «%s» command is not part of this skill" % cmd)
        return 2
    except P.PmError as e:
        print("ERR  %s" % e)
        return 1
    except Exception as e:  # unexpected failure: a short message, not a traceback for the manager
        print("ERR  could not run \"%s\": %s: %s" % (cmd, type(e).__name__, " ".join(str(e).split())[:200]))
        return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
