"""Runs the scenarios of the kit through a harness: python3 evals/run.py --harness claude [--model M] [scenario ...]

Each scenario is a folder `evals/<name>/` with `prompt.md` (the user's request), source files and `check.json`.
The scenario is copied to a temporary folder, the harness carries out the request without a human, then the checks
from `check.json` are run by the scripts of the kit. The model gets no answers from a user, so the request
says everything needed or says to decide alone.

check.json:
  {"files": ["Plan*.xlsx", "plan.json"],                  - must appear (glob)
   "run": [["pm", "plan", "check", "plan.json"]],          - engine or deck.py commands, exit code 0
   "contains": {"Review*.md": ["1.3"]},                  - text in a file (case-insensitive)
   "no_warn": [["deck", "trace", "spec*.json"]]}           - output without "not found" and without WARN

The harness runs without permission prompts only in the temporary folder. Provider keys
come from the settings of the harness itself; this script does not read them.
"""
from __future__ import annotations

import glob
import json
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PM = os.path.join(REPO, "skills", "pm-kit", "scripts", "pm.py")
DECK = os.path.join(REPO, "skills", "pptx-deck", "scripts", "deck.py")
SKILLS = os.path.join(REPO, "skills")


def harness_cmd(name, model, prompt):
    """Harness command for one request without a human."""
    if name == "claude":
        cmd = ["claude", "-p", prompt, "--permission-mode", "acceptEdits", "--allowedTools", "Bash,Read,Write,Edit,Glob,Grep",
               "--add-dir", SKILLS]
        return cmd + (["--model", model] if model else [])
    if name == "codex":
        cmd = ["codex", "exec", "--full-auto", "--skip-git-repo-check", prompt]
        return cmd + (["-m", model] if model else [])
    if name == "opencode":
        cmd = ["opencode", "run", prompt]
        return cmd + (["-m", model] if model else [])
    raise SystemExit("unknown harness %s: claude, codex, opencode" % name)


def expand(args, work):
    """Fills in paths: pm = the engine, deck = the slide builder, file masks = the first file found."""
    out = [sys.executable, PM] if args[0] == "pm" else [sys.executable, DECK]
    for a in args[1:]:
        hits = sorted(glob.glob(os.path.join(work, a))) if any(ch in a for ch in "*?") else []
        out.append(hits[0] if hits else a)
    return out


def check(work, spec):
    fails = []
    for pat in spec.get("files", []):
        if not glob.glob(os.path.join(work, pat)):
            fails.append("no file %s" % pat)
    for args in spec.get("run", []):
        r = subprocess.run(expand(args, work), cwd=work, capture_output=True, text=True)
        if r.returncode:
            fails.append("%s: exit code %d\n%s" % (" ".join(args), r.returncode, r.stdout[-800:]))
    for pat, words in spec.get("contains", {}).items():
        hits = glob.glob(os.path.join(work, pat))
        text = open(hits[0], encoding="utf-8", errors="replace").read().lower() if hits else ""
        fails += ["%s has no \"%s\"" % (pat, w) for w in words if w.lower() not in text]
    for args in spec.get("no_warn", []):
        r = subprocess.run(expand(args, work), cwd=work, capture_output=True, text=True)
        bad = [l for l in r.stdout.splitlines() if l.startswith("WARN") or "not found" in l]
        if bad:
            fails.append("%s:\n%s" % (" ".join(args), "\n".join(bad[:10])))
    return fails


def main(argv):
    harness, model, names = "claude", None, []
    it = iter(argv)
    for a in it:
        if a == "--harness":
            harness = next(it)
        elif a == "--model":
            model = next(it)
        elif a in ("-h", "--help"):
            print(__doc__)
            return 0
        else:
            names.append(a)
    names = names or sorted(d for d in os.listdir(HERE) if os.path.isfile(os.path.join(HERE, d, "check.json")))
    total_fail = 0
    for name in names:
        src = os.path.join(HERE, name)
        work = tempfile.mkdtemp(prefix="pm-kit-eval-%s-" % name)
        shutil.copytree(src, work, dirs_exist_ok=True)
        prompt = open(os.path.join(work, "prompt.md"), encoding="utf-8").read()
        prompt += "\n\nThe skills of the kit are in %s. Start with pm-kit/SKILL.md. Work in the current folder, do not ask questions: decide yourself." % SKILLS
        try:
            subprocess.run(harness_cmd(harness, model, prompt), cwd=work, timeout=1800)
        except subprocess.TimeoutExpired:
            print("FAIL %s: the harness did not finish in 30 minutes" % name)
            total_fail += 1
            continue
        fails = check(work, json.load(open(os.path.join(work, "check.json"), encoding="utf-8")))
        print(("OK   %s" if not fails else "FAIL %s") % name + "  (%s)" % work)
        for f in fails:
            print("     " + f.replace("\n", "\n     "))
        total_fail += bool(fails)
    print("Result: scenarios %d, failed %d" % (len(names), total_fail))
    return 1 if total_fail else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
