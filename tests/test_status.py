"""Self-check of status, status-deck and note: python3 -m unittest discover -s tests"""
import copy, json, os, re, shutil, subprocess, sys, tempfile, unittest

HERE = os.path.dirname(os.path.abspath(__file__))
KIT = os.path.join(os.path.dirname(HERE), "skills")
PM = os.path.join(KIT, "pm-kit", "scripts", "pm.py")
DECK = os.path.join(KIT, "pptx-deck", "scripts", "deck.py")
EXAMPLES = os.path.join(KIT, "pm-kit", "examples")
ENV = dict(os.environ, PM_KIT_NO_RECALC="1")


def run(script, *args):
    return subprocess.run([sys.executable, script] + [str(a) for a in args], capture_output=True, text=True, encoding="utf-8", env=ENV)


def pm(*args):
    return run(PM, *args)


def jl(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def rd(path, mode="r"):
    with open(path, mode, **({} if "b" in mode else {"encoding": "utf-8"})) as f:
        return f.read()


def write(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    return path


RAID = {"items": [
    {"id": "R1", "type": "risk", "title": "Supplier is late with frames", "owner": "Tom Reyes", "impact": "high",
     "mitigation": "Second supplier", "due": "2027-05-20", "status": "open", "date": "2027-04-12"},
    {"id": "I1", "type": "issue", "title": "No parking spots in the south", "owner": "Ana Silva", "impact": "medium",
     "due": "2027-05-25", "status": "open"},
    {"id": "D1", "type": "decision", "title": "Use the cloud payment service", "owner": "Maya Chen", "date": "2027-04-30",
     "status": "closed"}]}


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)
        self.plan = os.path.join(self.tmp, "plan.json")
        shutil.copy(os.path.join(EXAMPLES, "plan.json"), self.plan)
        self.raid = write(os.path.join(self.tmp, "raid.json"), RAID)
        self.status = os.path.join(self.tmp, "status.json")

    def p(self, name):
        return os.path.join(self.tmp, name)

    def make_status(self, plan=None, *extra, out=None):
        r = pm("status", plan or self.plan, "--raid", self.raid, *extra, "-o", out or self.status)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        return jl(out or self.status)

    def prev_plan(self):
        """Previous plan version: 1.1 was at 90%, 3.2 ended a week earlier."""
        prev = jl(self.plan)
        prev["today"] = "2027-04-26"
        for t in prev["tasks"]:
            if t["id"] == "1.1":
                t["done"] = 90
            if t["id"] == "3.2":
                t["start"], t["end"] = "2027-06-14", "2027-06-18"
        return write(self.p("plan_old.json"), prev)


class StatusTest(Base):
    def test_facts_and_rag(self):
        st = self.make_status()
        f = st["facts"]
        for name in ("done_pct", "tasks_total", "tasks_done", "tasks_late", "done_since", "slipped_count",
                     "max_slip_days", "milestones_next", "risks_high_open", "issues_open", "decisions_new",
                     "end_date", "end_slip_days"):
            self.assertIn(name, f)
            self.assertTrue(f[name]["from"], name)
        self.assertEqual((f["tasks_total"]["value"], f["tasks_done"]["value"], f["tasks_late"]["value"]), (6, 2, 0))
        self.assertEqual((f["slipped_count"]["value"], f["max_slip_days"]["value"]), (4, 5))
        self.assertEqual((f["risks_high_open"]["value"], f["issues_open"]["value"], f["decisions_new"]["value"]), (1, 1, 1))
        self.assertAlmostEqual(f["done_pct"]["value"], 61.3, places=1)
        self.assertEqual(f["end_date"]["value"], "July 2, 2027")
        self.assertEqual(st["rag"]["value"], "amber")
        self.assertTrue(st["rag"]["why"] and st["rag"]["rule"])

    def test_red_when_milestone_late(self):
        plan = jl(self.plan)
        plan["today"] = "2027-07-10"  # the "Stations ready" milestone (July 1) has passed, the South district is not done
        st = self.make_status(write(self.p("late.json"), plan))
        self.assertEqual(st["rag"]["value"], "red")
        self.assertGreater(st["facts"]["tasks_late"]["value"], 0)

    def test_prev(self):
        st = self.make_status(self.plan, "--prev", self.prev_plan())
        self.assertEqual([x["id"] for x in st["lists"]["done_since"]], ["1.1"])
        self.assertEqual(st["facts"]["done_since"]["value"], 1)
        slips = {x["id"]: x for x in st["lists"]["slipped"]}
        self.assertEqual((slips["3.2"]["vs"], slips["3.2"]["days"]), ("prev", 5))
        self.assertEqual(slips["3.1"]["vs"], "baseline")

    def test_no_raid_means_no_risk_facts(self):
        r = pm("status", self.plan, "-o", self.status)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertNotIn("risks_high_open", jl(self.status)["facts"])

    def test_foreign_file_kept(self):
        with open(self.status, "w") as f:
            f.write("{}")
        r = pm("status", self.plan, "-o", self.status)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertEqual(rd(self.status), "{}")
        self.assertTrue(os.path.exists(self.p("status_v2.json")))

    def test_ru_plan_uses_russian_labels(self):
        plan = jl(self.plan)
        plan["project"] = "Запуск проката велосипедов"
        st = self.make_status(write(self.p("ru_plan.json"), plan))
        self.assertEqual(st["lang"], "ru")
        self.assertEqual(st["facts"]["end_date"]["value"], "2 июля 2027")
        r = pm("note", "email", self.status)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertTrue(rd(self.p("Письмо.md")).startswith("Тема: Статус: Запуск проката велосипедов — жёлтый, 3 мая 2027"))


class DeckTest(Base):
    def build(self, spec):
        out = self.p("Status.pptx")
        r = run(DECK, "build", spec, "-o", out)
        self.assertIn("Result: errors 0", r.stdout, r.stdout)
        self.assertTrue(os.path.exists(out))
        t = run(DECK, "trace", spec)
        self.assertNotIn("not found", t.stdout)
        return r.stdout

    def make_spec(self, status=None, *extra, out="spec.json"):
        r = pm("status-deck", status or self.status, "-o", self.p(out), *extra)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        return self.p(out)

    def test_deck_builds(self):
        self.make_status()
        spec = jl(self.make_spec())
        kinds = [s["auto"] for s in spec["slides"]]
        self.assertEqual(kinds, ["cover", "summary", "plan", "slips", "risks", "asks", "next"])
        self.assertTrue(all(s["title"].startswith("DRAFT:") for s in spec["slides"] if s["auto"] != "cover"))
        self.assertEqual(spec["data"]["done_pct"]["from"], "status.json: facts.done_pct")
        self.build(self.p("spec.json"))

    def test_prev_spec_keeps_manual_slides(self):
        self.make_status()
        path = self.make_spec()
        spec = jl(path)
        spec["slides"][1]["title"] = "Status is amber: dates slipped"            # the agent rewrote the title
        spec["slides"].insert(3, {"title": "Manual slide", "blocks": [{"type": "text", "text": "My conclusion"}]})
        write(path, spec)
        # new status: the previous plan version as "today", a different percent
        old = self.prev_plan()
        st2 = self.p("status2.json")
        self.make_status(old, out=st2)
        new = jl(self.make_spec(st2, "--prev-spec", path, out="spec2.json"))
        titles = [s["title"] for s in new["slides"]]
        self.assertIn("Manual slide", titles)
        self.assertEqual(titles.index("Manual slide"), 3)                       # in its place
        self.assertEqual(titles[1], "Status is amber: dates slipped")            # the rewritten title stays
        self.assertTrue(titles[2].startswith("DRAFT:"))                      # an auto slide that was not rewritten is replaced
        self.assertEqual([s.get("auto") for s in new["slides"] if "auto" in s],
                         [s["auto"] for s in spec["slides"] if "auto" in s])
        self.assertEqual(new["data"]["done_pct"]["number"], jl(st2)["facts"]["done_pct"]["value"])
        self.assertNotEqual(new["data"]["done_pct"]["number"], spec["data"]["done_pct"]["number"])
        self.build(self.p("spec2.json"))

    def test_edited_spec_not_overwritten(self):
        self.make_status()
        path = self.make_spec()
        spec = jl(path)
        spec["slides"][1]["title"] = "My title"
        write(path, spec)
        r = pm("status-deck", self.status, "-o", path)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertEqual(jl(path)["slides"][1]["title"], "My title")
        self.assertTrue(os.path.exists(self.p("spec_v2.json")))


class NoteTest(Base):
    def test_email_numbers_come_from_status(self):
        st = self.make_status()
        out = self.p("Letter.md")
        r = pm("note", "email", self.status, "-o", out)
        self.assertEqual(r.returncode, 0, r.stdout)
        text = rd(out)
        self.assertTrue(text.startswith("Subject: Status: Harbor Bikes city bike-share launch — amber, May 3, 2027"))
        allowed = set()
        nums = [x["value"] for x in st["facts"].values() if isinstance(x["value"], (int, float))]
        nums += [s["days"] for s in st["lists"]["slipped"]]
        for v in nums:
            allowed.add(str(int(v)) if v == int(v) else "%.1f" % v)
        body = text.split("<!--")[0]
        body = re.sub(r"(?:January|February|March|April|May|June|July|August|September|October|November|December)"
                      r" \d{1,2}(?:, \d{4})?", "", body)
        for n in re.findall(r"\d+(?:\.\d+)?", body):
            self.assertIn(n, allowed, "number %s in the e-mail is not from status.json" % n)
        self.assertIn("**Risks**", text)
        # empty sections are not printed: a plan without a log has no risk sections
        pm("status", self.plan, "-o", self.p("s2.json"))
        pm("note", "email", self.p("s2.json"), "-o", self.p("L2.md"))
        text2 = rd(self.p("L2.md"))
        self.assertNotIn("**Risks**", text2)
        self.assertNotIn("**Decisions**", text2)

    def meeting(self, **kw):
        m = jl(os.path.join(EXAMPLES, "meeting.json"))
        m.update(kw)
        return write(self.p("meeting.json"), m)

    def test_mom_md_and_docx(self):
        mt = self.meeting()
        r = pm("note", "mom", mt, "-o", self.p("MoM.md"), "--docx", self.p("MoM.docx"))
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn("Result: errors 0, warnings 0", r.stdout)
        md = rd(self.p("MoM.md"))
        for s in ("# Bike-share launch status meeting", "## Decisions", "| What | Owner | Due |", "May 12, 2027"):
            self.assertIn(s, md)
        d = run(DECK, "extract", self.p("MoM.docx"))
        self.assertEqual(d.returncode, 0, d.stdout)
        for s in ("# Bike-share launch status meeting", "## Actions", "Approve the contract", "Maya Chen"):
            self.assertIn(s, d.stdout)

    def test_mom_warnings(self):
        mt = self.meeting(actions=[{"text": "Approve the contract", "owner": "Tom Reyes"},
                                   {"text": "Order the frames", "due": "2027-04-01"}],
                          decisions=[{"text": "Use the second supplier"}])
        r = pm("note", "mom", mt, "-o", self.p("MoM.md"))
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertRegex(r.stdout, r"WARN actions\[0\]: .*no due date")
        self.assertRegex(r.stdout, r"WARN actions\[1\]: .*no owner")
        self.assertRegex(r.stdout, r"WARN actions\[1\]\.due: .*before the meeting date")
        self.assertRegex(r.stdout, r"WARN decisions\[0\]: .*who decided")

    def test_mom_errors(self):
        m = jl(os.path.join(EXAMPLES, "meeting.json"))
        del m["title"], m["date"]
        r = pm("note", "mom", write(self.p("bad.json"), m), "-o", self.p("bad.md"))
        self.assertEqual(r.returncode, 1)
        self.assertIn("ERR  title", r.stdout)
        self.assertIn("ERR  date", r.stdout)
        self.assertFalse(os.path.exists(self.p("bad.md")))

    def test_apply_new_versions(self):
        mt = self.meeting(actions=[{"text": "Approve the contract", "owner": "Tom Reyes", "due": "2027-05-12"},
                                   {"text": "Order the frames", "owner": "Ana Silva"}])
        before = (rd(self.plan, "rb"), rd(self.raid, "rb"))
        r = pm("note", "mom", mt, "-o", self.p("MoM.md"), "--apply", self.plan, self.raid)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertEqual(before, (rd(self.plan, "rb"), rd(self.raid, "rb")))
        plan2, raid2 = jl(self.p("plan_v2.json")), jl(self.p("raid_v2.json"))
        parent = next(t for t in plan2["tasks"] if t["name"] == "Meeting actions")
        kids = [t for t in plan2["tasks"] if t.get("parent") == parent["id"]]
        self.assertEqual([k["name"] for k in kids], ["Approve the contract", "Order the frames"])
        self.assertEqual((kids[0]["start"], kids[0]["end"]), ("2027-05-03", "2027-05-12"))
        self.assertEqual(kids[1]["end"], "2027-05-11")  # +5 working days; May 10 is a holiday in the plan calendar
        self.assertRegex(r.stdout, r"WARN actions\[1\]\.due: .*\+5 working")
        self.assertEqual(pm("plan", "check", self.p("plan_v2.json")).returncode, 0)
        ds = [x for x in raid2["items"] if x["type"] == "decision"]
        self.assertEqual([x["id"] for x in ds], ["D1", "D2"])
        self.assertEqual(ds[1]["owner"], "Ana Silva")
        # a repeated run does not duplicate actions
        r2 = pm("note", "mom", mt, "-o", self.p("MoM.md"), "--apply", self.p("plan_v2.json"), self.p("raid_v2.json"))
        self.assertEqual(r2.returncode, 0, r2.stdout)
        self.assertFalse(os.path.exists(self.p("plan_v3.json")))


if __name__ == "__main__":
    unittest.main()
