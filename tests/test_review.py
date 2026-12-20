"""Tests for review and raid: python3 -m unittest discover -s tests"""
import copy, json, os, shutil, tempfile, unittest

from test_pm import KIT, EXAMPLE, jl, pm, write

RAID = os.path.join(KIT, "examples", "raid.json")


def rd(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


def wr(path, text, mode="w"):
    with open(path, mode, encoding="utf-8") as f:
        f.write(text)


def task(d, tid):
    return next(t for t in d["tasks"] if t["id"] == tid)


class ReviewTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)
        self.example = jl(EXAMPLE)

    def p(self, name):
        return os.path.join(self.tmp, name)

    def run_review(self, mutate=None, *flags):
        """A copy of the example, broken by mutate(plan); returns (process, parsed --json)."""
        d = copy.deepcopy(self.example)
        if mutate:
            mutate(d)
        r = pm("review", write(self.p("plan.json"), d), "--json", *flags)
        return r, json.loads(r.stdout)

    def hits(self, mutate=None, *flags):
        r, data = self.run_review(mutate, *flags)
        return r, {(x["code"], x["task"]) for x in data["items"]}

    def test_example_has_no_structural_warnings(self):
        r, hits = self.hits()
        self.assertEqual(r.returncode, 0, r.stdout)
        codes = {c for c, _ in hits}
        for bad in ("NO_OWNER", "NO_LINKS", "MILESTONE_NO_INPUT", "LINK_VIOLATION", "OVERDUE", "NOT_STARTED",
                    "OVERLOAD", "NO_MILESTONES", "NONWORKDAY"):
            self.assertNotIn(bad, codes)
        self.assertIn(("SLIP", "1.2"), hits)
        self.assertIn(("LONG", "1.1"), hits)

    def test_no_owner(self):
        self.assertIn(("NO_OWNER", "1.1"), self.hits(lambda d: task(d, "1.1").pop("owner"))[1])

    def test_long_depends_on_threshold(self):
        self.assertNotIn("LONG", {c for c, _ in self.hits(None, "--max-days", "200")[1]})
        self.assertIn(("LONG", "2.2"), self.hits(None, "--max-days", "30")[1])

    def test_dangling_task(self):
        def m(d):
            d["tasks"].append({"id": "9", "name": "Dangling", "owner": "Tom Reyes", "start": "2027-05-12", "end": "2027-05-14"})
        self.assertIn(("NO_LINKS", "9"), self.hits(m)[1])

    def test_milestone_without_input(self):
        def m(d):
            d["tasks"].append({"id": "9", "name": "Milestone without input", "milestone": True, "start": "2027-07-05"})
        self.assertIn(("MILESTONE_NO_INPUT", "9"), self.hits(m)[1])

    def test_link_violation_is_error(self):
        r, hits = self.hits(lambda d: task(d, "1.2").update(start="2027-03-15"))
        self.assertIn(("LINK_VIOLATION", "1.2"), hits)
        self.assertEqual(r.returncode, 1)

    def test_format_error_stops_review(self):
        r, hits = self.hits(lambda d: task(d, "1.2").update(after=["99"]))
        self.assertEqual(r.returncode, 1)
        self.assertEqual({c for c, _ in hits}, {"FORMAT"})

    def test_overdue_and_not_started(self):
        self.assertIn(("OVERDUE", "4"), self.hits(lambda d: d.update(today="2027-07-10"))[1])
        self.assertIn(("NOT_STARTED", "3.1"), self.hits(lambda d: task(d, "3.1").update(done=0))[1])

    def test_overload_and_capacity(self):
        self.assertIn(("OVERLOAD", "2.2"), self.hits(lambda d: task(d, "3.1").update(owner="Ana Silva"))[1])

        def m(d):
            task(d, "3.1").update(owner="Ana Silva")
            d["people"]["Ana Silva"]["capacity"] = 2
        self.assertNotIn("OVERLOAD", {c for c, _ in self.hits(m)[1]})

    def test_no_milestones(self):
        def m(d):
            d["tasks"] = [t for t in d["tasks"] if not t.get("milestone")]
        self.assertIn(("NO_MILESTONES", None), self.hits(m)[1])

    def test_nonworkday(self):
        self.assertIn(("NONWORKDAY", "2.2"), self.hits(lambda d: task(d, "2.2").update(start="2027-05-01"))[1])

    def test_json_shape_and_critical_path(self):
        _, data = self.run_review()
        # a milestone stands on the end day of its predecessor, no extra day: tasks have slack before milestones 4 and 5
        self.assertEqual(data["critical_path"], ["1.1", "1.2", "4", "5"])
        self.assertTrue(data["summary"].startswith("errors 0"))
        self.assertLessEqual({"level", "code", "task", "msg", "fix"}, set(data["items"][0]))

    def test_text_report_lines(self):
        r = pm("review", EXAMPLE)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertRegex(r.stdout, r"WARN tasks\[\d+\]")
        self.assertIn("Result: errors 0, warnings", r.stdout)

    def test_fix_mechanics_and_source_untouched(self):
        d = copy.deepcopy(self.example)
        d["tasks"][0].update(start="2027-01-01", end="2027-02-01")
        task(d, "4")["end"] = "2027-07-05"
        task(d, "1.2")["after"] = ["1.1", "99"]
        src = write(self.p("plan.json"), d)
        before = rd(src)
        r = pm("review", src, "--fix")
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertEqual(rd(src), before)
        fixed = jl(self.p("plan_v2.json"))
        self.assertNotIn("start", fixed["tasks"][0])
        self.assertEqual(task(fixed, "4")["end"], "2027-07-01")
        self.assertEqual(task(fixed, "1.2")["after"], ["1.1"])
        self.assertEqual(pm("plan", "check", self.p("plan_v2.json")).returncode, 0)

    def test_fix_nothing_to_do_writes_nothing(self):
        r = pm("review", write(self.p("plan.json"), self.example), "--fix")
        self.assertIn("nothing to fix", r.stdout)
        self.assertFalse(os.path.exists(self.p("plan_v2.json")))

    def test_markdown_report_and_no_overwrite(self):
        plan = write(self.p("plan.json"), self.example)
        out = self.p("Review.md")
        self.assertEqual(pm("review", plan, "-o", out).returncode, 0)
        md = rd(out)
        for s in ("**Summary:** errors 0", "## Warnings", "## Critical path", "## Content notes", "What to do"):
            self.assertIn(s, md)
        wr(out, "\nNo acceptance phase.\n", "a")  # the agent added its own section: a rerun keeps it
        pm("review", plan, "-o", out)
        self.assertIn("No acceptance phase.", rd(out))
        foreign = self.p("Foreign.md")
        wr(foreign, "mine")
        r = pm("review", plan, "-o", foreign)
        self.assertEqual(rd(foreign), "mine")
        self.assertTrue(os.path.exists(self.p("Foreign_v2.md")), r.stdout)

    def test_raid_links_to_plan(self):
        raid = jl(RAID)
        raid["items"][0]["tasks"] = ["77"]
        r = pm("review", write(self.p("plan.json"), self.example), "--raid", write(self.p("raid.json"), raid), "--json")
        hits = {(x["code"], x["task"]) for x in json.loads(r.stdout)["items"]}
        self.assertIn(("RAID_BAD_TASK", "R1"), hits)
        self.assertIn(("RAID_NO_TASKS", "R2"), hits)


class RaidTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)
        self.raid = shutil.copy(RAID, os.path.join(self.tmp, "raid.json"))

    def p(self, name):
        return os.path.join(self.tmp, name)

    def test_check_example(self):
        r = pm("raid", "check", self.raid, "--plan", EXAMPLE)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn("high risk without mitigation", r.stdout)
        self.assertIn("due 2027-04-23 has passed", r.stdout)  # overdue is counted from the plan's today

    def test_check_errors_and_missing_task(self):
        d = jl(RAID)
        d["items"][0]["impact"] = "huge"
        d["items"][1]["tasks"] = ["77"]
        d["items"][2]["id"] = "R1"
        r = pm("raid", "check", write(self.p("bad.json"), d), "--plan", EXAMPLE)
        self.assertEqual(r.returncode, 1)
        self.assertIn("impact", r.stdout)
        self.assertIn("is already in", r.stdout)
        self.assertIn("the plan has no task \"77\"", r.stdout)

    def test_build_import_roundtrip(self):
        xlsx = self.p("RAID.xlsx")
        r = pm("raid", "build", self.raid, "-o", xlsx)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn("all 8 items match", r.stdout)
        import openpyxl
        wb = openpyxl.load_workbook(xlsx)
        self.assertEqual(wb.sheetnames, ["Risks", "Assumptions", "Issues", "Decisions"])
        self.assertTrue(wb.properties.keywords.startswith("pm-kit:raid:"))
        self.assertEqual(wb["Risks"].freeze_panes, "C2")
        self.assertTrue(wb["Risks"].auto_filter.ref)
        self.assertEqual(pm("raid", "import", xlsx, "-o", self.p("back.json")).returncode, 0)
        back = {i["id"]: i for i in jl(self.p("back.json"))["items"]}
        for it in jl(RAID)["items"]:
            self.assertEqual(back[it["id"]], it)

    def test_build_rebuilds_own_file_but_keeps_foreign(self):
        xlsx = self.p("RAID.xlsx")
        pm("raid", "build", self.raid, "-o", xlsx)
        pm("raid", "build", self.raid, "-o", xlsx)
        self.assertFalse(os.path.exists(self.p("RAID_v2.xlsx")))
        foreign = self.p("Foreign.xlsx")
        wr(foreign, "foreign")
        r = pm("raid", "build", self.raid, "-o", foreign)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertEqual(rd(foreign), "foreign")
        self.assertTrue(os.path.exists(self.p("Foreign_v2.xlsx")))

    def test_import_foreign_table(self):
        import datetime, openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Register"
        ws.append(["Type", "Risk", "Owner", "Impact", "Probability", "Mitigation", "Due", "Status", "Tasks"])
        ws.append(["Risk", "Supplier delay", "Tom Reyes", "High", "medium", "Second supplier",
                   datetime.date(2027, 5, 20), "Open", "1.2; 2.2"])
        ws.append(["Decision", "Use the second supplier", "Ana Silva", None, None, None, "03.05.2027", "closed", None])
        src = self.p("foreign.xlsx")
        wb.save(src)
        r = pm("raid", "import", src, "-o", self.p("out.json"))
        self.assertEqual(r.returncode, 0, r.stdout)
        items = jl(self.p("out.json"))["items"]
        self.assertEqual(items[0], {"id": "R1", "type": "risk", "title": "Supplier delay", "owner": "Tom Reyes",
                                    "mitigation": "Second supplier", "impact": "high", "probability": "medium",
                                    "due": "2027-05-20", "tasks": ["1.2", "2.2"], "status": "open"})
        self.assertEqual((items[1]["id"], items[1]["type"], items[1]["due"], items[1]["status"]),
                         ("D1", "decision", "2027-05-03", "closed"))


if __name__ == "__main__":
    unittest.main()
