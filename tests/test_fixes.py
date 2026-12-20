"""Regressions from the engine review: one test per defect. python3 -m unittest discover -s tests"""
import copy, datetime, itertools, json, os, re, shutil, sys, tempfile, unittest
import xml.etree.ElementTree as ET
import zipfile

from test_deck import build as deck_build
from test_pm import EXAMPLE, KIT, jl, pm, write

SCRIPTS = os.path.join(KIT, "scripts")
for p in (SCRIPTS, os.path.join(os.path.dirname(KIT), "pptx-deck", "scripts")):
    if p not in sys.path:
        sys.path.insert(0, p)
import figures  # noqa: E402
import plan as P  # noqa: E402
import plan_msp  # noqa: E402
import sources  # noqa: E402
from test_status import Base, DECK, RAID, rd, run  # noqa: E402

D = datetime.date


def small_plan(tasks, **extra):
    plan = {"project": "Test", "today": "2027-05-03", "tasks": tasks}
    plan.update(extra)
    return plan


class Tmp(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)

    def p(self, name):
        return os.path.join(self.tmp, name)


class OverwriteTest(Base):
    """1. A file edited after the build is not overwritten."""

    def test_xlsx_edit_gives_new_version_but_resave_does_not(self):
        import openpyxl
        out = self.p("Plan.xlsx")
        for _ in range(2):
            self.assertEqual(pm("plan", "build", self.plan, "-o", out).returncode, 0)
        self.assertFalse(os.path.exists(self.p("Plan_v2.xlsx")))
        wb = openpyxl.load_workbook(out)
        wb.save(out)  # Excel re-saves the workbook, the values are the same
        pm("plan", "build", self.plan, "-o", out)
        self.assertFalse(os.path.exists(self.p("Plan_v2.xlsx")))
        wb = openpyxl.load_workbook(out)
        wb["Plan"]["C6"] = "Edit in Excel"
        wb.save(out)
        r = pm("plan", "build", self.plan, "-o", out)
        self.assertIn("INFO", r.stdout)
        self.assertIn("edited after the build", r.stdout)
        self.assertTrue(os.path.exists(self.p("Plan_v2.xlsx")))
        self.assertEqual(openpyxl.load_workbook(out)["Plan"]["C6"].value, "Edit in Excel")

    def test_md_edit_gives_new_version(self):
        self.make_status()
        out = self.p("Letter.md")
        pm("note", "email", self.status, "-o", out)
        pm("note", "email", self.status, "-o", out)
        self.assertFalse(os.path.exists(self.p("Letter_v2.md")))
        with open(out, "a", encoding="utf-8") as f:
            f.write("\nPS: edited by hand\n")  # an edit after the marker line counts too
        txt = rd(out).replace("Subject", "My subject", 1)
        with open(out, "w", encoding="utf-8") as f:
            f.write(txt)
        pm("note", "email", self.status, "-o", out)
        self.assertTrue(os.path.exists(self.p("Letter_v2.md")))
        self.assertIn("My subject", rd(out))

    def test_import_json_edit_gives_new_version(self):
        pm("plan", "build", self.plan, "-o", self.p("Plan.xlsx"))
        out = self.p("imp.json")
        pm("plan", "import", self.p("Plan.xlsx"), "-o", out)
        self.assertIn(P.SHA_SEP, jl(out)["source"])
        pm("plan", "import", self.p("Plan.xlsx"), "-o", out)
        self.assertFalse(os.path.exists(self.p("imp_v2.json")))
        d = jl(out)
        d["project"] = "Edited"
        write(out, d)
        r = pm("plan", "import", self.p("Plan.xlsx"), "-o", out)
        self.assertIn("edited after the build", r.stdout)
        self.assertEqual(jl(out)["project"], "Edited")
        self.assertTrue(os.path.exists(self.p("imp_v2.json")))

    def test_review_content_section_survives_new_version(self):
        out = self.p("Review.md")
        pm("review", self.plan, "-o", out)
        txt = rd(out).replace("_The agent fills in", "Agent conclusion about milestones. _The agent fills in", 1)
        with open(out, "w", encoding="utf-8") as f:
            f.write(txt)
        pm("review", self.plan, "-o", out)  # an edit only in the content section: same file
        self.assertFalse(os.path.exists(self.p("Review_v2.md")))
        self.assertIn("Agent conclusion about milestones", rd(out))
        txt = rd(out).replace("# Plan review", "# My plan review", 1)
        with open(out, "w", encoding="utf-8") as f:
            f.write(txt)
        pm("review", self.plan, "-o", out)
        self.assertIn("Agent conclusion about milestones", rd(self.p("Review_v2.md")))
        self.assertIn("# Plan review", rd(self.p("Review_v2.md")))
        pm("review", self.plan, "-o", out)  # again: writes into its own v2 and takes the section from there
        self.assertFalse(os.path.exists(self.p("Review_v3.md")))
        self.assertIn("Agent conclusion about milestones", rd(self.p("Review_v2.md")))


class FormulaInjectionTest(Base):
    """2. Strings "=..." from the data stay text, script formulas stay formulas."""

    def test_plan_and_raid_cells(self):
        import openpyxl
        plan = jl(self.plan)
        plan["tasks"][1]["name"] = "=HYPERLINK(\"http://x\",\"click\")"
        plan["tasks"][1]["owner"] = "=1+1"
        write(self.plan, plan)
        out = self.p("Plan.xlsx")
        self.assertEqual(pm("plan", "build", self.plan, "-o", out).returncode, 0)
        ws = openpyxl.load_workbook(out)["Plan"]
        for addr in ("B6", "C6"):
            self.assertEqual((ws[addr].data_type, ws[addr].quotePrefix), ("s", True), addr)
        self.assertEqual(ws["F6"].data_type, "f")
        raid = {"items": [dict(RAID["items"][0], title="=cmd|' /C calc'!A1")]}
        write(self.raid, raid)
        out = self.p("RAID.xlsx")
        self.assertEqual(pm("raid", "build", self.raid, "-o", out).returncode, 0)
        c = openpyxl.load_workbook(out)["Risks"]["B2"]
        self.assertEqual((c.data_type, c.quotePrefix), ("s", True))


class DtdTest(Tmp):
    """3. XML with DOCTYPE and ENTITY is rejected before parsing."""
    BOMB = ('<?xml version="1.0"?>\n<!DOCTYPE lolz [<!ENTITY a "aaaa"><!ENTITY b "&a;&a;&a;&a;">]>\n'
            '<Project xmlns="http://schemas.microsoft.com/project"><Title>&b;</Title></Project>')

    def test_all_readers_refuse(self):
        xml = self.p("bomb.xml")
        gan = self.p("bomb.gan")
        for path in (xml, gan):
            with open(path, "w", encoding="utf-8") as f:
                f.write(self.BOMB)
        for path in (xml, gan):
            r = pm("plan", "import", path, "-o", self.p("p.json"))
            self.assertEqual(r.returncode, 1, r.stdout)
            self.assertIn("ERR", r.stdout)
            self.assertIn("DOCTYPE", r.stdout)
            with self.assertRaises(sources.SourceError):
                sources.project_rows(path)
        self.assertFalse(os.path.exists(self.p("p.json")))


class CriticalPathTest(unittest.TestCase):
    """4. A milestone takes no day: Mon-Fri -> milestone Fri -> Mon-Fri -> milestone ends on the Friday of week two."""

    def test_milestone_chain(self):
        plan = small_plan([
            {"id": "A", "name": "First", "start": "2027-05-03", "end": "2027-05-07"},
            {"id": "M1", "name": "Milestone 1", "milestone": True, "start": "2027-05-07", "after": ["A"]},
            {"id": "B", "name": "Second", "start": "2027-05-10", "end": "2027-05-14", "after": ["M1"]},
            {"id": "M2", "name": "Milestone 2", "milestone": True, "start": "2027-05-14", "after": ["B"]},
            {"id": "C", "name": "Parallel", "start": "2027-05-10", "end": "2027-05-14"}])
        cp = P.critical_path(P.build_model(plan))
        self.assertEqual((cp["end"], cp["days"]), (D(2027, 5, 14), 10))
        self.assertEqual({i: r["slack"] for i, r in cp["rows"].items()}, {"A": 0, "M1": 0, "B": 0, "M2": 0, "C": 0})
        self.assertEqual(cp["rows"]["M1"]["es"], D(2027, 5, 7))  # on the end day of the predecessor


class StatusFixesTest(Base):
    def test_late_by_dates_regardless_of_manual_status(self):  # 5
        plan = small_plan([{"id": "1", "name": "Overdue", "start": "2027-04-26", "end": "2027-04-30", "done": 50,
                            "status": "work"}])
        st = self.make_status(write(self.p("late.json"), plan))
        self.assertEqual(st["facts"]["tasks_late"]["value"], 1)

    def test_prev_without_today_uses_status_json_beside_it(self):  # 7
        prev = jl(self.prev_plan())
        del prev["today"]
        os.mkdir(self.p("old"))
        old = write(self.p("old/plan_old.json"), prev)
        r = pm("status", self.plan, "--prev", old, "-o", self.status)
        self.assertIn("INFO", r.stdout)
        self.assertIn("--prev", r.stdout)
        self.assertIn("7 days", jl(self.status)["facts"]["done_since"]["from"])
        write(self.p("old/status.json"), {"date": "2027-04-26"})
        r = pm("status", self.plan, "--prev", old, "-o", self.status)
        self.assertNotIn("--prev", r.stdout)
        self.assertIn("2027-04-26", jl(self.status)["facts"]["done_since"]["from"])
        self.assertEqual([x["id"] for x in jl(self.status)["lists"]["done_since"]], ["1.1"])

    def test_partial_baseline_is_reported(self):  # 8
        plan = small_plan([
            {"id": "1", "name": "With baseline", "start": "2027-04-26", "end": "2027-04-30",
             "baseline": {"start": "2027-04-26", "end": "2027-04-30"}},
            {"id": "2", "name": "No baseline", "start": "2027-05-10", "end": "2027-05-21"}])
        r = pm("status", write(self.p("part.json"), plan), "-o", self.status)
        self.assertIn("INFO baseline: 1 tasks have no baseline", r.stdout)
        self.assertEqual(jl(self.status)["facts"]["end_slip_days"]["value"], 15)  # against the baseline end of 30 April

    def test_prev_spec_checks_source(self):  # 16
        self.make_status()
        spec = self.p("spec.json")
        self.assertEqual(pm("status-deck", self.status, "-o", spec).returncode, 0)
        other = self.p("other_status.json")
        shutil.copy(self.status, other)
        r = pm("status-deck", other, "-o", spec)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertTrue(os.path.exists(self.p("spec_v2.json")))
        self.assertEqual(jl(spec)["pm_kit"]["source"], self.status)

    def test_prev_spec_keeps_rewritten_title_only(self):  # 15
        self.make_status()
        spec = self.p("spec.json")
        pm("status-deck", self.status, "-o", spec)
        d = jl(spec)
        d["slides"][1]["title"] = "Amber: dates slipped by a week"
        d["slides"][2]["title"] = "DRAFT: not rewritten yet"
        write(self.p("edited.json"), d)
        pm("status-deck", self.status, "--prev-spec", self.p("edited.json"), "-o", self.p("new.json"))
        titles = [s["title"] for s in jl(self.p("new.json"))["slides"]]
        self.assertEqual(titles[1], "Amber: dates slipped by a week")
        self.assertTrue(titles[2].startswith("DRAFT:"))


class CalendarShiftTest(unittest.TestCase):
    """6. Working-day shift when the baseline date is on a weekend."""

    def test_shift_counts_workdays_after_base(self):
        cal = P.Calendar(holidays=[D(2027, 5, 5)])
        days = [D(2027, 4, 24) + datetime.timedelta(days=i) for i in range(21)]
        for base, d in itertools.product(days, days):
            lo, hi = sorted((base, d))
            n = sum(cal.is_work(lo + datetime.timedelta(days=i)) for i in range(1, (hi - lo).days + 1))
            if d > base:
                want = n  # working days in (base, d]
            else:
                want = -n if d < base else 0  # working days in (d, base]
            self.assertEqual(cal.shift(base, d), want, (base, d))
        self.assertEqual(cal.shift(D(2027, 5, 1), D(2027, 5, 3)), 1)  # Saturday -> Monday

    def test_excel_formula_uses_the_same_rule(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            r = pm("plan", "build", EXAMPLE, "-o", os.path.join(tmp, "p.xlsx"))
            self.assertEqual(r.returncode, 0, r.stdout)
            f = openpyxl.load_workbook(os.path.join(tmp, "p.xlsx"))["Plan"]["L6"].value
        self.assertEqual(f, '=IF(OR(J6="",K6=""),"",IF(E6=K6,0,IF(E6>K6,NETWORKDAYS(K6+1,E6,$O$5:$O$5),'
                            '-NETWORKDAYS(E6+1,K6,$O$5:$O$5))))')


class SummaryPercentTest(Tmp):
    """9. A summary task percent is weighted by leaf duration; Excel, the model and done_pct give one number."""

    def evaluate(self, formula, m, rows):
        """Evaluates a formula of the form =IF((S)=0,AVERAGE(..),(N)/(S)) on model values: F is duration, G is done."""
        dur = {r: m.by_id[i]["dur"] for i, r in rows.items()}
        done = {r: m.by_id[i]["done"] for i, r in rows.items()}
        rng = lambda a, b: range(int(a), int(b) + 1)

        def sub(text):
            text = re.sub(r"SUMPRODUCT\(F(\d+):F(\d+),G\d+:G\d+\)",
                          lambda x: str(sum(dur[r] * done[r] for r in rng(*x.groups()))), text)
            return re.sub(r"SUM\(F(\d+):F(\d+)\)", lambda x: str(sum(dur[r] for r in rng(*x.groups()))), text)
        x = re.fullmatch(r"=IF\(\((.*?)\)=0,AVERAGE\(.*?\),\((.*)\)/\((.*)\)\)", formula)
        return eval(sub(x.group(2))) / eval(sub(x.group(3)))

    def test_nested_summary_weighted_by_leaves(self):
        import openpyxl
        plan = small_plan([
            {"id": "1", "name": "All"},
            {"id": "1.1", "name": "Small", "parent": "1", "start": "2027-05-03", "end": "2027-05-03", "done": 100},
            {"id": "1.2", "name": "Nested", "parent": "1"},
            {"id": "1.2.1", "name": "Long", "parent": "1.2", "start": "2027-05-03", "end": "2027-05-14", "done": 0},
            {"id": "1.2.2", "name": "Short", "parent": "1.2", "start": "2027-05-03", "end": "2027-05-04", "done": 50}])
        m = P.build_model(plan)
        # leaves: 1 + 10 + 2 days; done (1*100 + 10*0 + 2*50) / 13; the old weight by the nested duration gives 53.8
        self.assertAlmostEqual(m.by_id["1"]["done"], 200 / 13, places=6)
        path = write(self.p("plan.json"), plan)
        out = self.p("p.xlsx")
        self.assertEqual(pm("plan", "build", path, "-o", out).returncode, 0)
        ws = openpyxl.load_workbook(out)["Plan"]
        rows = {t["id"]: 5 + i for i, t in enumerate(m.tasks)}
        for tid in ("1", "1.2"):
            self.assertAlmostEqual(self.evaluate(ws["G%d" % rows[tid]].value, m, rows), m.by_id[tid]["done"], places=6)
        st = pm("status", path, "-o", self.p("s.json"))
        self.assertEqual(st.returncode, 0, st.stdout)
        self.assertAlmostEqual(jl(self.p("s.json"))["facts"]["done_pct"]["value"], round(m.by_id["1"]["done"], 1), places=6)

    def test_example_total_matches_done_pct(self):
        m = P.build_model(P.load(EXAMPLE))
        top = [t for t in m.tasks if t["level"] == 0 and t["summary"]]
        leaves = [t for t in m.tasks if not t["summary"] and not t["milestone"]]
        w = sum(t["dur"] for t in leaves)
        self.assertAlmostEqual(sum(sum(m.by_id[i]["dur"] for i in t["leaves"]) * t["done"] for t in top) / w,
                               sum(t["dur"] * t["done"] for t in leaves) / w, places=6)


class MspCalendarTest(Tmp):
    """12. MSPDI calendar exceptions: one-off, yearly and other recurring ones."""

    def test_exceptions(self):
        def exc(frm, to, typ="", occ=""):
            return ("<Exception><TimePeriod><FromDate>%sT00:00:00</FromDate><ToDate>%sT23:59:00</ToDate></TimePeriod>"
                    "<DayWorking>0</DayWorking><Name>X</Name>%s%s</Exception>" % (
                        frm, to, "<Type>%s</Type>" % typ if typ else "", "<Occurrences>%s</Occurrences>" % occ if occ else ""))
        wd = "".join("<WeekDay><DayType>%d</DayType><DayWorking>%d</DayWorking></WeekDay>" % (i, 2 <= i <= 6) for i in range(1, 8))
        xml = ('<Project xmlns="http://schemas.microsoft.com/project"><Title>T</Title><CalendarUID>1</CalendarUID><Calendars>'
               '<Calendar><UID>1</UID><IsBaseCalendar>1</IsBaseCalendar><WeekDays>%s</WeekDays><Exceptions>%s</Exceptions></Calendar>'
               '</Calendars><Tasks><Task><UID>1</UID><Name>A</Name><OutlineLevel>1</OutlineLevel>'
               '<Start>2027-03-01T08:00:00</Start><Finish>2028-03-03T17:00:00</Finish></Task></Tasks></Project>'
               % (wd, exc("2027-03-02", "2027-03-03", "1", "1") + exc("2027-05-03", "2027-05-03", "7") +
                  exc("2027-06-07", "2027-06-07", "3", "5")))
        path = self.p("c.xml")
        with open(path, "w", encoding="utf-8") as f:
            f.write(xml)
        plan, rep = plan_msp.read_mspdi(path)
        self.assertEqual(plan["calendar"]["holidays"], ["2027-03-02", "2027-03-03", "2027-05-03", "2028-05-03"])
        warns = [w for w in rep.lines() if w.startswith("WARN")]
        self.assertEqual(len(warns), 1)
        self.assertIn("2027-06-07", warns[0])


class CsvDatesTest(Tmp):
    """14. CSV dates "03/04/2027": M/D if somewhere the second number is above 12; otherwise D.M with a warning."""

    def imp(self, rows):
        path = self.p("x.csv")
        with open(path, "w", encoding="utf-8") as f:
            f.write("ID;Task;Start;End\n" + "".join("%d;Task %d;%s;%s\n" % (i, i, a, b) for i, (a, b) in enumerate(rows, 1)))
        r = pm("plan", "import", path, "-o", self.p("p.json"))
        return r.stdout, [(t["start"], t["end"]) for t in jl(self.p("p.json"))["tasks"]]

    def test_month_first_when_second_number_over_12(self):
        out, got = self.imp([("04/13/2027", "04/20/2027"), ("05/03/2027", "05/04/2027")])
        self.assertEqual(got, [("2027-04-13", "2027-04-20"), ("2027-05-03", "2027-05-04")])
        self.assertNotIn("ambiguous", out)

    def test_day_first_when_first_number_over_12(self):
        out, got = self.imp([("13/04/2027", "20/04/2027"), ("03/05/2027", "04/05/2027")])
        self.assertEqual(got[1], ("2027-05-03", "2027-05-04"))
        self.assertNotIn("ambiguous", out)

    def test_ambiguous_warns_and_takes_day_first(self):
        out, got = self.imp([("03/04/2027", "05/04/2027")])
        self.assertEqual(got, [("2027-04-03", "2027-04-05")])
        self.assertRegex(out, r"WARN .*ambiguous")


class ControlCharsTest(Tmp):
    """17. Control characters do not get into docx and MSPDI XML."""

    def test_docx_and_mspdi_stay_valid_xml(self):
        import docx_out
        docx = self.p("a.docx")
        docx_out.write_docx(docx, [("h1", "Heading\x01"), ("p", "text\x0b with \x1f junk"), ("ul", ["item\x00"])],
                            "pm-kit:mom:x", "Title\x08")
        with zipfile.ZipFile(docx) as z:
            for name in ("word/document.xml", "docProps/core.xml"):
                ET.fromstring(z.read(name))
            self.assertNotIn("\x01", z.read("word/document.xml").decode("utf-8"))
        self.assertEqual(docx_out.marker_of(docx), "pm-kit:mom:x")
        self.assertTrue(docx_out.pristine(docx))
        m = P.build_model(small_plan([{"id": "1", "name": "Name\x0cwith junk", "owner": "O\x01", "start": "2027-05-03",
                                      "end": "2027-05-07"}]))
        xml = self.p("p.xml")
        plan_msp.write_mspdi(m, xml, "plan.json")
        ET.parse(xml)
        self.assertEqual(plan_msp.read_mspdi(xml)[0]["tasks"][0]["name"], "Namewith junk")
        self.assertTrue(plan_msp.pristine(xml))


class FiguresTest(Tmp):
    """10, 13. Slide numbers: from with a file, small numbers, identifier column, CSV encoding."""

    def spec(self, **kw):
        with open(self.p("t.csv"), "w", encoding="utf-8") as f:
            f.write("ID,Task,Hours\n5,First,120\n6,Second,340\n")
        d = {"sources": ["t.csv"], "slides": [{"title": "Totals", "blocks": [{"type": "text", "text": "Hours 120 and 340"}]}]}
        d.update(kw)
        return d

    def test_from_json_checked_against_file(self):  # 10a
        write(self.p("status.json"), {"facts": {"done_pct": {"value": 62.5}}, "lists": {"slipped": [{"days": 3}]}})
        ok = {"a": {"number": 62.5, "from": "status.json: facts.done_pct"},
              "b": {"number": 3, "from": "status.json: lists.slipped[0].days"}}
        r, _ = deck_build(self.spec(data=ok), self.tmp)
        self.assertIn("errors 0, warnings 0", r.stdout, r.stdout)
        bad = {"a": {"number": 61, "from": "status.json: facts.done_pct"}}
        r, _ = deck_build(self.spec(data=bad), self.tmp)
        self.assertIn("ERR", r.stdout)
        self.assertIn("does not match", r.stdout)
        for ref in ("nofile.json: facts.x", "status.json: facts.nokey"):
            r, _ = deck_build(self.spec(data={"a": {"number": 1, "from": ref}}), self.tmp)
            self.assertRegex(r.stdout, r"WARN data\.a")
            self.assertEqual(r.returncode, 0, r.stdout)

    def test_small_numbers_checked_in_kpi_and_title_only(self):  # 10b
        spec = self.spec(slides=[
            {"title": "Totals: 7", "blocks": [
                {"type": "kpi", "value": "7", "label": "Metric"},
                {"type": "text", "text": "Noticed 7 nuances"}]}])
        r, _ = deck_build(spec, self.tmp)
        warned = re.findall(r'WARN (\S+): number "7"', r.stdout)
        self.assertEqual(sorted(warned), ["slides[0].blocks[0].value", "slides[0].title"])

    def test_trace_counts_matches_and_warns_on_identifier_column(self):  # 10c
        spec = self.spec(slides=[{"title": "Totals", "blocks": [{"type": "kpi", "value": "6", "label": "Hours"},
                                                               {"type": "text", "text": "Hours 340"}]}])
        r, _ = deck_build(spec, self.tmp)
        self.assertRegex(r.stdout, r'WARN slides\[0\]\.blocks\[0\]\.value: number "6".*identifier column')
        self.assertNotIn('number "340"', r.stdout)
        write(self.p("s.json"), spec)
        t = run(DECK, "trace", self.p("s.json"))
        self.assertRegex(t.stdout, r'"340" - t\.csv!C3; cells and numbers matched: 1')
        self.assertRegex(t.stdout, r'"6" - .*WARNING')

    def test_month_before_number_is_a_date(self):  # MONTH_BEFORE_RE ported
        for text, skipped in (("Due Jun 30", True), ("Due 30 June", True), ("Due 30 июня", True),
                              ("Marketing 50 items", False)):
            f = figures.scan(text)
            self.assertEqual(f[-1][4] is not None, skipped, text)

    def test_non_utf8_csv(self):  # 13
        with open(self.p("w.csv"), "wb") as f:
            f.write("Name,Amount\nСевер,120\n".encode("cp1251"))  # Cyrillic bytes are not valid UTF-8
        spec = {"data": {"x": {"csv": "w.csv", "op": "sum", "col": "Amount"}},
                "slides": [{"title": "Totals", "blocks": [{"type": "text", "text": "Total {x}"}]}]}
        r, _ = deck_build(spec, self.tmp)
        self.assertIn("CSV UTF-8", r.stdout)
        self.assertNotIn("Traceback", r.stdout + r.stderr)


class DocsTest(unittest.TestCase):
    def test_fact_names_in_design_exist_in_status(self):  # 18
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "docs", "DESIGN.md"), encoding="utf-8") as f:
            design = f.read()
        with open(os.path.join(root, "skills", "pm-kit", "scripts", "status.py"), encoding="utf-8") as f:
            status = f.read()
        facts = set(re.findall(r'fact\("(\w+)"', status))
        self.assertNotIn("late_count", design)
        for name in ("done_pct", "tasks_late"):
            self.assertIn(name, facts)
            self.assertIn(name, design)


if __name__ == "__main__":
    unittest.main()
