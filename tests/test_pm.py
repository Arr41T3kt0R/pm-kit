"""Self-check of the pm-kit engine: python3 -m unittest discover -s tests"""
import datetime, json, os, shutil, subprocess, sys, tempfile, unittest

HERE = os.path.dirname(os.path.abspath(__file__))
KIT = os.path.join(os.path.dirname(HERE), "skills", "pm-kit")
PM = os.path.join(KIT, "scripts", "pm.py")
EXAMPLE = os.path.join(KIT, "examples", "plan.json")
ENV = dict(os.environ, PM_KIT_NO_RECALC="1")  # do not start Excel or LibreOffice in tests


def pm(*args, env=None):
    return subprocess.run([sys.executable, PM] + [str(a) for a in args], capture_output=True, text=True, encoding="utf-8",
                          env=env or ENV)


def jl(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def write(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    return path


def tasks_of(plan):
    """Tasks by id in a comparable form: empty done and milestone are reduced to defaults."""
    out = {}
    for t in plan["tasks"]:
        out[t["id"]] = {"name": t["name"], "parent": t.get("parent"), "owner": t.get("owner", ""),
                        "start": t.get("start"), "end": None if t.get("milestone") else t.get("end"),
                        "milestone": bool(t.get("milestone")), "done": t.get("done") or 0,
                        "baseline": t.get("baseline"),
                        "after": sorted((a, 0) if isinstance(a, str) else (a["id"], a["lag"]) for a in t.get("after", []))}
    return out


def leaves(d):
    """The script computes summary tasks, so only leaves and milestones are compared; for summaries only the structure."""
    kids = {v["parent"] for v in d.values()}
    return {k: ({f: v[f] for f in ("name", "parent", "owner")} if k in kids else v) for k, v in d.items()}


class PmTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)
        self.plan = os.path.join(self.tmp, "plan.json")
        shutil.copy(EXAMPLE, self.plan)
        self.example = jl(EXAMPLE)

    def p(self, name):
        return os.path.join(self.tmp, name)

    def build(self, *extra):
        r = pm("plan", "build", self.plan, "-o", self.p("Plan.xlsx"), *extra)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        return r

    # --- build and xlsx check

    def test_example_builds_and_xlsx_check_has_no_errors(self):
        r = self.build()
        self.assertNotIn("ERR ", r.stdout)
        self.assertIn("Result: errors 0", r.stdout)
        r = pm("xlsx-check", self.p("Plan.xlsx"))
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertNotIn("ERR ", r.stdout)

    def test_xlsx_has_sheets_formulas_marker_and_gantt_rules(self):
        import openpyxl
        self.build()
        wb = openpyxl.load_workbook(self.p("Plan.xlsx"))
        self.assertEqual(wb.sheetnames, ["Plan", "Gantt"])
        self.assertTrue(wb.properties.keywords.startswith("pm-kit:plan:"))
        ws = wb["Plan"]
        self.assertTrue(ws["F7"].value.startswith("=IF(M7=") and "NETWORKDAYS" in ws["F7"].value)
        self.assertEqual(ws["D6"].number_format, "DD.MM.YYYY")
        self.assertEqual(ws["C2"].value, datetime.datetime(2027, 5, 3))  # "Today" above the table
        self.assertGreaterEqual(sum(len(cf.rules) for cf in wb["Gantt"].conditional_formatting), 4)

    def test_rebuild_overwrites_own_file_but_not_foreign(self):
        self.build()
        self.build()
        self.assertFalse(os.path.exists(self.p("Plan_v2.xlsx")))
        other = jl(self.plan)
        other["project"] = "Another project"
        other_path = write(self.p("other.json"), other)
        r = pm("plan", "build", other_path, "-o", self.p("Plan.xlsx"))
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertTrue(os.path.exists(self.p("Plan_v2.xlsx")))
        self.assertIn("not overwriting", r.stdout)

    def test_xlsx_check_compares_with_plan_json(self):
        self.build()
        plan = jl(self.plan)
        plan["tasks"].append({"id": "6", "name": "Extra task", "start": "2027-07-05", "end": "2027-07-06"})
        write(self.plan, plan)
        r = pm("xlsx-check", self.p("Plan.xlsx"))
        self.assertEqual(r.returncode, 1, r.stdout)
        self.assertRegex(r.stdout, r"ERR .*tasks in Excel 11, in plan\.json 12")

    # --- import

    def test_xlsx_import_gives_same_tasks(self):
        self.build()
        r = pm("plan", "import", self.p("Plan.xlsx"), "-o", self.p("back.json"))
        self.assertEqual(r.returncode, 0, r.stdout)
        back = jl(self.p("back.json"))
        self.assertEqual(leaves(tasks_of(back)), leaves(tasks_of(self.example)))
        self.assertEqual(back["calendar"]["holidays"], ["2027-05-10"])

    def test_csv_import_with_owner_done_and_baseline_columns(self):
        csv_path = self.p("p.csv")
        with open(csv_path, "w", encoding="utf-8") as f:
            f.write("Task;Owner;Start;End;% complete;Baseline start;Baseline finish;After;ID\n"
                    "Foundation;Tom Reyes;11.01.2027;29.01.2027;100;11.01.2027;22.01.2027;;1\n"
                    "Walls;Maya Chen;01.02.2027;26.02.2027;50;;;1;2\n")
        r = pm("plan", "import", csv_path, "-o", self.p("c.json"))
        self.assertEqual(r.returncode, 0, r.stdout)
        t = jl(self.p("c.json"))["tasks"]
        self.assertEqual(t[0]["owner"], "Tom Reyes")
        self.assertEqual(t[0]["baseline"], {"start": "2027-01-11", "end": "2027-01-22"})
        self.assertEqual((t[1]["start"], t[1]["done"], t[1]["after"]), ("2027-02-01", 50, ["1"]))

    def test_mspdi_roundtrip_keeps_ids_dates_links_owner_baseline(self):
        self.build("--xml", self.p("Plan.xml"))
        r = pm("plan", "import", self.p("Plan.xml"), "-o", self.p("back.json"))
        self.assertEqual(r.returncode, 0, r.stdout)
        back = jl(self.p("back.json"))
        self.assertEqual(leaves(tasks_of(back)), leaves(tasks_of(self.example)))
        self.assertEqual(back["people"]["Maya Chen"], {"capacity": 1})
        with open(self.p("Plan.xml"), encoding="utf-8") as f:
            xml = f.read()
        for needle in ("<ConstraintType>4</ConstraintType>", "<LinkLag>4800</LinkLag>", "<Baseline>",
                       "<PercentComplete>", "<Milestone>1</Milestone>", "<Assignment>"):
            self.assertIn(needle, xml)

    def test_build_reports_xml_readback(self):
        r = self.build("--xml", self.p("Plan.xml"))
        self.assertIn("read back", r.stdout)

    def test_import_mspdi_fixture(self):
        r = pm("plan", "import", os.path.join(HERE, "plan-mspdi.xml"), "-o", self.p("m.json"))
        self.assertEqual(r.returncode, 0, r.stdout)
        plan = jl(self.p("m.json"))
        by = {t["name"]: t for t in plan["tasks"]}
        self.assertEqual(len(by), 6)
        self.assertEqual(by["North district"]["parent"], by["Stations"]["id"])
        self.assertEqual(by["South district"]["after"], [by["North district"]["id"]])
        self.assertEqual(by["South district"]["done"], 20)
        self.assertTrue(by["Launch"]["milestone"])
        self.assertNotIn("start", by["Stations"])  # the script computes summary dates

    def test_import_gan_fixture(self):
        r = pm("plan", "import", os.path.join(HERE, "plan.gan"), "-o", self.p("g.json"))
        self.assertEqual(r.returncode, 0, r.stdout)
        by = {t["name"]: t for t in jl(self.p("g.json"))["tasks"]}
        self.assertEqual(by["South district"]["after"], [by["North district"]["id"]])
        self.assertEqual(by["North district"]["parent"], by["Stations"]["id"])
        self.assertEqual(by["South district"]["done"], 30)
        self.assertTrue(by["Launch"]["milestone"])

    # --- format check and calculations

    def check_plan(self, tasks, **extra):
        path = write(self.p("bad.json"), dict({"tasks": tasks}, **extra))
        return pm("plan", "check", path)

    def test_check_finds_cycle_unknown_after_and_start_after_end(self):
        r = self.check_plan([
            {"id": "a", "name": "A", "start": "2027-01-11", "end": "2027-01-15", "after": ["b"]},
            {"id": "b", "name": "B", "start": "2027-01-18", "end": "2027-01-22", "after": ["a", "zzz"]},
            {"id": "c", "name": "C", "start": "2027-02-10", "end": "2027-02-01"}])
        self.assertEqual(r.returncode, 1)
        self.assertRegex(r.stdout, r"ERR .*cycle: [ab] → [ab] → [ab]")
        self.assertRegex(r.stdout, r"ERR  tasks\[1\]\.after\[1\]: predecessor \"zzz\" not found")
        self.assertRegex(r.stdout, r"ERR  tasks\[2\]\.end: end 2027-02-01 is before start 2027-02-10")

    def test_check_parent_cycle_duplicate_id_and_leaf_without_dates(self):
        r = self.check_plan([
            {"id": "a", "name": "A", "parent": "b"}, {"id": "b", "name": "B", "parent": "a"},
            {"id": "a", "name": "duplicate", "start": "2027-01-11", "end": "2027-01-12"},
            {"id": "d", "name": "D"}])
        self.assertIn("cycle", r.stdout)
        self.assertIn("already exists", r.stdout)
        self.assertRegex(r.stdout, r"tasks\[3\]: task d has no start and end dates")

    def test_check_ok_on_example(self):
        r = pm("plan", "check", self.plan)
        self.assertEqual(r.returncode, 0, r.stdout)

    def test_critical_path_on_small_plan(self):
        # A (Mon-Fri) -> B (Mon-Wed) is the main chain, C (1 day) is parallel and has slack
        path = write(self.p("cp.json"), {"today": "2027-01-01", "tasks": [
            {"id": "A", "name": "A", "start": "2027-01-11", "end": "2027-01-15"},
            {"id": "B", "name": "B", "start": "2027-01-18", "end": "2027-01-20", "after": ["A"]},
            {"id": "C", "name": "C", "start": "2027-01-11", "end": "2027-01-11"}]})
        r = pm("plan", "show", path)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertRegex(r.stdout, r"Critical path \(the chain to the project end\): A → B\. Project ends 2027-01-20, 8 wd\.")
        row_c = next(l for l in r.stdout.splitlines() if l.startswith("C "))
        self.assertTrue(row_c.rstrip().endswith("7"))  # C slack: 7 working days

    def test_summary_dates_and_percent_come_from_children(self):
        r = pm("plan", "show", self.plan)
        row = next(l for l in r.stdout.splitlines() if l.startswith("1 "))
        self.assertIn("2027-01-11  2027-06-30", row)
        self.assertIn("58%", row)  # (58·100 + 64·20) / 122

    def test_baseline_writes_new_version(self):
        r = pm("plan", "baseline", self.plan)
        self.assertEqual(r.returncode, 0, r.stdout)
        v2 = jl(self.p("plan_v2.json"))
        t = {x["id"]: x for x in v2["tasks"]}
        self.assertEqual(t["2.2"]["baseline"], {"start": "2027-05-03", "end": "2027-06-18"})
        self.assertNotIn("baseline", t["1"])
        self.assertNotIn("baseline", jl(self.plan)["tasks"][5])  # the original is untouched

    # --- xlsx-check and xlsx-compare

    def broken_book(self):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Date", "Amount", "Total"])
        ws.append([datetime.date(2027, 1, 11), 10, "=B2*2"])
        ws.append(["12.01.2027", 20, "=#REF!+1"])
        ws.append(["13.01.2027", "30", "=Missing!A1"])
        path = self.p("broken.xlsx")
        wb.save(path)
        return path

    def test_xlsx_check_finds_ref_text_dates_and_missing_sheet(self):
        r = pm("xlsx-check", self.broken_book())
        self.assertEqual(r.returncode, 1, r.stdout)
        self.assertRegex(r.stdout, r"ERR  Data!C3: the formula has a lost reference #REF!")
        self.assertRegex(r.stdout, r"ERR  Data!C4: reference to sheet \"Missing\" that is not in the workbook")
        self.assertRegex(r.stdout, r"WARN Data!A3: date stored as text \"12\.01\.2027\"")
        self.assertRegex(r.stdout, r"WARN Data!B4: number stored as text \"30\"")

    def test_xlsx_check_error_value_and_blank_row(self):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        ws.append([1, "#DIV/0!"])
        ws.append([None, None])
        ws.append([3, 4])
        wb.save(self.p("e.xlsx"))
        r = pm("xlsx-check", self.p("e.xlsx"))
        self.assertRegex(r.stdout, r"ERR  Sheet!B2: cell error #DIV/0!")
        self.assertRegex(r.stdout, r"WARN Sheet!3: empty rows inside the table")

    def plain_book(self, change=None):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        for row in ([["Task", "Start", "Done"], ["One", datetime.date(2027, 1, 11), 0.5],
                     ["Two", datetime.date(2027, 2, 1), 100]]):
            ws.append(row)
        ws["C2"].number_format = "0%"
        if change:
            ws[change[0]] = change[1]
        wb.save(self.p("a.xlsx"))
        return self.p("a.xlsx")

    def test_xlsx_compare_matches_google_json_with_formatted_strings(self):
        a = self.plain_book()
        export = write(self.p("g.json"), {"Sheet1": [["Task", "Start", "Done"], ["One", "11.01.2027", "50%"],
                                                    ["Two", "01.02.2027", "100"]]})
        r = pm("xlsx-compare", a, export)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn("values match", r.stdout)

    def test_xlsx_compare_finds_single_cell_difference(self):
        a = self.plain_book()
        export = write(self.p("g.json"), {"Sheet1": [["Task", "Start", "Done"], ["One", "12.01.2027", "50%"],
                                                    ["Two", "01.02.2027", "100"]]})
        r = pm("xlsx-compare", a, export)
        self.assertEqual(r.returncode, 1, r.stdout)
        self.assertEqual(len([l for l in r.stdout.splitlines() if l.startswith("ERR")]), 1)
        self.assertIn("Sheet1!B2: Excel has 11.01.2027, the other file has 12.01.2027", r.stdout)

    def test_xlsx_compare_with_csv_and_second_xlsx(self):
        a = self.plain_book()
        csv_path = self.p("a.csv")
        with open(csv_path, "w", encoding="utf-8") as f:
            f.write("Task,Start,Done\nOne,2027-01-11,0.5\nTwo,2027-02-01,100\n")
        self.assertEqual(pm("xlsx-compare", a, csv_path).returncode, 0)
        shutil.copy(a, self.p("b.xlsx"))
        self.assertEqual(pm("xlsx-compare", a, self.p("b.xlsx")).returncode, 0)

    def test_xlsx_compare_ids_are_compared_as_text(self):
        import openpyxl
        wb = openpyxl.Workbook()
        wb.active.append(["ID"])
        wb.active.append(["1.10"])
        wb.save(self.p("i.xlsx"))
        export = write(self.p("i.json"), {"Sheet": [["ID"], ["1.1"]]})
        self.assertEqual(pm("xlsx-compare", self.p("i.xlsx"), export).returncode, 1)

    def test_xlsx_compare_built_plan_with_itself_skips_uncalculated_formulas(self):
        self.build()
        shutil.copy(self.p("Plan.xlsx"), self.p("copy.xlsx"))
        r = pm("xlsx-compare", self.p("Plan.xlsx"), self.p("copy.xlsx"))
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn("not compared", r.stdout)

    @unittest.skipUnless(os.environ.get("PM_KIT_TEST_RECALC"), "recalculation via Excel/LibreOffice: PM_KIT_TEST_RECALC=1")
    def test_recalc_through_office(self):
        self.build()
        env = {k: v for k, v in os.environ.items() if k != "PM_KIT_NO_RECALC"}
        r = pm("xlsx-check", self.p("Plan.xlsx"), env=env)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertRegex(r.stdout, r"recalculated via (Excel|LibreOffice)")

    # --- command line

    def test_cli_help_and_unknown_command(self):
        self.assertEqual(pm().returncode, 0)
        self.assertIn("plan build", pm().stdout)
        r = pm("nonsense")
        self.assertEqual(r.returncode, 2)
        self.assertIn("review", r.stdout)  # commands from modules are listed too

    def test_plan_without_file_is_readable_error(self):
        r = pm("plan", "check", self.p("none.json"))
        self.assertEqual(r.returncode, 1)
        self.assertIn("ERR  plan file not found", r.stdout)


if __name__ == "__main__":
    unittest.main()
