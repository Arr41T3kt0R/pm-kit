"""Self-check of the builder: python3 tests/test_deck.py"""
import json, os, subprocess, sys, tempfile, unittest
from pptx import Presentation

ROOT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "skills", "pptx-deck")
DECK = os.path.join(ROOT, "scripts", "deck.py")


def build(spec, tmp):
    path = os.path.join(tmp, "s.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False)
    out = os.path.join(tmp, "s.pptx")
    r = subprocess.run([sys.executable, DECK, "build", path, "-o", out], capture_output=True, text=True, encoding="utf-8")
    return r, out


class DeckTest(unittest.TestCase):
    def test_example_builds_with_native_tables_and_charts(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "ex.pptx")
            r = subprocess.run([sys.executable, DECK, "build", os.path.join(ROOT, "examples", "example.json"),
                                "-o", out], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            shapes = [sh for s in Presentation(out).slides for sh in s.shapes]
            self.assertTrue(any(sh.has_table for sh in shapes))
            self.assertGreaterEqual(sum(sh.has_chart for sh in shapes), 4)

    def test_overflow_reported_as_error(self):
        spec = {"slides": [{"title": "Lots of text", "blocks": [{"type": "text", "text": "word " * 2000}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, _ = build(spec, tmp)
            self.assertEqual(r.returncode, 1)
            self.assertIn("does not fit", r.stdout)

    def test_bad_series_length_is_explained(self):
        spec = {"slides": [{"title": "T", "blocks": [{"type": "chart", "categories": ["a", "b"],
                                                      "series": [{"name": "x", "values": [1]}]}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, _ = build(spec, tmp)
            self.assertIn("need 2 numbers", r.stdout)

    def test_template_keeps_its_layouts(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl = os.path.join(tmp, "tpl.pptx")
            p = Presentation()
            p.slides.add_slide(p.slide_layouts[0])
            p.save(tpl)
            r, out = build({"template": "tpl.pptx", "slides": [{"title": "T", "blocks": [{"type": "text", "text": "x"}]}]}, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertEqual(len(Presentation(out).slides), 1)


    def test_slide_labels_follow_deck_language(self):
        lanes = [{"name": "%s", "items": [
            {"start": "2027-01", "end": "2027-02", "text": "%s", "status": "done"},
            {"date": "2027-03-10", "text": "%s"}]}]
        for words, expect, absent in (
                (("Станции", "Северный район", "Открытие"), ["I кв. 2027", "янв", "Сделано", "Веха"], "Q1 2027"),
                (("Stations", "North district", "Opening day"), ["Q1 2027", "Jan", "Done", "Milestone"], "кв.")):
            ln = json.loads(json.dumps(lanes) % words)
            spec = {"slides": [{"title": words[1] + " " + words[0], "blocks": [
                {"type": "roadmap", "start": "2027-01", "end": "2027-03", "lanes": ln},
                {"type": "chart", "kind": "column", "categories": ["a"], "series": [{"name": "x", "values": [1.5]}]}]}]}
            with tempfile.TemporaryDirectory() as tmp:
                r, out = build(spec, tmp)
                self.assertEqual(r.returncode, 0, r.stdout)
                texts = [sh.text_frame.text for sh in Presentation(out).slides[0].shapes if sh.has_text_frame]
                for e in expect:
                    self.assertIn(e, texts)
                self.assertFalse(any(absent in t for t in texts))

    def test_project_plans_and_links(self):
        import http.server, shutil, threading
        here = os.path.dirname(os.path.abspath(__file__))
        with tempfile.TemporaryDirectory() as tmp:
            for f in ("plan-mspdi.xml", "plan.gan"):
                shutil.copy(os.path.join(here, f), tmp)
            with open(os.path.join(tmp, "st.csv"), "w", encoding="utf-8") as f:
                f.write("District,Stations\nNorth,60\nSouth,25\n")
            with open(os.path.join(tmp, "login.html"), "w", encoding="utf-8") as f:
                f.write("<html>sign in</html>")
            handler = lambda *a: http.server.SimpleHTTPRequestHandler(*a, directory=tmp)
            srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), handler)
            threading.Thread(target=srv.serve_forever, daemon=True).start()
            url = "http://127.0.0.1:%d/" % srv.server_address[1]
            try:
                spec = {"slides": [
                    {"title": "Roadmap from the project plan", "blocks": [
                        {"type": "roadmap", "start": "2027-01", "end": "2027-07", "csv": "plan-mspdi.xml"}]},
                    {"title": "Gantt chart from the project plan", "blocks": [{"type": "gantt", "csv": "plan.gan"}]},
                    {"title": "Stations and plan from links", "blocks": [
                        {"type": "table", "csv": url + "st.csv"},
                        {"type": "roadmap", "start": "2027-01", "end": "2027-07", "csv": url + "plan-mspdi.xml"}]}]}
                r, out = build(spec, tmp)
                self.assertEqual(r.returncode, 0, r.stdout)
                slides = [[sh.text_frame.text for sh in s.shapes if sh.has_text_frame] for s in Presentation(out).slides]
                for t in ("Stations", "Fleet", "North district", "First batch", "Launch"):
                    self.assertIn(t, slides[0])  # summary tasks become rows, their subtasks become stages
                self.assertIn("South district\nStations", slides[1])  # the parent task is the gray note under the name
                self.assertIn("Fleet", slides[2])
                self.assertTrue(any(sh.has_table for sh in Presentation(out).slides[2].shapes))
                r = subprocess.run([sys.executable, DECK, "extract", url + "login.html"], capture_output=True, text=True, encoding="utf-8")
                self.assertEqual(r.returncode, 1)
                self.assertIn("web page", r.stdout)
                open(os.path.join(tmp, "x.mpp"), "wb").close()
                r = subprocess.run([sys.executable, DECK, "extract", os.path.join(tmp, "x.mpp")], capture_output=True, text=True, encoding="utf-8")
                self.assertIn("XML", r.stdout)
            finally:
                srv.shutdown()
                srv.server_close()

    def test_roadmap_and_gantt(self):
        lanes = [{"name": "Fleet", "items": [
            {"start": "2027-Q1", "end": "2027-Q2", "text": "Stage A", "status": "done"},
            {"start": "2027-Q2", "end": "2027-Q3", "text": "Stage B", "status": "work"},
            {"date": "2027-09-15", "text": "Release"}]}]
        tasks = [{"name": "Task", "start": "2026-06", "end": "2026-07-15", "status": "late"}]
        spec = {"slides": [{"title": "R", "blocks": [{"type": "roadmap", "today": "2027-04-01", "lanes": lanes}]},
                           {"title": "G", "blocks": [{"type": "gantt", "tasks": tasks}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            texts = [sh.text_frame.text for s in Presentation(out).slides for sh in s.shapes if sh.has_text_frame]
            for t in ("Stage A", "Stage B", "Release", "Q1 2027", "Jun", "Delayed"):
                self.assertIn(t, texts)

    def test_roadmap_overflow_and_bad_status(self):
        lanes = [{"name": "Row %d" % i, "items": [{"start": "2027-01", "end": "2027-03"}]} for i in range(60)]
        bad = [{"name": "x", "items": [{"start": "2027-01", "end": "2027-02", "status": "finished"}]}]
        spec = {"slides": [{"title": "R", "blocks": [{"type": "roadmap", "lanes": lanes}]},
                           {"title": "R", "blocks": [{"type": "roadmap", "lanes": bad}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, _ = build(spec, tmp)
            self.assertEqual(r.returncode, 1)
            self.assertIn("roadmap does not fit", r.stdout)
            self.assertIn("unknown status \"finished\"", r.stdout)

    def test_dark_section_and_label(self):
        spec = {"slides": [{"type": "section", "number": "01", "title": "Section"}, {"title": "T", "blocks": [
            {"type": "text", "text": "a"}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            from PIL import Image
            png = os.path.join(tmp, "label.png")
            Image.new("RGB", (40, 10), "red").save(png)
            theme = os.path.join(tmp, "theme.json")
            with open(theme, "w") as f:
                json.dump({"label": {"path": png}}, f)
            r, out = build(dict(spec, theme=theme), tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            slides = list(Presentation(out).slides)
            self.assertEqual(str(slides[0].background.fill.fore_color.rgb), "1B1D22")
            for s in slides:
                self.assertTrue(any(sh.shape_type == 13 for sh in s.shapes), "no label")
            r, out = build(spec, tmp)  # the default theme has no label: no picture
            self.assertFalse(any(sh.shape_type == 13 for s in Presentation(out).slides for sh in s.shapes))


    def make_template(self, tmp):
        from lxml import etree
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        p = Presentation()
        part = p.slide_masters[0].part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob)
        el = root.find(".//" + a + "accent1")
        for ch in list(el):
            el.remove(ch)
        etree.SubElement(el, a + "srgbClr", val="EF3124")
        root.find(".//" + a + "minorFont/" + a + "latin").set("typeface", "Calibri")
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        for t in ("First", "Second", "Third"):
            s = p.slides.add_slide(p.slide_layouts[1])
            s.shapes.title.text = t
            s.placeholders[1].text = "Revenue 42 m"
        path = os.path.join(tmp, "Report.pptx")
        p.save(path)
        return path

    def test_template_colors_and_font(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl = self.make_template(tmp)
            spec = {"template": tpl, "slides": [{"title": "T", "blocks": [{"type": "kpi", "value": "1", "tone": "blue"}]}]}
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            runs = [r for sh in Presentation(out).slides[0].shapes if sh.has_text_frame
                    for p in sh.text_frame.paragraphs for r in p.runs if r.text == "1"]
            self.assertEqual(runs[0].font.name, "Calibri")
            self.assertEqual(str(runs[0].font.color.rgb), "EF3124")

    def test_edit_keeps_original_and_bumps_version(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = self.make_template(tmp)
            edits = os.path.join(tmp, "e.json")
            with open(edits, "w", encoding="utf-8") as f:
                json.dump({"edits": [{"op": "replace", "find": "42", "to": "45"},
                                     {"op": "delete", "slide": 2},
                                     {"op": "move", "slide": 3, "after": 0},
                                     {"op": "add", "after": 1, "slide": {"title": "New", "blocks": [
                                         {"type": "text", "text": "a"}]}}]}, f, ensure_ascii=False)
            run = lambda: subprocess.run([sys.executable, DECK, "edit", src, edits], capture_output=True, text=True, encoding="utf-8")
            r = run()
            self.assertEqual(r.returncode, 0, r.stdout)
            r2 = run()
            self.assertEqual(r2.returncode, 0, r2.stdout)
            self.assertTrue(os.path.isfile(os.path.join(tmp, "Report_v3.pptx")))
            titles = [s.shapes.title.text if s.shapes.title is not None else "new"
                      for s in Presentation(os.path.join(tmp, "Report_v2.pptx")).slides]
            self.assertEqual(titles, ["Third", "First", "new"])
            self.assertIn("Revenue 42", [sh.text_frame.text for sh in Presentation(src).slides[0].shapes
                                          if sh.has_text_frame][1])

    def test_edit_error_saves_nothing(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = self.make_template(tmp)
            edits = os.path.join(tmp, "e.json")
            with open(edits, "w", encoding="utf-8") as f:
                json.dump({"edits": [{"op": "cell", "slide": 1, "shape": 2, "row": 1, "col": 1, "text": "x"}]}, f)
            r = subprocess.run([sys.executable, DECK, "edit", src, edits], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 1)
            self.assertIn("is not a table", r.stdout)
            self.assertFalse(os.path.exists(os.path.join(tmp, "Report_v2.pptx")))

    def test_edit_block_copy_hide_pick(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "ex.pptx")
            subprocess.run([sys.executable, DECK, "build", os.path.join(ROOT, "examples", "example.json"), "-o", out],
                           capture_output=True, text=True, encoding="utf-8")
            other = self.make_template(tmp)
            chart_id = next(sh.shape_id for sh in Presentation(out).slides[1].shapes if sh.has_chart)
            edits = os.path.join(tmp, "e.json")
            with open(edits, "w", encoding="utf-8") as f:
                json.dump({"edits": [
                    {"op": "block", "slide": 2, "instead_of": chart_id,
                     "block": {"type": "table", "columns": ["a", "b"], "rows": [["1", "2"]]}},
                    {"op": "copy", "slide": 2, "after": 2},
                    {"op": "copy", "from": other, "slide": 1, "after": 8},
                    {"op": "hide", "slide": 3},
                    {"op": "notes", "slide": "all", "text": ""}]}, f, ensure_ascii=False)
            r = subprocess.run([sys.executable, DECK, "edit", out, edits], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            slides = list(Presentation(os.path.join(tmp, "ex_v2.pptx")).slides)
            self.assertEqual(len(slides), 10)
            self.assertEqual(sum(sh.has_table for sh in slides[1].shapes), 2)
            self.assertEqual(sum(sh.has_chart for sh in slides[1].shapes), 0)
            self.assertEqual(sum(sh.has_table for sh in slides[2].shapes), 2)
            self.assertEqual(slides[3]._element.get("show"), "0")
            self.assertIn("Revenue 42", " ".join(sh.text_frame.text for sh in slides[9].shapes if sh.has_text_frame))
            r = subprocess.run([sys.executable, DECK, "pick", os.path.join(tmp, "ex_v2.pptx"), "2,10"],
                               capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertEqual(len(Presentation(os.path.join(tmp, "ex_v2 (slides 2, 10).pptx")).slides), 2)

    def test_roadmap_from_excel_with_links_and_checks(self):
        # Russian input: headers, statuses and the "yes" flag in Russian must keep working
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "План"
            for row in [["№", "Блок", "Задача", "Начало", "Конец", "Статус", "Ключевая", "После"],
                        [1, "А", "Первая задача с очень длинной подписью", "2027-01", "2027-02", "Выполнено", "", ""],
                        [2, "А", "Вторая", "2027-03", "2027-12", "В работе", "да", 1],
                        [3, "Б", "Запуск", "", "2027-02-15", "", "", 2]]:
                ws.append(row)
            wb.save(os.path.join(tmp, "plan.xlsx"))
            r, out = build({"slides": [{"title": "RM", "blocks": [
                {"type": "roadmap", "csv": "plan.xlsx", "sheet": "План", "end": "2027-10"}]}]}, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertIn("long bars", r.stdout)
            self.assertIn("\"Запуск\" starts before", r.stdout)
            text = " ".join(sh.text_frame.text for sh in Presentation(out).slides[0].shapes if sh.has_text_frame)
            self.assertIn("★ Вторая → дек", text)
            self.assertIn("1 — Первая задача", text)
            self.assertIn("Ключевая задача", text)

    def test_gauge_combo_and_total_check(self):
        spec = {"slides": [{"title": "T", "rows": [
            [{"type": "gauge", "items": [{"value": 82, "label": "A"}, {"value": 3, "max": 5, "label": "B"}]},
             {"type": "chart", "kind": "combo", "categories": ["a", "b"],
              "series": [{"name": "x", "values": [1, 2]}, {"name": "y", "values": [5, 6], "line": True, "right": True}]}],
            [{"type": "table", "columns": ["k", "n"], "rows": [["a", 1], ["b", 2], ["Total", 4]], "total": True}]]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertIn("total in column \"n\" = 4, but the sum of rows = 3", r.stdout)
            charts = [sh.chart for sh in Presentation(out).slides[0].shapes if sh.has_chart]
            self.assertEqual(len(charts), 3)
            xml = charts[-1]._chartSpace.xml
            self.assertIn("c:lineChart", xml)
            self.assertIn('c:axPos val="r"', xml)

    def test_bars_scheme_and_framed_column(self):
        spec = {"slides": [{"title": "T", "rows": [
            [{"type": "bars", "direction": "horizontal", "categories": ["a", "b"],
              "series": [{"name": "x", "values": [3, 0], "labels": ["3 h 10 m", None]}], "target": {"value": 2}},
             {"type": "bars", "stacked": True, "categories": ["a", "b"],
              "series": [{"name": "x", "values": [1, 2]}, {"name": "y", "values": [3, 4]}]}],
            [{"type": "scheme", "columns": [[{"id": "a", "title": "A", "items": [{"text": "A1", "mark": True}]}],
                                            [{"id": "b", "title": "B", "items": ["B1", "B2"]}]],
              "links": [{"from": "a", "to": "b", "text": "REST"}], "legend": {"mark": "Observed"}},
             {"type": "table", "columns": ["k", {"text": "n", "frame": True}],
              "rows": [["a", 1], {"divider": True, "cells": ["b", 2]}]}]]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertNotIn("WARN", r.stdout)
            texts = [sh.text_frame.text for sh in Presentation(out).slides[0].shapes if sh.has_text_frame]
            for t in ("3 h 10 m", "6", "A1", "B2", "REST", "Observed"):
                self.assertIn(t, texts)
            self.assertNotIn("0", texts)  # a zero bar has no label
            bad = dict(spec)
            bad["slides"] = [{"title": "T", "rows": [[{"type": "scheme", "columns": [[{"title": "A"}]],
                                                       "links": [{"from": "A", "to": "Z"}]}]]}]
            r, _ = build(bad, tmp)
            self.assertNotEqual(r.returncode, 0)
            self.assertIn("no group with this id", r.stdout)


    def test_scheme_without_limits_and_many_gauges(self):
        cols = [[{"id": "g%d" % i, "title": "Group %d" % i, "items": ["System-%d-%d" % (i, k) for k in range(3)]}]
                for i in range(9)]
        links = [{"from": "g%d" % i, "to": "g%d" % (i + 1)} for i in range(8)]
        links += [{"from": "g0", "to": "g5", "text": "Kafka"}, {"from": "g1", "to": "g7", "text": "JDBC"},
                  {"from": "g8", "to": "g2", "text": "SOAP"}, {"from": "g3", "to": "g6"}]
        spec = {"slides": [{"title": "T", "rows": [[{"type": "scheme", "columns": cols, "links": links}]]},
                           {"title": "T", "rows": [[{"type": "gauge",
                                                     "items": [{"value": 10 * i, "label": str(i)} for i in range(8)]}]]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertNotIn("ERR", r.stdout)
            prs = Presentation(out)
            texts = [sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame]
            for t in ("Group 8", "Kafka", "JDBC", "SOAP"):
                self.assertIn(t, texts)
            self.assertEqual(sum(1 for sh in prs.slides[1].shapes if sh.has_chart), 8)

    def test_scheme_three_bands_use_left_corridor(self):
        sys.path.insert(0, os.path.join(ROOT, "scripts"))
        import contextlib, io
        import deck
        cols = [[{"id": "g%d" % i, "title": "G%d" % i, "items": ["S%d" % i]}] for i in range(9)]
        links = [{"from": "g0", "to": "g8", "text": "across a band"}, {"from": "g7", "to": "g1"},
                 {"from": "g2", "to": "g4"}]
        spec = {"slides": [{"title": "T", "rows": [[{"type": "scheme", "columns": cols, "links": links}]]}]}
        orig = deck.SchemeBlock.fit
        deck.SchemeBlock.fit = lambda self, inner, avail: (self.set_bands(3), self.grow(inner, avail)[0])[1]
        try:
            with tempfile.TemporaryDirectory() as tmp:
                path, out = os.path.join(tmp, "s.json"), os.path.join(tmp, "s.pptx")
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(spec, f, ensure_ascii=False)
                buf = io.StringIO()
                with contextlib.redirect_stdout(buf):
                    code = deck.main(["deck.py", "build", path, "-o", out])
                self.assertFalse(code, buf.getvalue())
                texts = [sh.text_frame.text for sh in Presentation(out).slides[0].shapes if sh.has_text_frame]
                self.assertIn("across a band", texts)
        finally:
            deck.SchemeBlock.fit = orig


    # ----- edits and versions

    def edit_run(self, src, ops, *extra):
        edits = os.path.join(os.path.dirname(src), "e.json")
        with open(edits, "w", encoding="utf-8") as f:
            json.dump({"edits": ops}, f, ensure_ascii=False)
        return subprocess.run([sys.executable, DECK, "edit", src, edits] + list(extra), capture_output=True, text=True, encoding="utf-8")

    def assert_clean_archive(self, path, slides):
        import zipfile
        names = zipfile.ZipFile(path).namelist()
        self.assertEqual(len(names), len(set(names)), "duplicate part names in the archive")
        self.assertEqual(len(Presentation(path).slides), slides)

    def test_edit_two_moves_and_move_delete_add_chain(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = self.make_template(tmp)
            r = self.edit_run(src, [{"op": "move", "slide": 3, "after": 1}, {"op": "move", "slide": 2, "after": 1}])
            self.assertEqual(r.returncode, 0, r.stdout)
            out = os.path.join(tmp, "Report_v2.pptx")
            self.assert_clean_archive(out, 3)
            self.assertEqual([s.shapes.title.text for s in Presentation(out).slides], ["First", "Third", "Second"])
            r = self.edit_run(src, [{"op": "move", "slide": 3, "after": 1}, {"op": "delete", "slide": 3},
                                    {"op": "add", "after": 1, "slide": {"title": "N", "blocks": [
                                        {"type": "text", "text": "a"}]}}])
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assert_clean_archive(os.path.join(tmp, "Report_v3.pptx"), 3)

    def test_edit_version_guards_and_empty_text(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = self.make_template(tmp)
            open(os.path.join(tmp, "REPORT_v5.PPTX"), "w").close()  # different case and extension, the number is still taken
            r = self.edit_run(src, [{"op": "text", "slide": 1, "shape": 2, "text": []}])
            self.assertEqual(r.returncode, 0, r.stdout)
            out = os.path.join(tmp, "Report_v6.pptx")
            self.assertTrue(os.path.isfile(out), os.listdir(tmp))
            tx = Presentation(out).slides[0].placeholders[1]._element.txBody
            self.assertGreaterEqual(len(tx.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}p")), 1)
            r = self.edit_run(src, [{"op": "hide", "slide": 1}], "-o", src)
            self.assertEqual(r.returncode, 1)
            self.assertIn("same as the source file", r.stdout)
            r = self.edit_run(src, [{"op": "hide", "slide": 1}], "-o")
            self.assertEqual(r.returncode, 1)
            self.assertNotIn("Traceback", r.stderr)

    def test_edit_bad_ops_have_no_traceback(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = self.make_template(tmp)
            r = self.edit_run(src, [{"op": "text", "slide": 1, "shape": 2, "text": 5}, {"op": "chart", "slide": 1,
                              "shape": 2, "categories": 1, "series": 2}, {"op": "move", "slide": "x", "after": []},
                              "a row", None])
            self.assertEqual(r.returncode, 1)
            self.assertNotIn("Traceback", r.stderr)
            bad = os.path.join(tmp, "x.pptx")
            with open(bad, "w") as f:
                f.write("not a presentation")
            for args in (["show", bad], ["edit", src], ["edit", src, os.path.join(tmp, "missing.json")]):
                r = subprocess.run([sys.executable, DECK] + args, capture_output=True, text=True, encoding="utf-8")
                self.assertEqual(r.returncode, 1, args)
                self.assertNotIn("Traceback", r.stderr)

    # ----- build: where the result is written

    def test_rebuild_same_spec_overwrites_but_foreign_file_and_template_stay(self):
        spec = {"slides": [{"title": "T", "blocks": [{"type": "text", "text": "x"}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            r, _ = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertEqual(sorted(os.listdir(tmp)), ["s.json", "s.pptx"])  # a rebuild does not create _v2
            other = os.path.join(tmp, "other.json")
            with open(other, "w", encoding="utf-8") as f:
                json.dump(spec, f)
            r = subprocess.run([sys.executable, DECK, "build", other, "-o", out], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertIn("s_v2.pptx", r.stdout)
            self.assertIn("INFO", r.stdout)
            self.assertTrue(os.path.isfile(os.path.join(tmp, "s_v2.pptx")))
            subprocess.run([sys.executable, DECK, "build", other, "-o", out], capture_output=True, text=True, encoding="utf-8")
            self.assertFalse(os.path.exists(os.path.join(tmp, "s_v3.pptx")))  # a rebuild writes to its own _v2
            tpl = os.path.join(tmp, "tpl.pptx")
            Presentation().save(tpl)
            with open(tpl, "rb") as f:
                before = f.read()
            r, _ = build({"template": "tpl.pptx", "slides": spec["slides"]}, tmp)
            r = subprocess.run([sys.executable, DECK, "build", os.path.join(tmp, "s.json"), "-o", tpl],
                               capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 1)
            self.assertIn("same as the template", r.stdout)
            with open(tpl, "rb") as f:
                self.assertEqual(f.read(), before)

    def test_potx_template(self):
        import zipfile
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "a.pptx")
            Presentation().save(src)
            potx = os.path.join(tmp, "tpl.potx")
            with zipfile.ZipFile(src) as zi, zipfile.ZipFile(potx, "w") as zo:
                for it in zi.infolist():
                    data = zi.read(it.filename)
                    if it.filename == "[Content_Types].xml":
                        data = data.replace(b"presentationml.presentation.main+xml", b"presentationml.template.main+xml")
                    zo.writestr(it, data)
            r, out = build({"template": "tpl.potx", "slides": [{"title": "T", "blocks": [{"type": "text", "text": "x"}]}]},
                           tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertEqual(len(Presentation(out).slides), 1)
            r = subprocess.run([sys.executable, DECK, "extract", potx], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stderr)

    # ----- encodings

    def test_utf16_spec_and_extract_to_file(self):
        spec = {"slides": [{"title": "Привет", "blocks": [{"type": "text", "text": "мир"}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            path, out = os.path.join(tmp, "u.json"), os.path.join(tmp, "u.pptx")
            with open(path, "w", encoding="utf-16") as f:  # with BOM, as PowerShell 5.1 writes it
                json.dump(spec, f, ensure_ascii=False)
            r = subprocess.run([sys.executable, DECK, "build", path, "-o", out], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            dest = os.path.join(tmp, "spec.json")
            r = subprocess.run([sys.executable, DECK, "extract", out, "--spec", "-o", dest], capture_output=True,
                               text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
            with open(dest, encoding="utf-8") as f:
                self.assertIn("Привет", f.read())

    # ----- bad fields give ERR instead of a traceback

    def test_bad_spec_fields_give_err_not_traceback(self):
        def one(block, **slide):
            return {"slides": [dict({"title": "T", "blocks": [block]}, **slide)]}
        txt = {"type": "text", "text": "x"}
        table = {"type": "table", "columns": ["a", "b"], "rows": [[1, 2]]}
        cases = {
            "spec-list": [], "spec-null": None,
            "w string": one(dict(txt, w="2")), "w zero": one(dict(txt, w=0)),
            "h string": {"slides": [{"title": "T", "rows": [{"h": "x", "blocks": [txt]}]}]},
            "h zero": {"slides": [{"title": "T", "rows": [{"h": 0, "blocks": [txt]}]}]},
            "tag number": one(dict(txt, tag=5)), "badge number": one(dict(txt, heading=1, badge=2)),
            "span word": one(dict(table, header_groups=[{"text": "g", "span": "two"}])),
            "column null": one({"type": "table", "columns": [None, "b"], "rows": [[1, 2]]}),
            "header_groups string": one(dict(table, header_groups=["g"])),
            "series not an object": one({"type": "chart", "categories": ["a"], "series": ["x"]}),
            "series number": one({"type": "bars", "series": [1], "categories": ["a"]}),
            "inf": one({"type": "chart", "categories": ["a", "b"],
                        "series": [{"name": "x", "values": [float("inf"), 1]}]}),
            "control character": one({"type": "chart", "categories": ["a"],
                                       "series": [{"name": "a\x01b", "values": [1]}]}),
            "timeline strings": one({"type": "timeline", "items": ["a", "b"]}),
            "image that is not an image": one({"type": "image", "path": "s.json"}),
            "tone list": one(dict(txt, tone=["blue"])), "theme number": dict(one(txt), theme=5),
            "template not pptx": dict(one(txt), template="s.json"), "template number": dict(one(txt), template=3),
            "kpi null": one({"type": "kpi", "value": None}), "block string": one("text"),
            "rows number": {"slides": [{"title": "T", "rows": 5}]}, "slides string": {"slides": "x"},
            "title list": {"slides": [{"title": ["a"], "blocks": [txt]}]},
        }
        with tempfile.TemporaryDirectory() as tmp:
            for name, spec in cases.items():
                path = os.path.join(tmp, "c.json")
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(spec, f, ensure_ascii=False)
                r = subprocess.run([sys.executable, DECK, "build", path, "-o", os.path.join(tmp, "c.pptx")],
                                   capture_output=True, text=True, encoding="utf-8")
                self.assertIn(r.returncode, (0, 1), name)
                self.assertNotIn("Traceback", r.stderr, "%s: %s" % (name, r.stderr))
                if name in ("w string", "w zero", "tone list", "kpi null", "theme number"):
                    self.assertEqual(r.returncode, 1, name)

    def test_none_is_not_printed_as_text(self):
        spec = {"slides": [{"title": "T", "blocks": [{"type": "text", "heading": None, "subtitle": None, "text": "x"}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertFalse(any("None" in sh.text_frame.text for sh in Presentation(out).slides[0].shapes
                                 if sh.has_text_frame))

    def test_pilot_fixes_csv_status_codes_number_replace_footer(self):
        with tempfile.TemporaryDirectory() as tmp:
            with open(os.path.join(tmp, "plan.csv"), "w", encoding="utf-8") as f:
                f.write("Направление,Этап,Начало,Конец,Статус\nА,Шаг,2027-01,2027-03,late\n")
            spec = {"footer": "Footer", "slides": [
                {"title": "T", "blocks": [{"type": "roadmap", "start": "2027-01", "end": "2027-06", "csv": "plan.csv"}]},
                {"title": "Numbers", "blocks": [{"type": "text", "text": ["240 stations", "1240 and 2400"]}]}]}
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            texts = [sh.text_frame.text for sh in Presentation(out).slides[0].shapes if sh.has_text_frame]
            self.assertIn("Отстаёт", texts)  # a status code from the table is not lost; the labels follow the Russian table
            edits = os.path.join(tmp, "e.json")
            with open(edits, "w", encoding="utf-8") as f:
                json.dump({"edits": [{"op": "replace", "find": "240", "to": "252"},
                                     {"op": "add", "after": 2, "slide": {"title": "N", "blocks": [
                                         {"type": "text", "text": "x"}]}}]}, f, ensure_ascii=False)
            r = subprocess.run([sys.executable, DECK, "edit", out, edits], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            p = Presentation(os.path.join(tmp, "s_v2.pptx"))
            body = "\n".join(sh.text_frame.text for sh in p.slides[1].shapes if sh.has_text_frame)
            self.assertIn("252 stations", body)
            self.assertIn("1240 and 2400", body)  # inside other numbers it is not changed
            self.assertIn("Footer", [sh.text_frame.text for sh in p.slides[2].shapes if sh.has_text_frame])
            with open(edits, "w", encoding="utf-8") as f:
                json.dump({"edits": [{"op": "move", "slide": 3, "after": 0}]}, f)
            r = subprocess.run([sys.executable, DECK, "edit", os.path.join(tmp, "s_v2.pptx"), edits],
                               capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            nums = [[sh.text_frame.text for sh in sl.shapes if sh.has_text_frame][-1]
                    for sl in Presentation(os.path.join(tmp, "s_v3.pptx")).slides]
            self.assertEqual(nums, ["1", "2", "3"])  # slide numbers are in order after a move

    def test_roadmap_from_english_csv(self):
        # English headers and English status words are accepted next to the Russian ones
        with tempfile.TemporaryDirectory() as tmp:
            with open(os.path.join(tmp, "plan.csv"), "w", encoding="utf-8") as f:
                f.write("Lane,Stage,Start,End,Status,Key,After,ID\n"
                        "Team A,Design,2027-01,2027-02,Done,,,1\n"
                        "Team A,Build,2027-02,2027-04,In progress,yes,1,2\n"
                        "Team B,Test,2027-04,2027-05,Delayed,,2,3\n"
                        "Team B,Review,2027-05,2027-06,At risk,,,4\n"
                        "Team B,Prepare,2027-03,2027-04,Planned,,,5\n"
                        "Team B,Go-live,,2027-06-15,Ready to launch,,,6\n")
            r, out = build({"slides": [{"title": "T", "blocks": [
                {"type": "roadmap", "start": "2027-01", "end": "2027-06", "csv": "plan.csv"}]}]}, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertNotIn("ERR", r.stdout)
            texts = " ".join(sh.text_frame.text for sh in Presentation(out).slides[0].shapes if sh.has_text_frame)
            for t in ("Design", "Build", "Delayed", "At risk", "In progress", "Done", "Planned"):
                self.assertIn(t, texts)

    def test_edit_remove_takes_whole_block(self):
        spec = {"slides": [{"title": "T", "blocks": [
            {"type": "text", "tone": "blue", "tag": "Action", "heading": "Remove", "text": "Extra block"},
            {"type": "text", "heading": "Keep", "text": "Needed block"}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(spec, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            sid = next(sh.shape_id for sh in Presentation(out).slides[0].shapes
                       if sh.has_text_frame and sh.text_frame.text == "Extra block")
            before = len(Presentation(out).slides[0].shapes)
            edits = os.path.join(tmp, "e.json")
            with open(edits, "w", encoding="utf-8") as f:
                json.dump({"edits": [{"op": "remove", "slide": 1, "shape": sid}]}, f)
            r = subprocess.run([sys.executable, DECK, "edit", out, edits], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout)
            sl = Presentation(os.path.join(tmp, "s_v2.pptx")).slides[0]
            texts = [sh.text_frame.text for sh in sl.shapes if sh.has_text_frame]
            self.assertNotIn("Remove", texts)  # the text, the heading, the tag and the card are all gone
            self.assertNotIn("Action", texts)
            self.assertIn("Needed block", texts)
            self.assertEqual(len(sl.shapes), before - 4)


class FiguresTest(unittest.TestCase):
    CSV = "Region,Quarter,Amount\nNorth,Q1,1200000\nSouth,Q1,800000\nNorth,Q2,500000\n"

    def spec(self, tmp, label, **extra):
        with open(os.path.join(tmp, "b.csv"), "w", encoding="utf-8") as f:
            f.write(self.CSV)
        with open(os.path.join(tmp, "status.json"), "w", encoding="utf-8") as f:  # source for the `from` of the ext number
            json.dump({"facts": {"done_pct": {"value": 62.5}}}, f)
        spec = {"data": {
            "q1": {"csv": "b.csv", "op": "sum", "col": "Amount", "where": {"Quarter": "Q1"}},
            "by": {"csv": "b.csv", "op": "sum", "col": "Amount", "by": "Region"},
            "south": {"csv": "b.csv", "op": "value", "col": "Amount", "where": {"Region": "South"}},
            "share": {"expr": "south / q1 * 100"},
            "ext": {"number": 62.5, "from": "status.json: facts.done_pct"}},
            "slides": [{"title": "Totals: {q1} USD", "blocks": [
                {"type": "kpi", "value": "{share:%}", "label": label},
                {"type": "chart", "kind": "column", "categories": "=by.keys",
                 "series": [{"name": "Amount", "values": "=by"}]}]}]}
        spec.update(extra)
        return spec

    def test_substitution_checks_and_known_numbers(self):
        with tempfile.TemporaryDirectory() as tmp:
            r, out = build(self.spec(tmp, "South: 1.2 million of 2,000,000, share 40%, done 62.5%",
                                     checks=[{"sum": ["by"], "equals": 2500000}]), tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertIn("errors 0, warnings 0", r.stdout)
            shapes = [sh for sh in Presentation(out).slides[0].shapes]
            texts = [sh.text_frame.text for sh in shapes if sh.has_text_frame]
            self.assertTrue(any(t.startswith("Totals: 2\u00a0000\u00a0000") for t in texts), texts)
            self.assertIn("40%", texts)
            chart = next(sh.chart for sh in shapes if sh.has_chart)
            self.assertEqual(list(chart.plots[0].categories), ["North", "South"])
            self.assertEqual(list(chart.plots[0].series[0].values), [1700000, 800000])

    def test_check_mismatch_is_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            r, _ = build(self.spec(tmp, "x", checks=[{"sum": ["by"], "equals": 3000000}]), tmp)
            self.assertEqual(r.returncode, 1, r.stdout)
            self.assertIn("checks[0]", r.stdout)

    def test_unknown_manual_number_warns(self):
        with tempfile.TemporaryDirectory() as tmp:
            r, _ = build(self.spec(tmp, "Growth 45 million"), tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertIn("number \"45 million\" on slide 1 not found", r.stdout)

    def test_query_errors_have_addresses(self):
        with tempfile.TemporaryDirectory() as tmp:
            spec = self.spec(tmp, "{nope}")
            spec["data"]["bad"] = {"csv": "b.csv", "op": "sum", "col": "No such column"}
            spec["data"]["zero"] = {"expr": "q1 / (south - south)"}
            spec["data"]["noorigin"] = {"number": 5}
            r, _ = build(spec, tmp)
            self.assertEqual(r.returncode, 1, r.stdout)
            for part in ("data.bad", "data.zero", "division by zero", "data.noorigin", "say where the number comes from",
                         "slides[0].blocks[0].label"):
                self.assertIn(part, r.stdout)

    def test_no_sources_gives_info_and_trace_prints_origin(self):
        with tempfile.TemporaryDirectory() as tmp:
            r, _ = build({"slides": [{"title": "Totals", "blocks": [{"type": "text", "text": "Revenue 45 million"}]}]}, tmp)
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertIn("INFO sources: slide numbers are not checked", r.stdout)
            self.assertIn("warnings 0", r.stdout)
            r, _ = build(self.spec(tmp, "South: 1.2 million and 45 million"), tmp)
            t = subprocess.run([sys.executable, DECK, "trace", os.path.join(tmp, "s.json")], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(t.returncode, 0, t.stdout)
            self.assertIn("q1 = 2\u00a0000\u00a0000 - sum(Amount) · b.csv", t.stdout)
            self.assertIn("\"1.2 million\" - b.csv!C2", t.stdout)
            self.assertIn("\"45 million\" - not found", t.stdout)
            self.assertIn("status.json: facts.done_pct", t.stdout)

    def test_doughnut_shares_must_sum_to_100(self):
        with tempfile.TemporaryDirectory() as tmp:
            r, _ = build({"slides": [{"title": "Shares", "blocks": [{"type": "chart", "kind": "doughnut",
                          "categories": ["A", "B"], "series": [{"name": "x", "values": [60, 37]}]}]}]}, tmp)
            self.assertEqual(r.returncode, 1, r.stdout)
            self.assertIn("the shares add up to 97 instead of 100%", r.stdout)

    def test_known_scaled_and_negative_calc(self):
        import figures
        k = figures.Known()
        k.add(-0.05, "calc dev_m", calc=True)
        k.add(0.9, "src!A2")
        self.assertTrue(k.matches([(0.05, 2)], 1e6, False))   # «−0,05 млн» при dev_m = −0,05
        self.assertFalse(k.matches([(0.9, 1)], 1e6, False))   # ячейка 0,9 не подтверждает «0,9 млн»

    def test_expr_whitelist(self):
        sys.path.insert(0, os.path.join(ROOT, "scripts"))
        import figures
        self.assertEqual(figures.eval_expr("round((a - b) / b * 100, 1) + abs(-2)", {"a": 12, "b": 10}), 22.0)
        for bad in ("__import__('os')", "a.real", "a ** 2", "[a]", "lambda: 1", "a if b else a", "'x'", "True",
                    "round(a, n=1)", "sum(a)", "a[0]", "a < b"):
            with self.assertRaises(figures.NumError, msg=bad):
                figures.eval_expr(bad, {"a": 1, "b": 2})
        with self.assertRaises(figures.NumError):
            figures.eval_expr("a / 0", {"a": 1})

    def test_text_number_matching(self):
        sys.path.insert(0, os.path.join(ROOT, "scripts"))
        import figures
        k = figures.Known()
        k.add(1200000, "t.csv!C2")
        k.add(0.45, "t.csv!D2")
        k.add(1234, "t.csv!E2")
        texts = [(1, "p", "1.2 million; 45%; 1,234; 2027 year; 15 March; 5 tasks; 99 thousand; #77")]
        bad = [f.raw for f in figures.find_unverified(texts, k)]
        self.assertEqual(bad, ["99 thousand"])
        self.assertEqual(figures.fmt(1234567.891, None, False, "ru"), "1\u00a0234\u00a0568")
        self.assertEqual(figures.fmt(45.25, 1, True, "en"), "45.3%")


if __name__ == "__main__":
    unittest.main()
