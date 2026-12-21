"""Dumping sources to text for a model without vision.

Called as `deck.py extract FILE` or `extract.py FILE`; in full, `deck.py extract FILE [--spec] [--assets DIR] [-o OUT]`; with -o the result is written to a file (UTF-8),
without it, to stdout.
- .pptx: by slide: title, texts, tables and chart data; with --spec a draft spec.json
    for rebuilding in the skill style (pictures are saved to --assets).
- .docx: paragraphs with heading levels and tables (no external libraries).
- .xlsx: sheets as tables (needs openpyxl).
- .pdf: text via pdftotext or pypdf.
- .md, .txt, .csv: as is.
- MS Project XML and GanttProject .gan: the tasks as a table, the same one the roadmap and Gantt blocks read.
FILE can be a link (http, https): it is downloaded first; Google share links are turned into download links.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import zipfile
from xml.etree import ElementTree as ET

MAX_ROWS = 60


def md_table(rows):
    rows = [[str(c if c is not None else "").replace("\n", " ").replace("|", "/") for c in r] for r in rows]
    if not rows:
        return ""
    n = max(len(r) for r in rows)
    rows = [r + [""] * (n - len(r)) for r in rows]
    out = ["| " + " | ".join(rows[0]) + " |", "|" + "---|" * n]
    for r in rows[1:MAX_ROWS]:
        out.append("| " + " | ".join(r) + " |")
    if len(rows) > MAX_ROWS:
        out.append("... %d more rows" % (len(rows) - MAX_ROWS))
    return "\n".join(out)


# ---------------------------------------------------------------- pptx

def iter_shapes(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(sh.shapes)
        else:
            yield sh


def chart_kind(chart):
    name = str(chart.chart_type).split(" ")[0]
    if "DOUGHNUT" in name:
        return "doughnut"
    if "PIE" in name:
        return "pie"
    if "LINE" in name:
        return "line"
    if "AREA" in name:
        return "area"
    base = "bar" if name.startswith("BAR") else "column"
    if "STACKED_100" in name:
        return "percent_" + base
    if "STACKED" in name:
        return "stacked_" + base
    return base


def chart_data(chart):
    plot = chart.plots[0]
    cats = [str(c) for c in plot.categories]
    series = [{"name": s.name, "values": [int(v) if isinstance(v, float) and v.is_integer() else v
                                          for v in s.values]} for s in plot.series]
    return cats, series


def shape_title(slide):
    t = slide.shapes.title
    if t is not None and t.has_text_frame and t.text_frame.text.strip():
        return t, t.text_frame.text.strip()
    # Without a placeholder the title is the top text with the largest font size.
    best = None
    for sh in iter_shapes(slide.shapes):
        if not sh.has_text_frame or not sh.text_frame.text.strip() or sh.top is None:
            continue
        size = max([r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size] or [0])
        key = (-size, sh.top)
        if best is None or key < best[0]:
            best = (key, sh)
    return (best[1], best[1].text_frame.text.strip()) if best else (None, "")


def pptx_dump(path, as_spec, assets):
    import util
    prs = util.open_presentation(path)
    out, spec = [], {"title": os.path.splitext(os.path.basename(path))[0], "slides": []}
    for i, slide in enumerate(prs.slides, 1):
        tshape, title = shape_title(slide)
        out.append("## Slide %d: %s" % (i, title))
        blocks = []
        texts = []
        for sh in sorted(iter_shapes(slide.shapes), key=lambda s: ((s.top or 0), (s.left or 0))):
            if tshape is not None and sh.shape_id == tshape.shape_id:
                continue
            if sh.has_text_frame and sh.text_frame.text.strip():
                paras = [p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip()]
                texts.extend(paras)
            elif getattr(sh, "has_table", False) and sh.has_table:
                rows = [[c.text for c in r.cells] for r in sh.table.rows]
                out.append(md_table(rows))
                blocks.append({"type": "table", "columns": rows[0], "rows": rows[1:]})
            elif getattr(sh, "has_chart", False) and sh.has_chart:
                cats, series = chart_data(sh.chart)
                kind = chart_kind(sh.chart)
                out.append("[chart %s]" % kind)
                out.append(md_table([[""] + [s["name"] for s in series]] +
                                    [[c] + [s["values"][j] for s in series] for j, c in enumerate(cats)]))
                blocks.append({"type": "chart", "kind": kind, "categories": cats, "series": series})
            elif sh.shape_type == 13 and assets:  # picture
                os.makedirs(assets, exist_ok=True)
                name = "slide%d_%s.%s" % (i, sh.shape_id, sh.image.ext)
                with open(os.path.join(assets, name), "wb") as f:
                    f.write(sh.image.blob)
                out.append("[picture %s]" % name)
                blocks.append({"type": "image", "path": os.path.abspath(os.path.join(assets, name))})
        if texts:
            out.append("\n".join("- " + t for t in texts))
            blocks.insert(0, {"type": "text", "text": texts if len(texts) > 1 else texts[0]})
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            out.append("Notes: " + slide.notes_slide.notes_text_frame.text.strip())
        rows = [[b] for b in blocks if b["type"] == "text"]
        rest = [b for b in blocks if b["type"] != "text"]
        sd = {"title": title, "rows": rows + ([rest] if rest else [])}
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            sd["notes"] = slide.notes_slide.notes_text_frame.text.strip()
        spec["slides"].append(sd)
        out.append("")
    if as_spec:
        return json.dumps(spec, ensure_ascii=False, indent=2)
    return "\n".join(out)


# ---------------------------------------------------------------- docx

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def docx_text(el):
    return "".join(t.text or "" for t in el.iter(W + "t"))


def docx_dump(path):
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(W + "body")
    out = []
    for el in body:
        if el.tag == W + "p":
            text = docx_text(el).strip()
            if not text:
                continue
            style = el.find("%spPr/%spStyle" % (W, W))
            sval = style.get(W + "val", "") if style is not None else ""
            lvl = "".join(ch for ch in sval if ch.isdigit())
            if sval.lower().startswith(("heading", "заголовок", "title")) or sval in ("1", "2", "3"):  # "заголовок" is the Russian style name
                out.append("#" * (int(lvl) if lvl else 1) + " " + text)
            elif el.find("%spPr/%snumPr" % (W, W)) is not None:
                out.append("- " + text)
            else:
                out.append(text)
        elif el.tag == W + "tbl":
            rows = [[docx_text(c).strip() for c in tr.findall(W + "tc")] for tr in el.findall(W + "tr")]
            out.append(md_table(rows))
    return "\n\n".join(out)


# ---------------------------------------------------------------- other

def xlsx_dump(path):
    try:
        import openpyxl
    except ImportError:
        from util import ensure
        ensure("openpyxl", "openpyxl>=3.1,<4")
        try:
            import openpyxl
        except ImportError:
            sys.exit("Could not install openpyxl for .xlsx: save the sheet as CSV")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True) if any(c is not None for c in r)]
        out.append("## Sheet: %s\n%s" % (ws.title, md_table(rows)))
    return "\n\n".join(out)


def pdf_dump(path):
    if shutil.which("pdftotext"):
        return subprocess.run(["pdftotext", "-layout", path, "-"], capture_output=True, text=True, check=True).stdout
    try:
        from pypdf import PdfReader
    except ImportError:
        sys.exit("PDF needs pdftotext (poppler) or pypdf: pip install pypdf")
    return "\n\n".join((p.extract_text() or "") for p in PdfReader(path).pages)


def main(args):
    import util
    util.setup_stdio()
    if not args:
        print(__doc__)
        return 2
    path = args[0]
    as_spec = "--spec" in args
    assets = args[args.index("--assets") + 1] if "--assets" in args else None
    dest = None
    if "-o" in args:
        if args.index("-o") + 1 >= len(args):
            print("ERR  a file path is needed after -o, for example -o spec.json")
            return 1
        dest = args[args.index("-o") + 1]
    import sources
    if sources.is_url(path):
        try:
            path = sources.fetch(path)
        except sources.SourceError as e:
            print("ERR  %s" % e)
            return 1
    if not os.path.isfile(path):
        print("ERR  file not found: %s" % path)
        return 1
    ext = os.path.splitext(path)[1].lower()
    if sources.is_project(path):
        try:
            text = md_table(sources.project_rows(path))
        except sources.SourceError as e:
            print("ERR  %s" % e)
            return 1
    elif ext in (".pptx", ".potx"):
        text = pptx_dump(path, as_spec, assets)
    elif ext == ".docx":
        text = docx_dump(path)
    elif ext in (".xlsx", ".xlsm"):
        text = xlsx_dump(path)
    elif ext == ".pdf":
        text = pdf_dump(path)
    elif ext in (".md", ".txt", ".csv", ".tsv", ".json"):
        with open(path, encoding="utf-8-sig") as f:
            text = f.read()
    else:
        print("ERR  format %s is not supported: pptx, docx, xlsx, pdf, md, txt, csv, MS Project XML, gan" % ext)
        return 1
    if dest:  # redirection `>` in PowerShell 5.1 writes UTF-16, so the file is written here
        with open(dest, "w", encoding="utf-8", newline="\n") as f:
            f.write(text + "\n")
        print("OK   written to %s" % dest)
    else:
        print(text)
    return 0


if __name__ == "__main__":
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main(sys.argv[1:]))
