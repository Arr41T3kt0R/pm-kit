"""Editing a finished presentation without rebuilding it: the author's styling stays as it was.

show prints the slides with shape numbers, edit applies a list of edits from JSON and saves
the result next to the source under the next version number (Report.pptx → Report_v2.pptx).
The source file is never changed. If the edits contain an error, nothing is saved,
so that a version number is not spent on a failed attempt.
"""
import copy
import io
import json
import os
import re
import unicodedata

from pptx import Presentation
from pptx.chart.data import CategoryChartData

import deck
from extract import chart_kind, iter_shapes

VERSION_RE = re.compile(r"^(.*?)[ _-]v(\d+)$", re.I)
OPS = ("replace", "text", "cell", "chart", "notes", "block", "add", "copy", "move", "hide", "delete", "font", "remove")
R_ATTRS = ("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id",
           "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed",
           "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link")


def next_version(path):
    """Path of the next version in the same folder: the number is one more than the largest one found."""
    folder, name = os.path.split(os.path.abspath(path))
    stem, ext = os.path.splitext(name)
    m = VERSION_RE.match(stem)
    root, cur = (m.group(1), int(m.group(2))) if m else (stem, 1)
    # macOS returns names in NFD while the command line has NFC; case is ignored on macOS and Windows
    norm = lambda t: unicodedata.normalize("NFC", t).casefold()
    top = cur
    for f in os.listdir(folder):
        fs, fe = os.path.splitext(f)
        mm = VERSION_RE.match(fs)
        if mm and norm(fe) == norm(ext) and norm(mm.group(1)) == norm(root):
            top = max(top, int(mm.group(2)))
    n = top + 1
    while os.path.exists(os.path.join(folder, "%s_v%d%s" % (root, n, ext))):  # a name that listdir did not show
        n += 1
    return os.path.join(folder, "%s_v%d%s" % (root, n, ext))


def reserve_next(path):
    """Takes the next version number atomically: two simultaneous runs cannot overwrite one file."""
    while True:
        out = next_version(path)
        try:
            os.close(os.open(out, os.O_CREAT | os.O_EXCL | os.O_WRONLY))
            return out
        except FileExistsError:
            continue


def kind_of(sh):
    if sh.has_chart:
        return "chart %s" % chart_kind(sh.chart)
    if sh.has_table:
        t = sh.table
        return "table %d×%d" % (len(t.rows), len(t.columns))
    if sh.shape_type == 13:
        return "picture"
    if sh.is_placeholder and sh.placeholder_format.type in (1, 3):  # TITLE, CENTER_TITLE
        return "title" if sh.text_frame.text.strip() else "empty title placeholder"
    if sh.has_text_frame and sh.text_frame.text.strip():
        return "text"
    if sh.is_placeholder and sh.has_text_frame:  # an empty template placeholder can also be filled via text
        return "empty placeholder \"%s\"" % sh.name
    return None


def renumber(prs):
    """Writes the current numbers into slide number fields: PowerPoint recalculates them itself, show and other programs do not."""
    for no, slide in enumerate(prs.slides, 1):
        for fld in slide._element.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}fld"):
            if fld.get("type") == "slidenum":
                for t in fld.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t"):
                    t.text = str(no)


def has_slidenum(sh):
    return any(f.get("type") == "slidenum"
               for f in sh._element.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}fld"))


def show(path):
    prs = Presentation(path)
    print("File: %s · slides: %d · next version: %s"
          % (os.path.basename(path), len(prs.slides), os.path.basename(next_version(path))))
    for no, slide in enumerate(prs.slides, 1):
        print("\n=== Slide %d%s ===" % (no, " (hidden)" if slide._element.get("show") == "0" else ""))
        for sh in iter_shapes(slide.shapes):
            k = kind_of(sh)
            if not k:
                continue
            if sh.has_text_frame and has_slidenum(sh):
                print("[shape %d] slide number — updates itself, do not edit" % sh.shape_id)
                continue
            print("[shape %d] %s" % (sh.shape_id, k))
            if sh.has_table:
                for r, row in enumerate(sh.table.rows, 1):
                    print("   row %d: %s" % (r, " | ".join(c.text.replace("\n", " ") for c in row.cells)))
            elif sh.has_chart:
                ch = sh.chart
                plot = ch.plots[0] if len(ch.plots) else None
                if plot is not None:
                    print("   categories: %s" % json.dumps([str(c) for c in plot.categories], ensure_ascii=False))
                    for s in plot.series:
                        print("   series \"%s\": %s" % (s.name, json.dumps(list(s.values), ensure_ascii=False)))
            elif sh.has_text_frame:
                for i, p in enumerate(sh.text_frame.paragraphs, 1):
                    if p.text.strip():
                        print("   paragraph %d: %s" % (i, p.text))
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            print("[notes] %s" % slide.notes_slide.notes_text_frame.text.replace("\n", " "))
    return 0


class Editor:
    def __init__(self, path, edits_path):
        self.src = path
        self.base = os.path.dirname(os.path.abspath(edits_path))
        self.prs = Presentation(path)
        self.report = deck.Report()
        self.slides = list(self.prs.slides)  # numbers as in show, before any edits
        self.sld_ids = {s.slide_id: el for s, el in zip(self.slides, self.prs.slides._sldIdLst)}
        self.deleted = set()
        self.last_after = {}
        self.builder = None

    # ----- addressing

    def slide(self, op):
        n = op.get("slide")
        if not isinstance(n, int) or not 1 <= n <= len(self.slides):
            raise deck.SpecError("slide must be a slide number from 1 to %d, as in show" % len(self.slides))
        if n in self.deleted:
            raise deck.SpecError("slide %d is already deleted by this same edit" % n)
        return self.slides[n - 1]

    def shape(self, op, need=None):
        sl = self.slide(op)
        for sh in iter_shapes(sl.shapes):
            if sh.shape_id == op.get("shape"):
                if need == "table" and not sh.has_table:
                    raise deck.SpecError("shape %s is not a table" % op.get("shape"))
                if need == "chart" and not sh.has_chart:
                    raise deck.SpecError("shape %s is not a chart" % op.get("shape"))
                if need == "text" and not sh.has_text_frame:
                    raise deck.SpecError("shape %s has no text" % op.get("shape"))
                return sh
        ids = [sh.shape_id for sh in iter_shapes(sl.shapes) if kind_of(sh)]
        raise deck.SpecError("slide %s has no shape %s; available: %s" % (op.get("slide"), op.get("shape"), ids))

    # ----- text with formatting preserved

    @staticmethod
    def set_paragraph(p, text):
        """Whole paragraph text; the formatting is taken from the first run."""
        runs = p.runs
        if not runs:
            p.add_run().text = text
            return
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)

    def set_text(self, tf, value):
        paras = (value if isinstance(value, list) else deck.txt(value).split("\n")) or [""]  # without paragraphs txBody is invalid
        old = list(tf.paragraphs)
        while len(old) < len(paras):  # a new paragraph repeats the formatting of the last one
            el = copy.deepcopy(old[-1]._p)
            old[-1]._p.addnext(el)
            old = list(tf.paragraphs)
        for p, t in zip(old, paras):
            self.set_paragraph(p, str(t))
        for p in old[len(paras):]:
            p._p.getparent().remove(p._p)

    def check_fit(self, sh, slide, where):
        """Warning if the new text probably does not fit the shape by height."""
        if not sh.width or not sh.height:
            return
        size, font = 18.0, None
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size:
                    size = r.font.size.pt
                font = font or r.font.name
            break
        m = deck.Meter(font or "Arial")
        w = sh.width / deck.EMU - 0.2
        h = sum(m.lines(p.text, size, False, w) for p in sh.text_frame.paragraphs) * size * deck.LS / 72
        room = self.room_below(sh, slide)
        if h > room * 1.05:
            self.report.warn(0, where, "text probably does not fit: cut about %d%% "
                             "or move part of it to a new slide via add" % max(5, round((1 - room / h) * 100)))

    def room_below(self, sh, slide):
        """Height up to which the text may grow: up to the shape below, the edge of the surrounding card or the bottom of the slide.

        The text box itself is often smaller than the room under it (this is how the skill builder makes slides),
        so the limit is the neighbouring shapes, not the height of the text box.
        """
        x0, x1, top = sh.left, sh.left + sh.width, sh.top
        limit = self.prs.slide_height
        for o in iter_shapes(slide.shapes):
            if o._element is sh._element or o.width is None or o.top is None:
                continue
            overlaps = o.left < x1 and o.left + o.width > x0
            if o.left <= x0 and o.left + o.width >= x1 and o.top <= top < o.top + o.height:
                limit = min(limit, o.top + o.height)  # the card the text sits in
            elif overlaps and o.top > top + sh.height * 0.5:
                limit = min(limit, o.top)
        return (limit - top) / deck.EMU

    # ----- operations

    def op_replace(self, op, where):
        find, to = str(op.get("find", "")), str(op.get("to", ""))
        if not find:
            raise deck.SpecError("replace needs find (what to find) and to (what to replace with)")
        slides = [self.slide(op)] if "slide" in op else [s for i, s in enumerate(self.slides, 1)
                                                        if i not in self.deleted]
        # a number is not changed inside another number: "240" does not touch "1240" or "2400"
        pat = re.compile(("(?<!\\d)" if find[0].isdigit() else "") + re.escape(find) +
                         ("(?!\\d)" if find[-1].isdigit() else ""))
        n = 0
        for sl in slides:
            frames = []
            for sh in iter_shapes(sl.shapes):
                if sh.has_text_frame:
                    frames.append(sh.text_frame)
                elif sh.has_table:
                    frames += [c.text_frame for row in sh.table.rows for c in row.cells]
            for tf in frames:
                for p in tf.paragraphs:
                    k = len(pat.findall(p.text))
                    if not k:
                        continue
                    n += k
                    if sum(len(pat.findall(r.text)) for r in p.runs) == k:  # the text is not split across runs
                        for r in p.runs:
                            r.text = pat.sub(lambda m: to, r.text)
                    else:
                        self.set_paragraph(p, pat.sub(lambda m: to, p.text))
        if not n:
            raise deck.SpecError("text \"%s\" not found" % find)
        return "replaced: %d" % n

    def op_text(self, op, where):
        sh = self.shape(op, "text")
        if "text" not in op:
            raise deck.SpecError("text needs the text field: a string or a list of paragraphs")
        if has_slidenum(sh):
            raise deck.SpecError("shape %s is a slide number; it updates itself after moving and deleting. "
                                 "Options: remove this edit" % op["shape"])
        self.set_text(sh.text_frame, op["text"])
        self.check_fit(sh, self.slide(op), where)
        return "text of shape %s replaced" % op["shape"]

    def op_cell(self, op, where):
        t = self.shape(op, "table").table
        r, c = op.get("row"), op.get("col")
        if not isinstance(r, int) or not 1 <= r <= len(t.rows):
            raise deck.SpecError("row must be a row number from 1 to %d (row 1 is the header)" % len(t.rows))
        if not isinstance(c, int) or not 1 <= c <= len(t.columns):
            raise deck.SpecError("col must be a column number from 1 to %d" % len(t.columns))
        self.set_text(t.cell(r - 1, c - 1).text_frame, op.get("text", ""))
        return "cell %d×%d" % (r, c)

    def op_chart(self, op, where):
        ch = self.shape(op, "chart").chart
        cats, series = op.get("categories"), op.get("series")
        if not isinstance(cats, list) or not isinstance(series, list) or not series:
            raise deck.SpecError("chart needs categories (a list) and series [{name, values}]")
        data = CategoryChartData()
        data.categories = [str(c) for c in cats]
        for i, s in enumerate(series):
            vals = s.get("values") if isinstance(s, dict) else None
            if not isinstance(vals, list) or len(vals) != len(cats):
                raise deck.SpecError("series[%d].values: need %d numbers, one per category" % (i, len(cats)))
            if not all(isinstance(v, (int, float)) or v is None for v in vals):
                raise deck.SpecError("series[%d].values: numbers only, without %% and spaces" % i)
            data.add_series(str(s.get("name", "Series %d" % (i + 1))), vals)
        ch.replace_data(data)  # series colors and format stay, only the data changes
        return "chart data updated"

    def op_notes(self, op, where):
        if op.get("slide") == "all":  # usually to remove all notes before sending
            for i, s in enumerate(self.slides, 1):
                if i not in self.deleted and s.has_notes_slide:
                    s.notes_slide.notes_text_frame.text = str(op.get("text", ""))
            return "notes of all slides updated"
        self.slide(op).notes_slide.notes_text_frame.text = str(op.get("text", ""))
        return "notes updated"

    def anchor(self, op):
        after = op.get("after")
        if after == 0:
            return None
        return self.slide({"slide": after})

    def place(self, el, op):
        """Puts a slide after the slide after (0 means to the beginning); slides added in a row keep their order."""
        lst = self.prs.slides._sldIdLst
        anchor = self.anchor(op)
        key = op.get("after")
        prev = self.last_after.get(key) if key in self.last_after else (
            None if anchor is None else self.sld_ids[anchor.slide_id])
        lst.remove(el)
        if prev is el or (prev is not None and prev.getparent() is None):
            # the previous insert after the same slide was already moved or deleted: take the anchor again
            prev = None if anchor is None else self.sld_ids[anchor.slide_id]
        if prev is None:
            lst.insert(0, el)
        else:
            prev.addnext(el)
        self.last_after[key] = el

    def op_add(self, op, where):
        if not isinstance(op.get("slide"), dict):
            raise deck.SpecError("add: the slide field is a slide description, as in spec.json: {\"title\", \"blocks\"}")
        if not isinstance(op.get("after"), int):
            raise deck.SpecError("add needs after: the number of the slide to insert after (0 means to the beginning)")
        self.anchor(op)
        before = len(self.prs.slides)
        self.get_builder().build_slide(op["slide"], before + 1, where + ".slide")
        if len(self.prs.slides) == before:
            raise deck.SpecError("slide was not built")
        el = self.prs.slides._sldIdLst[-1]
        self.place(el, op)
        return "slide added after %s" % op["after"]

    def get_builder(self):
        """Block builder in the colors of this presentation; created on the first edit that needs it."""
        if self.builder is None:
            # the label and page numbers are added only if the skill built the presentation: a foreign one has its own styling
            ours = self.made_by_skill()
            spec = {"footer": self.footer_text()} if ours else {"label": False}
            self.builder = deck.Builder(spec, self.base, None, prs=self.prs,
                                        report=self.report)
            self.builder.theme["page_numbers"] = ours
            self.builder.check_font()
        return self.builder

    def footer_text(self):
        """Bottom-left caption from the finished slides, so that an added slide looks like the others."""
        W, H = self.prs.slide_width, self.prs.slide_height
        for slide in self.prs.slides:
            for sh in slide.shapes:
                if sh.has_text_frame and sh.top is not None and sh.top > H - 0.45 * deck.EMU \
                        and sh.left < W / 2 and sh.text_frame.text.strip():
                    return sh.text_frame.text.strip()
        return None

    def free_area(self, sh, slide):
        """Free rectangle under shape sh: the same width, down to the neighbouring shape, the card edge or the bottom of the slide."""
        gap = 0.15 * deck.EMU
        top = sh.top + sh.height + gap
        limit = self.prs.slide_height - 0.35 * deck.EMU
        x0, x1 = sh.left, sh.left + sh.width
        for o in iter_shapes(slide.shapes):
            if o._element is sh._element or o.width is None or o.top is None:
                continue
            if o.left <= x0 and o.left + o.width >= x1 and o.top <= sh.top < o.top + o.height:
                limit = min(limit, o.top + o.height - gap)  # the card the shape sits in
            elif o.left < x1 and o.left + o.width > x0 and o.top >= top - gap:
                limit = min(limit, o.top - gap)
        return [v / deck.EMU for v in (sh.left, top, sh.width, max(0, limit - top))]

    def op_block(self, op, where):
        bd = op.get("block")
        if not isinstance(bd, dict) or bd.get("type") not in deck.BLOCKS:
            raise deck.SpecError("block needs the block field: a block as in spec.json, type: %s" % ", ".join(deck.BLOCKS))
        if ("instead_of" in op) == ("below" in op):
            raise deck.SpecError("give one of two: instead_of, the number of the shape to replace, "
                                 "or below, the number of the shape to put the block under")
        sl = self.slide(op)
        target = self.shape({"slide": op["slide"], "shape": op.get("instead_of", op.get("below"))})
        if "instead_of" in op:
            x, y, w, h = [v / deck.EMU for v in (target.left, target.top, target.width, target.height)]
        else:
            x, y, w, h = self.free_area(target, sl)
        b = self.get_builder()
        b.ctx.slide_no = op["slide"]
        block = deck.BLOCKS[bd["type"]](bd, b.ctx, where + ".block (%s)" % bd["type"])
        need = block.sizes(w)[0]
        if need > h + 0.01:
            raise deck.SpecError("block does not fit: needs %.1f cm of height, %.1f cm free. Shorten the block, "
                                 "put it instead_of another shape or move it to a new slide via add"
                                 % (need * 2.54, h * 2.54))
        if "instead_of" in op:
            target._element.getparent().remove(target._element)
        block.render(sl, x, y, w, h if "instead_of" in op else min(h, block.sizes(w)[1]))
        return "block %s placed %s shape %s" % (bd["type"], "instead of" if "instead_of" in op else "under",
                                                  op.get("instead_of", op.get("below")))

    def op_copy(self, op, where):
        """Copy of a slide from this or another presentation (the from field) after the slide after."""
        if not isinstance(op.get("after"), int):
            raise deck.SpecError("copy needs after: the number of the slide to insert the copy after (0 means to the beginning)")
        self.anchor(op)
        if op.get("from"):
            path = op["from"] if os.path.isabs(op["from"]) else os.path.join(self.base, op["from"])
            if not os.path.isfile(path):
                raise deck.SpecError("file %s not found" % op["from"])
            src_slides = list(Presentation(path).slides)
            n = op.get("slide")
            if not isinstance(n, int) or not 1 <= n <= len(src_slides):
                raise deck.SpecError("slide must be a slide number in %s, from 1 to %d" % (op["from"], len(src_slides)))
            src = src_slides[n - 1]
        else:
            src = self.slide(op)
        copy_slide(src, self.prs, self.report, where)
        self.place(self.prs.slides._sldIdLst[-1], op)
        return "slide %s%s copied after %s" % (op.get("slide"), " from " + op["from"] if op.get("from") else "",
                                                 op["after"])

    def op_hide(self, op, where):
        sl = self.slide(op)
        if op.get("show"):
            sl._element.attrib.pop("show", None)
            return "slide %d is shown again" % op["slide"]
        sl._element.set("show", "0")
        return "slide %d hidden" % op["slide"]

    def op_font(self, op, where):
        """One font for the whole presentation: theme, master and all explicitly set run fonts."""
        name = op.get("name")
        if not isinstance(name, str) or not name.strip():
            raise deck.SpecError("font needs name, the font name, for example \"Styrene A\"")
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        from lxml import etree
        n = 0
        for master in self.prs.slide_masters:
            part = master.part.part_related_by(RT.THEME)
            root = etree.fromstring(part.blob)
            for kind in ("majorFont", "minorFont"):
                latin = root.find(".//" + deck.A_NS + kind + "/" + deck.A_NS + "latin")
                if latin is not None:
                    latin.set("typeface", name)
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        parts = [s for i, s in enumerate(self.slides, 1) if i not in self.deleted] + list(self.prs.slide_masters)
        parts += [l for m in self.prs.slide_masters for l in m.slide_layouts]
        for sl in parts:
            for el in sl._element.iter(deck.A_NS + "latin"):
                if not el.get("typeface", "").startswith("+"):  # "+mn-lt" already refers to the theme
                    el.set("typeface", name)
                    n += 1
        if not deck.Meter(name).exact:
            self.report.warn(0, where, "font \"%s\" is not installed on this computer: PowerPoint will show it only where "
                                       "it is installed" % name)
        return "font %s, places replaced: %d" % (name, n)

    def op_move(self, op, where):
        sl = self.slide(op)
        if not isinstance(op.get("after"), int):
            raise deck.SpecError("move needs after: the number of the slide to put it after (0 means to the beginning)")
        if op["after"] == op["slide"]:
            raise deck.SpecError("a slide cannot be put after itself")
        self.place(self.sld_ids[sl.slide_id], op)
        return "slide %d moved" % op["slide"]

    def op_remove(self, op, where):
        """Removes a whole block from the slide: the card the shape sits in and everything inside it.

        A shape without a card (title, background picture) is removed alone. The freed space
        stays empty: the script does not recalculate the slide layout.
        """
        sl = self.slide(op)
        ids = op.get("shape")
        ids = ids if isinstance(ids, list) else [ids]
        if not ids or not all(isinstance(i, int) for i in ids):
            raise deck.SpecError("remove needs shape: a shape number from show or a list of numbers")
        W, H = self.prs.slide_width, self.prs.slide_height
        top = [sh for sh in sl.shapes if sh.width is not None and sh.top is not None]

        def inside(a, b, pad=0.02 * deck.EMU):
            return (a.left >= b.left - pad and a.top >= b.top - pad and a.left + a.width <= b.left + b.width + pad
                    and a.top + a.height <= b.top + b.height + pad)

        gone = set()
        for i in ids:
            sh = self.shape(dict(op, shape=i))
            el = sh._element
            while el.getparent() is not None and el.getparent().tag != sl.shapes._spTree.tag:
                el = el.getparent()  # the shape is inside a group: remove the group
            target = next((t for t in top if t._element is el), sh)
            if target.has_text_frame and has_slidenum(target):
                raise deck.SpecError("shape %s is a slide number; it must not be removed" % i)
            cards = [t for t in top if t is not target and not t.has_chart and not t.has_table
                     and t.shape_type != 13 and not (t.has_text_frame and t.text_frame.text.strip())
                     and t.width * t.height < 0.6 * W * H and inside(target, t)]
            card = min(cards, key=lambda t: t.width * t.height, default=None)
            for t in ([card] + [x for x in top if inside(x, card)]) if card is not None else [target]:
                if id(t._element) not in gone and t._element.getparent() is not None:
                    gone.add(id(t._element))
                    t._element.getparent().remove(t._element)
        return "shapes removed: %d, the space on the slide is left empty" % len(gone)

    def op_delete(self, op, where):
        sl = self.slide(op)
        el = self.sld_ids[sl.slide_id]
        self.prs.part.drop_rel(el.rId)
        el.getparent().remove(el)
        self.deleted.add(op["slide"])
        return "slide %d deleted" % op["slide"]

    def made_by_skill(self):
        """Sign of a skill presentation: the build marker in the file properties, or the label picture from the skill theme on the first slide."""
        if (self.prs.core_properties.comments or "").startswith("pptx-deck:"):  # build marker: works without a theme label
            return True
        theme = deck.load_theme("default", self.base)
        path = os.path.join(deck.ROOT, (theme.get("label") or {}).get("path", ""))
        if not os.path.isfile(path) or not self.slides:
            return False
        with open(path, "rb") as f:
            blob = f.read()
        return any(sh.shape_type == 13 and sh.image.blob == blob for sh in self.slides[0].shapes)

    def run(self, edits, out):
        ops = edits.get("edits") if isinstance(edits, dict) else edits
        if not isinstance(ops, list) or not ops:
            raise deck.SpecError("the edits file needs a list edits: [{\"op\": ...}, ...]")
        for i, op in enumerate(ops):
            where = "edits[%d]" % i
            name = op.get("op") if isinstance(op, dict) else None
            if name not in OPS:
                print("ERR  %s: unknown op \"%s\"; allowed: %s" % (where, name, ", ".join(OPS)))
                self.report.err(0, where, "")
                continue
            seen = len(self.report.items)
            try:
                msg = getattr(self, "op_" + name)(op, where)
                if not any(it[0] == "ERR" for it in self.report.items[seen:]):
                    print("OK   %s (%s): %s" % (where, name, msg))
            except deck.SpecError as e:
                self.report.err(0, where + " (%s)" % name, str(e))
            except Exception as e:
                self.report.err(0, where + " (%s)" % name, "could not apply the edit: %s: %s. Check the field types: "
                                "numbers as numbers, texts as strings" % (type(e).__name__, " ".join(str(e).split())[:120]))
            for lvl, _, path, msg in self.report.items[seen:]:
                print("%s %s: %s" % (lvl.ljust(4), path, msg))
        errs, warns = self.report.count("ERR"), self.report.count("WARN")
        if errs:
            print("Result: errors %d, warnings %d. File not saved: fix the edits and run again."
                  % (errs, warns))
            return 1
        # after deleting and inserting, slide file names inside the pptx may collide: renumber them
        self.prs.part.rename_slide_parts([el.rId for el in self.prs.slides._sldIdLst])
        renumber(self.prs)
        auto = out is None
        out = out or reserve_next(self.src)
        try:
            self.prs.save(out)
        except Exception:
            if auto:
                os.remove(out)  # a taken number must not stay as an empty file
            raise
        print("Result: errors 0, warnings %d. New version: %s (the source file was not changed)" % (warns, out))
        return 0


def copy_slide(src, prs, report, where):
    """Appends a copy of slide src (from the same or another presentation) to the end of prs.

    Shapes, background, pictures, charts with their data, links and notes are carried over. The layout
    is its own: the same one for its own presentation, the same-named or the emptiest one for a foreign one.
    """
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.parts.chart import ChartPart
    same = src.part.package is prs.part.package
    if same:
        layout = src.slide_layout
    else:
        layout = next((l for l in prs.slide_layouts if l.name == src.slide_layout.name), None) or \
            min(prs.slide_layouts, key=lambda l: len(l.placeholders))
    new = prs.slides.add_slide(layout)
    for ph in list(new.placeholders):
        ph._element.getparent().remove(ph._element)
    rids = {}
    for rId, rel in src.part.rels.items():
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue
        if rel.is_external:
            rids[rId] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        elif rel.reltype == RT.IMAGE:
            _, rids[rId] = new.part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
        elif rel.reltype == RT.CHART:
            old = rel.target_part
            xml = copy.deepcopy(old._element)
            ext = xml.find("{http://schemas.openxmlformats.org/drawingml/2006/chart}externalData")
            if ext is not None:
                xml.remove(ext)
            from lxml import etree
            part = ChartPart.load(prs.part.package.next_partname(ChartPart.partname_template),
                                  old.content_type, prs.part.package, etree.tostring(xml))
            wb = old.chart_workbook.xlsx_part
            if wb is not None:
                part.chart_workbook.update_from_xlsx_blob(wb.blob)
            rids[rId] = new.part.relate_to(part, RT.CHART)
        elif same:
            rids[rId] = new.part.relate_to(rel.target_part, rel.reltype)
        else:
            report.warn(0, where, "part of the slide (%s) was not carried over: such objects are copied only within "
                                  "one presentation" % rel.reltype.rsplit("/", 1)[-1])
    tree = new.shapes._spTree
    for el in list(src.shapes._spTree)[2:]:  # the first two are service properties of the group itself
        tree.append(copy.deepcopy(el))
    bg = src._element.cSld.bg
    if bg is not None:
        new._element.cSld.insert(0, copy.deepcopy(bg))
    for el in new._element.iter():
        for a in R_ATTRS:
            if el.get(a) in rids:
                el.set(a, rids[el.get(a)])
    if src.has_notes_slide and src.notes_slide.notes_text_frame.text.strip():
        new.notes_slide.notes_text_frame.text = src.notes_slide.notes_text_frame.text
    return new


def pick(path, numbers):
    """A separate file with only the chosen slides: "Report (slides 3, 5).pptx" next to the source."""
    prs = Presentation(path)
    n = len(prs.slides)
    try:
        keep = sorted({int(x) for x in re.split(r"[,\s]+", numbers.strip()) if x})
    except ValueError:
        print("ERR  write slide numbers separated by commas: 3,5,7")
        return 1
    bad = [k for k in keep if not 1 <= k <= n]
    if bad or not keep:
        print("ERR  the presentation has %d slides, no slides %s" % (n, bad or numbers))
        return 1
    lst = prs.slides._sldIdLst
    for i, el in reversed(list(enumerate(list(lst), 1))):
        if i not in keep:
            prs.part.drop_rel(el.rId)
            lst.remove(el)
    prs.part.rename_slide_parts([el.rId for el in lst])
    renumber(prs)
    stem, ext = os.path.splitext(path)
    out = "%s (slides %s)%s" % (stem, ", ".join(map(str, keep)), ext)
    prs.save(out)
    print("Result: saved %d slides to %s (the source file was not changed)" % (len(keep), out))
    return 0


def main(args):
    deck.setup_stdio()
    if not args:
        print(__doc__)
        return 2
    cmd = args[0]
    if cmd in ("show", "pick", "edit") and len(args) >= 2 and not os.path.isfile(args[1]):
        print("ERR  file %s not found" % args[1])
        return 1
    try:
        if cmd == "show" and len(args) >= 2:
            return show(args[1])
        if cmd == "pick" and len(args) >= 3:
            return pick(args[1], " ".join(args[2:]))
        if cmd == "edit" and len(args) == 2:
            print("ERR  no edits file given: edit FILE.pptx EDITS.json")
            return 1
        if cmd == "edit" and len(args) >= 3:
            src, edits_path = args[1], args[2]
            out = None  # the version number is taken only when saving
            if "-o" in args:
                if args.index("-o") + 1 >= len(args):
                    print("ERR  a path to the result file is needed after -o, for example -o Report_edits.pptx")
                    return 1
                out = args[args.index("-o") + 1]
                if deck.same_path(out, src):
                    print("ERR  -o is the same as the source file, and it is never changed. Options: give another "
                          "path or remove -o: then the file is saved as the next version (_v2)")
                    return 1
            if not os.path.isfile(edits_path):
                print("ERR  edits file %s not found" % edits_path)
                return 1
            try:
                edits = deck.read_json(edits_path)
            except json.JSONDecodeError as e:
                print("ERR  %s: JSON cannot be parsed: line %d, column %d: %s"
                      % (edits_path, e.lineno, e.colno, e.msg))
                return 1
            return Editor(src, edits_path).run(edits, out)
    except deck.SpecError as e:
        print("ERR  %s" % e)
        return 1
    except Exception as e:
        print("ERR  could not run %s: %s: %s. Check that %s is a .pptx presentation"
              % (cmd, type(e).__name__, " ".join(str(e).split())[:150], args[1]))
        return 1
    print(__doc__)
    return 2
