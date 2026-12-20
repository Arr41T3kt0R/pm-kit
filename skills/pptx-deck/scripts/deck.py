#!/usr/bin/env python3
"""Builds .pptx presentations from a JSON description.

The model writes only the content (spec.json); layout, font fitting and overflow checks
are done here, deterministically. That is why the skill works with a text-only model too:
the layout report comes back as text, with the address of the problem block and a suggested fix.

Commands:
    deck.py build SPEC.json [-o OUT.pptx]   build the presentation and print the report
    deck.py extract FILE [--spec] [--assets DIR]   dump the text or a draft spec
    deck.py show FILE.pptx                  slides of a finished deck with shape numbers for editing
    deck.py edit FILE.pptx EDITS.json       edit a finished deck; the result is FILE_v2.pptx next to it
    deck.py pick FILE.pptx 3,5              save the chosen slides to a separate file
    deck.py preview FILE.pptx               slide images for viewing: folder "FILE (preview)"
    deck.py trace SPEC.json                 where every number comes from: data calculations and slide numbers
"""
from __future__ import annotations

import csv
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
if HERE not in sys.path:
    sys.path.insert(0, HERE)
import figures  # noqa: E402
import sources  # noqa: E402

def _ensure_pptx(module="pptx", package="python-pptx==1.0.2"):
    """The user never has to install libraries by hand: on the first run python-pptx installs itself."""
    try:
        __import__(module)
        return
    except ImportError:
        pass
    import subprocess
    print("First run: installing %s, this takes up to a minute..." % package, file=sys.stderr)
    for extra in ([], ["--user"], ["--user", "--break-system-packages"]):
        r = subprocess.run([sys.executable, "-m", "pip", "install", "-q", "--disable-pip-version-check", package] + extra,
                           capture_output=True, text=True)
        if r.returncode == 0:
            import site
            import importlib
            importlib.invalidate_caches()
            user_site = site.getusersitepackages()
            if user_site not in sys.path:
                sys.path.append(user_site)
            return


_ensure_pptx()

try:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Emu, Pt
except ImportError:
    sys.exit("ERR  Could not install python-pptx automatically. Tell the user in plain words: "
             "One component for PowerPoint must be installed once. Ask IT support to run: python3 -m pip install -r requirements.txt "
             "(the file skills/pptx-deck/requirements.txt, next to SKILL.md) or: python3 -m pip install python-pptx==1.0.2 openpyxl.")

LS = 1.2  # line spacing: set explicitly in points so the height estimate matches PowerPoint
EMU = 914400


def setup_stdio():
    """Windows prints in cp1251/cp866 by default: Cyrillic in the report would turn into an encoding error."""
    for st in (sys.stdout, sys.stderr):
        try:
            st.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:  # replaced stream (tests, redirection)
            pass


def read_json(path):
    """JSON with BOM handling: PowerShell 5.1 writes UTF-16LE with BOM, Windows editors write UTF-8 with BOM."""
    with open(path, "rb") as f:
        raw = f.read()
    try:
        return json.loads(raw.decode("utf-16" if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig"))
    except UnicodeDecodeError:
        raise json.JSONDecodeError("file is not UTF-8 or UTF-16", "", 0)


def open_presentation(path):
    """Presentation(path), but also for a .potx template: python-pptx refuses it until the main part type is changed to "presentation"."""
    try:
        return Presentation(path)
    except ValueError:
        import io
        import zipfile
        buf = io.BytesIO()
        with zipfile.ZipFile(path) as zi, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zo:
            for it in zi.infolist():
                data = zi.read(it.filename)
                if it.filename == "[Content_Types].xml":
                    data = data.replace(b"presentationml.template.main+xml", b"presentationml.presentation.main+xml")
                zo.writestr(it, data)
        buf.seek(0)
        return Presentation(buf)


def txt(v):
    """Text of a spec value: null becomes an empty string, not "None"."""
    return "" if v is None else str(v)


def E(inches):
    return Emu(int(round(inches * EMU)))


def rgb(hex_):
    return RGBColor.from_string(hex_.lstrip("#").upper())


# ---------------------------------------------------------------- text measurement

FONT_DIRS = [
    "/System/Library/Fonts/Supplemental", "/System/Library/Fonts", "/Library/Fonts",
    os.path.expanduser("~/Library/Fonts"), "C:/Windows/Fonts",
    "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts",  # Calibri, Aptos etc. from Office
    "/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts"),
]
FONT_FILES = {
    "regular": ["{n}.ttf", "{n}-Regular.ttf", "{l}.ttf", "{l}-regular.ttf"],
    "bold": ["{n} Bold.ttf", "{n}-Bold.ttf", "{l}bd.ttf", "{l}b.ttf", "{l}-bold.ttf"],
}
# Liberation Sans is metrically compatible with Arial; DejaVu is wider and gives a safety margin.
FALLBACK_FONTS = ["Arial", "LiberationSans", "Liberation Sans", "DejaVuSans"]


def _find_font(name, weight):
    names = [n for n in [name] + FALLBACK_FONTS]
    for n in names:
        cands = [p.format(n=n, l=n.lower().replace(" ", "")) for p in FONT_FILES[weight]]
        for d in FONT_DIRS:
            if not os.path.isdir(d):
                continue
            for c in cands:
                p = os.path.join(d, c)
                if os.path.isfile(p):
                    return p
            for sub, _, files in os.walk(d):  # Linux keeps fonts in subfolders
                for c in cands:
                    if c in files:
                        return os.path.join(sub, c)
    return None


class Meter:
    """Width of a string in inches by the real font; without a font, a conservative estimate."""

    def __init__(self, font_name):
        self.fonts = {}
        self.exact = False
        try:
            from PIL import ImageFont
            for w in ("regular", "bold"):
                p = _find_font(font_name, w)
                if p:
                    self.fonts[w] = ImageFont.truetype(p, 100)
            self.exact = bool(self.fonts)
        except Exception:
            self.fonts = {}
        self.cache = {}

    def width(self, text, size, bold=False):
        key = (text, bold)
        if key not in self.cache:
            f = self.fonts.get("bold" if bold else "regular") or self.fonts.get("regular")
            if f is not None:
                self.cache[key] = f.getlength(text) / 100.0
            else:
                self.cache[key] = len(text) * (0.6 if bold else 0.56)
        return self.cache[key] * size / 72.0

    def lines(self, text, size, bold, width):
        width *= 0.96  # margin for PowerPoint rendering differences
        space = self.width(" ", size, bold)
        total = 0
        for para in text.split("\n"):
            n, cur = 1, 0.0
            for word in para.split(" "):
                ww = self.width(word, size, bold)
                if ww > width:  # PowerPoint breaks a word longer than the line by letters
                    if cur > 0:
                        n += 1
                    n += int(ww // width)
                    cur = ww % width
                elif cur == 0:
                    cur = ww
                elif cur + space + ww <= width:
                    cur += space + ww
                else:
                    n += 1
                    cur = ww
            total += n
        return total

    def longest_word(self, text, size, bold):
        return max([self.width(w, size, bold) for w in re.split(r"\s+", text) if w] or [0])


BOLD_RE = re.compile(r"\*\*(.+?)\*\*")


def plain(text):
    return BOLD_RE.sub(r"\1", text)


def segments(text, bold):
    """Splits a string with **bold** into runs (text, bold?)."""
    out, pos = [], 0
    for m in BOLD_RE.finditer(text):
        if m.start() > pos:
            out.append((text[pos:m.start()], bold))
        out.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:], bold))
    return out or [("", bold)]


# ---------------------------------------------------------------- report

class Report:
    def __init__(self):
        self.items = []

    def add(self, level, slide, path, msg):
        self.items.append((level, slide, path, msg))

    def err(self, slide, path, msg):
        self.add("ERR", slide, path, msg)

    def warn(self, slide, path, msg):
        self.add("WARN", slide, path, msg)

    def note(self, slide, path, msg):
        """What the script changed in the layout by itself. No fix needed; it can be mentioned to the user."""
        self.add("INFO", slide, path, msg)

    def count(self, level):
        return sum(1 for i in self.items if i[0] == level)


class SpecError(Exception):
    pass


# ---------------------------------------------------------------- context and primitives

class Ctx:
    def __init__(self, theme, meter, base_dir, report):
        self.t = theme
        self.m = meter
        self.base = base_dir
        self.r = report
        self.slide_no = 0
        self.font = theme["font"]
        self.c = theme["colors"]
        self.s = theme["sizes"]

    def tone(self, name, field):
        tones = self.t["tones"]
        if not name:
            return None
        if re.fullmatch(r"#?[0-9A-Fa-f]{6}", str(name)):
            return str(name).lstrip("#")
        if name not in tones:
            raise SpecError("unknown tone \"%s\"; allowed: %s" % (name, ", ".join(tones)))
        return tones[name][field]

    def path(self, p):
        try:
            return sources.local(self.base, p)
        except sources.SourceError as e:
            raise SpecError(str(e))

    def fg(self, tone, muted=False):
        """Text color on a tone background: on a dark card it is light."""
        t = self.t["tones"].get(tone or "", {})
        if muted:
            return t.get("muted") or self.c["muted"]
        return t.get("fg") or self.c["text"]


class P:
    """Paragraph: text, font size, bold, color, bullet, space before."""

    def __init__(self, text, size, bold=False, color=None, bullet=False, space=0, align="left"):
        self.text, self.size, self.bold, self.color = txt(text), size, bold, color
        self.bullet, self.space, self.align = bullet, space, align


BULLET_INDENT = 0.22


def paras_height(ctx, paras, w, s):
    h = 0.0
    for i, p in enumerate(paras):
        size = p.size * s
        ww = w - (BULLET_INDENT if p.bullet else 0)
        t = plain(p.text)
        h += ctx.m.lines(t, size, p.bold or "**" in p.text, ww) * size * LS / 72.0
        if i:
            h += p.space * s / 72.0
    return h


def add_paras(ctx, slide, x, y, w, h, paras, s, anchor="top"):
    tb = slide.shapes.add_textbox(E(x), E(y), E(w), E(max(h, 0.1)))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        size = p.size * s
        para.line_spacing = Pt(size * LS)
        if i and p.space:
            para.space_before = Pt(p.space * s)
        para.alignment = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER}[p.align]
        if p.bullet:
            set_bullet(para, p.color or ctx.c["text"])
        for seg, bold in segments(p.text, p.bold):
            r = para.add_run()
            r.text = seg
            f = r.font
            f.size, f.bold, f.name = Pt(size), bold, ctx.font
            f.color.rgb = rgb(p.color or ctx.c["text"])
    return tb


def set_bullet(para, color):
    pPr = para._p.get_or_add_pPr()
    pPr.set("marL", str(E(BULLET_INDENT)))
    pPr.set("indent", str(-E(BULLET_INDENT)))
    clr = OxmlElement("a:buClr")
    srgb = OxmlElement("a:srgbClr")
    srgb.set("val", color)
    clr.append(srgb)
    font = OxmlElement("a:buFont")
    font.set("typeface", "Arial")
    ch = OxmlElement("a:buChar")
    ch.set("char", "•")
    for el in (clr, font, ch):
        pPr.append(el)


def add_box(slide, x, y, w, h, fill, border=None, radius=0.12, width_pt=0.75):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, E(x), E(y), E(w), E(h))
    shp.adjustments[0] = min(0.5, radius / max(min(w, h), 0.01))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if border:
        shp.line.color.rgb = rgb(border)
        shp.line.width = Pt(width_pt)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def set_alt(shape, text):
    """Alt text for screen readers (PowerPoint accessibility checker): cNvPr is the first child of the shape's nv*Pr."""
    if text:
        shape._element[0][0].set("descr", " ".join(str(text).split())[:250])
    return shape


def add_rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
    shp = slide.shapes.add_shape(shape, E(x), E(y), E(w), E(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill)
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def pill_size(ctx, text, size):
    return ctx.m.width(text, size, True) + size * 1.4 / 72.0, size * 1.9 / 72.0


def add_pill(ctx, slide, x, y, text, size, fill, color, border=None):
    w, h = pill_size(ctx, text, size)
    shp = add_box(slide, x, y, w, h, fill, border, radius=0.08, width_pt=1.25)
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    r = para.add_run()
    r.text = text
    r.font.size, r.font.bold, r.font.name = Pt(size), True, ctx.font
    r.font.color.rgb = rgb(color)
    return w, h


# ---------------------------------------------------------------- pieces of block content

class Piece:
    gap = 0.1

    def height(self, ctx, w, s):
        raise NotImplementedError

    def render(self, ctx, slide, x, y, w, s):
        raise NotImplementedError


class TextPiece(Piece):
    def __init__(self, paras, gap=0.1):
        self.paras, self.gap = paras, gap

    def height(self, ctx, w, s):
        return paras_height(ctx, self.paras, w, s)

    def render(self, ctx, slide, x, y, w, s):
        add_paras(ctx, slide, x, y, w, self.height(ctx, w, s) + 0.05, self.paras, s)


class PillPiece(Piece):
    def __init__(self, text, fill, color, border=None, gap=0.14):
        self.text, self.fill, self.color, self.border, self.gap = text, fill, color, border, gap

    def height(self, ctx, w, s):
        return pill_size(ctx, self.text, ctx.s["tag"] * s)[1]

    def render(self, ctx, slide, x, y, w, s):
        add_pill(ctx, slide, x, y, self.text, ctx.s["tag"] * s, self.fill, self.color, self.border)


class HeadPiece(Piece):
    """Card title and, if present, a total badge to the right of it (like "Total 31%")."""

    def __init__(self, text, badge, size, gap=0.08, color=None):
        self.text, self.badge, self.size, self.gap, self.color = text, badge, size, gap, color

    def _bw(self, ctx, s):
        if not self.badge:
            return 0, 0
        return pill_size(ctx, self.badge, self.size * s)

    def height(self, ctx, w, s):
        bw, bh = self._bw(ctx, s)
        tw = w - (bw + 0.15 if bw else 0)
        th = paras_height(ctx, [P(self.text, self.size, True)], tw, s) if self.text else 0
        return max(th, bh)

    def render(self, ctx, slide, x, y, w, s):
        bw, bh = self._bw(ctx, s)
        tw = w - (bw + 0.15 if bw else 0)
        th = 0
        if self.text:
            th = paras_height(ctx, [P(self.text, self.size, True)], tw, s)
            add_paras(ctx, slide, x, y + max(0, (bh - th) / 2), tw, th + 0.05,
                      [P(self.text, self.size, True, self.color)], s)
        if self.badge:
            textw = min(ctx.m.width(plain(self.text or ""), self.size * s, True), tw) if self.text else -0.15
            add_pill(ctx, slide, x + textw + 0.15, y + max(0, (th - bh) / 2), self.badge, self.size * s,
                     ctx.c["accent_tint"], ctx.c["accent_text"], ctx.c["accent"])


# ---------------------------------------------------------------- blocks

COMMON_KEYS = {"type", "w", "heading", "badge", "subtitle", "tag", "tone"}


class Block:
    keys = set()
    flex = False
    min_scale = 0.75

    def __init__(self, spec, ctx, path):
        self.d, self.ctx, self.path = spec, ctx, path
        unknown = set(spec) - COMMON_KEYS - self.keys
        if unknown:
            ctx.r.warn(ctx.slide_no, path, "unknown fields %s are ignored; allowed: %s"
                       % (sorted(unknown), ", ".join(sorted(COMMON_KEYS | self.keys))))
        w = spec.get("w", 1)
        if isinstance(w, bool) or not isinstance(w, (int, float)) or not 0 < w < float("inf"):
            raise SpecError("w must be a positive number (share of the row width), not %r" % (w,))
        self.tone = spec.get("tone")
        if self.tone is not None and not isinstance(self.tone, str):
            raise SpecError("tone must be a string: a tone name or a #RRGGBB color, not %r" % (self.tone,))
        self.plain = bool(spec.get("plain"))
        self.validate()

    def validate(self):
        pass

    @property
    def pad(self):
        return 0 if self.plain else self.ctx.t["pad"]

    def head(self, s=1):
        c, d = self.ctx, self.d
        out = []
        if d.get("tag"):
            tone = self.tone or "blue"
            out.append(PillPiece(txt(d["tag"]), c.tone(tone, "strong"), "FFFFFF"))
        if d.get("heading") or d.get("badge"):
            out.append(HeadPiece(txt(d.get("heading")), txt(d.get("badge")), c.s["heading"] * self.size_k(),
                                 color=c.fg(self.tone)))
        if d.get("subtitle"):
            out.append(TextPiece([P(d["subtitle"], c.s["small"], color=c.fg(self.tone, True))], gap=0.12))
        return out

    def size_k(self):
        return {"s": 0.85, "m": 1.0, "l": 1.35}.get(self.d.get("size", "m"), 1.0)

    def pieces(self):
        return self.head()

    def stack_height(self, pieces, w, s):
        h = 0.0
        for i, p in enumerate(pieces):
            h += p.height(self.ctx, w, s) + (p.gap * s if i < len(pieces) - 1 else 0)
        return h

    def body_min(self, w):
        return 0.0

    def body_nat(self, w):
        return 0.0

    def need(self, w, s):
        """Full block height at font scale s (for blocks that cannot stretch)."""
        inner = w - 2 * self.pad
        return self.stack_height(self.pieces(), inner, s) + 2 * self.pad

    def sizes(self, w):
        """(minimum, natural) height, used to distribute rows over the slide."""
        if self.flex:
            inner = w - 2 * self.pad
            hp = self.head()
            hh = self.stack_height(hp, inner, 1) + (hp[-1].gap if hp else 0)
            return hh + self.body_min(inner) + 2 * self.pad, hh + self.body_nat(inner) + 2 * self.pad
        return self.need(w, self.min_scale), self.need(w, 1.0)

    def card(self, slide, x, y, w, h):
        if self.plain:
            return
        c = self.ctx
        if self.tone and not isinstance(self, (KpiBlock,)):
            add_box(slide, x, y, w, h, c.tone(self.tone, "tint"), c.tone(self.tone, "border"), c.t["radius"])
        else:
            add_box(slide, x, y, w, h, c.c["card"], None, c.t["radius"])

    def fit_scale(self, w, h):
        s = 1.0
        while s >= self.min_scale - 1e-6:
            if self.need(w, s) <= h + 1e-6:
                return s, None
            s -= 0.05
        over = self.need(w, self.min_scale) / max(h, 0.01)
        return self.min_scale, over

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        s, over = self.fit_scale(w, h)
        c = self.ctx
        if over:
            cut = int(round((1 - 1 / over) * 100))
            c.r.err(c.slide_no, self.path, "text does not fit in the block. Options: cut about %d%%, "
                    "remove bullets, give the block more width (w: 2) or move part of it to a separate slide" % max(cut, 5))
        elif s < 0.9:
            c.r.warn(c.slide_no, self.path, "text shrunk to %d%% of the font size; better to shorten it" % round(s * 100))
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.pieces():
            ph = p.height(c, inner, s)
            p.render(c, slide, px, py, inner, s)
            py += ph + p.gap * s


class TextBlock(Block):
    keys = {"text", "size", "plain"}

    def validate(self):
        t = self.d.get("text", "")
        if not isinstance(t, (str, list)):
            raise SpecError("text must be a string or a list of strings")
        if isinstance(t, list) and len(t) > 7:
            self.ctx.r.warn(self.ctx.slide_no, self.path, "%d bullets in one block; keep it to 6" % len(t))

    def pieces(self):
        c, k = self.ctx, self.size_k()
        out = self.head()
        t = self.d.get("text", "")
        size = c.s["body"] * k
        color = c.fg(self.tone)
        if isinstance(t, list):
            out.append(TextPiece([P(i, size, color=color, bullet=True, space=6) for i in t]))
        elif t:
            out.append(TextPiece([P(i, size, color=color, space=6) for i in str(t).split("\n")]))
        return out


class KpiBlock(Block):
    keys = {"value", "label", "text"}
    inner_w = None

    def need(self, w, s):
        self.inner_w = w - 2 * self.pad
        return Block.need(self, w, s)

    def value_size(self):
        """A big number does not wrap: the font shrinks until it fits on one line."""
        c, size = self.ctx, float(self.ctx.s["kpi"])
        if self.inner_w:
            while size > 22 and c.m.lines(str(self.d["value"]), size, True, self.inner_w) > 1:
                size -= 2
        return size

    def validate(self):
        if self.d.get("value") is None:
            raise SpecError("kpi requires the value field (the big number); null is not allowed")

    def pieces(self):
        c = self.ctx
        out = self.head()
        out.append(TextPiece([P(self.d["value"], self.value_size(), True, c.tone(self.tone or "green", "text"))],
                             gap=0.12))
        if self.d.get("label"):
            out.append(TextPiece([P(self.d["label"], c.s["heading"], True)], gap=0.14))
        if self.d.get("text"):
            out.append(TextPiece([P(self.d["text"], c.s["body"], color=c.c["muted"])]))
        return out


class TimelineBlock(Block):
    keys = {"items"}

    def validate(self):
        items = self.d.get("items")
        if not isinstance(items, list) or not items:
            raise SpecError("items must be a non-empty list of {date, title, text}")
        if len(items) > 6:
            self.ctx.r.warn(self.ctx.slide_no, self.path, "%d steps; more than 6 are hard to read" % len(items))

    def dot(self, it):
        st = self.ctx.t["status"].get(it.get("status", ""))
        if st:
            return st.get("border") or st["fill"]
        return self.ctx.c["accent"]

    def cols(self, inner, s):
        c = self.ctx
        n = len(self.d["items"])
        cw = (inner - 0.2 * (n - 1)) / n
        res = []
        for it in self.d["items"]:
            ps = []
            if it.get("date"):
                ps.append(P(it["date"], c.s["body"], True, self.dot(it)))
            if it.get("title"):
                ps.append(P(it["title"], c.s["body"], True, space=4))
            if it.get("text"):
                ps.append(P(it["text"], c.s["small"], color=c.c["muted"], space=4))
            res.append(ps)
        return cw, res

    def need(self, w, s):
        inner = w - 2 * self.pad
        hp = self.head()
        h = self.stack_height(hp, inner, s) + (hp[-1].gap * s if hp else 0)
        cw, cols = self.cols(inner, s)
        return h + 0.35 + max(paras_height(self.ctx, ps, cw, s) for ps in cols) + 2 * self.pad

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        s, over = self.fit_scale(w, h)
        c = self.ctx
        if over:
            c.r.err(c.slide_no, self.path, "steps do not fit. Options: shorten the texts, "
                    "merge steps, give the block the whole slide or use a roadmap with a time scale")
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, s)
            py += p.height(c, inner, s) + p.gap * s
        cw, cols = self.cols(inner, s)
        add_rect(slide, px, py + 0.08, inner, 0.02, c.c["line"])
        for i, (ps, it) in enumerate(zip(cols, self.d["items"])):
            cx = px + i * (cw + 0.2)
            if it.get("status") == "done" and i + 1 < len(cols):  # the completed part of the line is filled
                add_rect(slide, cx, py + 0.075, cw + 0.2, 0.03, self.dot(it))
            add_rect(slide, cx, py, 0.18, 0.18, self.dot(it), MSO_SHAPE.OVAL)
            add_paras(c, slide, cx, py + 0.35, cw, paras_height(c, ps, cw, s) + 0.05, ps, s)


class ImageBlock(Block):
    keys = {"path", "caption", "alt"}
    flex = True

    def validate(self):
        p = self.d.get("path")
        if not p or not os.path.isfile(self.ctx.path(p)):
            raise SpecError("image file not found: %s" % p)

    def body_min(self, w):
        return 1.5

    def body_nat(self, w):
        return 3.5

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        c = self.ctx
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, 1)
            py += p.height(c, inner, 1) + p.gap
        cap = [P(self.d["caption"], c.s["small"], color=c.c["muted"])] if self.d.get("caption") else []
        ch = paras_height(c, cap, inner, 1) + 0.08 if cap else 0
        bh = y + h - self.pad - py - ch
        from PIL import Image
        with Image.open(c.path(self.d["path"])) as im:
            iw, ih = im.size
        k = min(inner / iw, bh / ih)
        pw, ph = iw * k, ih * k
        pic = slide.shapes.add_picture(c.path(self.d["path"]), E(px + (inner - pw) / 2), E(py), E(pw), E(ph))
        set_alt(pic, self.d.get("alt") or self.d.get("caption") or self.d.get("heading"))
        if cap:
            add_paras(c, slide, px, py + ph + 0.08, inner, ch, cap, 1)


# ---------------------------------------------------------------- table

NUM_RE = re.compile(r"^[\s+\-−–~≈]*[\d\s.,]+\s*(%|п\.п\.|pp|x|×|₽|\$|€|млн|млрд|тыс\.?|шт\.?|ч|дн\.?|m|bn|k|pcs|h|d|days)?"
                    r"(\s*(→|->|/|из|of)\s*[\d\s.,]+\s*%?)?$|^[—–-]$")


def fmt_num(v, dec):
    if isinstance(v, bool) or v is None:
        return "" if v is None else str(v)
    if isinstance(v, int):
        return "{:,}".format(v).replace(",", "\u00a0")
    if isinstance(v, float):
        s = ("%.2f" % v).rstrip("0").rstrip(".")
        return s.replace(".", dec)
    return str(v)


def cell_str(v):
    """Excel cell value as a string: 85.0 → 85, date → 2027-03-31."""
    import datetime
    if v is None:
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def load_table(path, sheet=None):
    """Table rows from a CSV or an Excel sheet (sheet is the sheet name, the first one by default)."""
    if not os.path.isfile(path):
        raise SpecError("file %s not found" % path)
    if sources.is_project(path):
        try:
            return sources.project_rows(path)
        except sources.SourceError as e:
            raise SpecError(str(e))
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return load_csv(path)
    _ensure_pptx("openpyxl", "openpyxl>=3.1,<4")
    try:
        import openpyxl
    except ImportError:
        raise SpecError("could not install openpyxl for Excel; save the sheet as CSV")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if sheet and sheet not in wb.sheetnames:
        raise SpecError("%s has no sheet \"%s\"; available: %s" % (os.path.basename(path), sheet, ", ".join(wb.sheetnames)))
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = [[cell_str(v) for v in r] for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(r)]
    if not rows:
        raise SpecError("sheet \"%s\" is empty" % ws.title)
    width = max(i + 1 for r in rows for i, v in enumerate(r) if v)
    return [r[:width] + [""] * (width - len(r)) for r in rows]


def load_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        sample = f.read(4096)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        return [r for r in csv.reader(f, dialect) if any(x.strip() for x in r)]


def to_number(x):
    if isinstance(x, (int, float)) or x is None:
        return x
    t = str(x).strip().replace("\u00a0", "").replace(" ", "").replace("%", "")
    if t in ("", "—", "-"):
        return None
    return float(t.replace(",", "."))


class TableBlock(Block):
    keys = {"columns", "rows", "header_groups", "total", "csv", "sheet", "bold_first_col", "dividers"}
    flex = True

    def validate(self):
        d, c = self.d, self.ctx
        if d.get("csv"):
            data = load_table(c.path(d["csv"]), d.get("sheet"))
            d.setdefault("columns", data[0])
            d.setdefault("rows", data[1:])
        cols, rows = d.get("columns"), d.get("rows")
        if not isinstance(cols, list) or not cols:
            raise SpecError("columns must be a non-empty list of headers")
        if not isinstance(rows, list) or not rows:
            raise SpecError("rows must be a non-empty list of rows")
        self.cols = [x if isinstance(x, dict) else {"text": x} for x in cols]
        n = len(self.cols)
        self.rows = []
        self.row_div = set()  # rows with a block divider drawn above them
        for i, r in enumerate(rows):
            if isinstance(r, dict):
                if r.get("divider"):
                    self.row_div.add(i)
                r = r.get("cells")
            if not isinstance(r, list):
                raise SpecError("rows[%d] must be a list of cells" % i)
            if len(r) != n:
                raise SpecError("rows[%d]: %d cells but %d columns; make them equal" % (i, len(r), n))
            self.rows.append([x if isinstance(x, dict) else {"text": x} for x in r])
        for row in self.rows:
            for cell in row:
                cell["text"] = fmt_num(cell.get("text", ""), c.t.get("decimal", ","))
        g = d.get("header_groups")
        if g:
            if not isinstance(g, list) or not all(isinstance(x, dict) and isinstance(x.get("span", 1), int)
                                                  and x.get("span", 1) >= 1 for x in g):
                raise SpecError("header_groups must be a list of {text, span}, where span is an integer from 1")
            if sum(int(x.get("span", 1)) for x in g) != n:
                raise SpecError("header_groups: the sum of span must equal the number of columns (%d)" % n)
        if len(self.rows) > 18:
            c.r.warn(c.slide_no, self.path, "%d rows; split the table into two slides" % len(self.rows))
        for j, col in enumerate(self.cols):
            if "align" not in col:
                body = [r[j]["text"] for r in self.rows if r[j]["text"]]
                col["align"] = "right" if body and all(NUM_RE.match(t) for t in body) else "left"
        if d.get("total") and len(self.rows) >= 3:
            self.check_total()

    def check_total(self):
        """The total row must match the sum of the rows above it; percentage columns are not checked."""
        c = self.ctx
        for j, col in enumerate(self.cols):
            texts = [r[j]["text"] for r in self.rows]
            if j == 0 or "%" in str(col.get("text", "")) or any("%" in t for t in texts):
                continue
            try:
                nums = [to_number(t) for t in texts]
            except ValueError:
                continue
            if nums[-1] is None or any(v is None for v in nums[:-1]):
                continue
            got = sum(nums[:-1])
            if abs(got - nums[-1]) > max(0.5, abs(nums[-1]) * 0.005):
                c.r.warn(c.slide_no, self.path, "total in column \"%s\" = %s, but the sum of rows = %s; check the numbers"
                         % (col.get("text", j + 1), texts[-1], fmt_num("%g" % got, c.t.get("decimal", ","))))

    def body_rows(self):
        """All table rows as (cells, bold?, header?)."""
        out = []
        g = self.d.get("header_groups")
        if g:
            out.append(("group", [{"text": x.get("text", ""), "span": int(x.get("span", 1))} for x in g]))
        out.append(("head", [{"text": col.get("text", "")} for col in self.cols]))
        for r in self.rows:
            out.append(("body", r))
        return out

    CPAD, VPAD = 0.06, 0.035

    def layout(self, w, f):
        """Column widths and row heights at font size f."""
        m = self.ctx.m
        fh = max(7, f - 2)
        n = len(self.cols)
        nat, mn = [0.0] * n, [0.0] * n
        for kind, cells in self.body_rows():
            if kind == "group":
                continue
            for j, cell in enumerate(cells):
                size, bold = (fh, True) if kind == "head" else (f, self.cell_bold(j, cell))
                t = plain(cell["text"])
                nat[j] = max(nat[j], m.width(t, size, bold) / 0.96 + 2 * self.CPAD)
                mn[j] = max(mn[j], m.longest_word(t, size, bold) / 0.96 + 2 * self.CPAD)
        weights = [col.get("w") for col in self.cols]
        if all(weights):
            tot = float(sum(weights))
            widths = [w * x / tot for x in weights]
        elif sum(nat) <= w:
            widths = [x * w / sum(nat) for x in nat]
        elif sum(mn) <= w:
            spare = sum(nat) - sum(mn)
            widths = [a + (w - sum(mn)) * (b - a) / spare for a, b in zip(mn, nat)]
        else:
            return None, None
        heights = []
        for kind, cells in self.body_rows():
            if kind == "group":
                heights.append(fh * LS / 72.0 + 2 * self.VPAD)
                continue
            lines = 1
            for j, cell in enumerate(cells):
                size, bold = (fh, True) if kind == "head" else (f, self.cell_bold(j, cell))
                lines = max(lines, m.lines(plain(cell["text"]), size, bold, widths[j] - 2 * self.CPAD))
            heights.append(lines * (fh if kind == "head" else f) * LS / 72.0 + 2 * self.VPAD)
        return widths, heights

    def cell_bold(self, j, cell):
        if "bold" in cell:
            return bool(cell["bold"])
        if self.cols[j].get("accent") or self.cols[j].get("bold") or self.cols[j].get("frame"):
            return True
        return j == 0 and self.d.get("bold_first_col", True)

    def body_min(self, w):
        _, hs = self.layout(w, self.ctx.s["table_min"])
        return sum(hs) if hs else 1.0

    def body_nat(self, w):
        _, hs = self.layout(w, self.ctx.s["table"])
        return sum(hs) * 1.25 if hs else 3.0

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        c = self.ctx
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, 1)
            py += p.height(c, inner, 1) + p.gap
        avail = y + h - self.pad - py
        f = float(c.s["table"])
        widths = heights = None
        while f >= c.s["table_min"] - 1e-6:
            widths, heights = self.layout(inner, f)
            if heights and sum(heights) <= avail:
                break
            f -= 0.5
        else:
            f = c.s["table_min"]
            widths, heights = self.layout(inner, f)
            if not widths:
                c.r.err(c.slide_no, self.path, "columns do not fit the width even at %s pt. "
                        "Options: shorten headers and values, give the table the whole slide, "
                        "split it into two tables by column groups" % f)
                widths = [inner / len(self.cols)] * len(self.cols)
                heights = [avail / len(self.body_rows())] * len(self.body_rows())
            else:
                per = max(1, int(len(self.rows) * avail / sum(heights)) - 1)
                if per >= len(self.rows) / 2:
                    tip = ("keep up to %d rows and merge the rest into an \"Other\" row, split into two slides, "
                           "give the table the whole slide" % per)
                else:  # almost no room: the problem is not the rows but the neighbours
                    tip = ("put the table beside the neighbouring block instead of in a row under it, give it more "
                           "room (w), move the table to a separate slide")
                c.r.err(c.slide_no, self.path, "table does not fit the height even at %s pt. Options: %s"
                        % (f, tip))
        if f < c.s["table"] - 2:
            c.r.warn(c.slide_no, self.path, "table font size reduced to %s pt" % f)
        k = min(1.6, avail / sum(heights)) if sum(heights) < avail else 1.0
        heights = [hh * k for hh in heights]
        self.draw(slide, px, py, widths, heights, f)

    def draw(self, slide, x, y, widths, heights, f):
        c = self.ctx
        rows = self.body_rows()
        gf = slide.shapes.add_table(len(rows), len(widths), E(x), E(y), E(sum(widths)), E(sum(heights)))
        set_alt(gf, self.d.get("heading") or "Table")
        tbl = gf.table
        tbl.first_row = False
        tbl.horz_banding = False
        style = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
        if style is None:
            style = OxmlElement("a:tableStyleId")
            tbl._tbl.tblPr.append(style)
        style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # "No Style, No Grid"
        for j, wj in enumerate(widths):
            tbl.columns[j].width = E(wj)
        for i, hi in enumerate(heights):
            tbl.rows[i].height = E(hi)
        fh = max(7, f - 2)
        last = len(rows) - 1
        total = self.d.get("total")
        for i, (kind, cells) in enumerate(rows):
            if kind == "group":
                j = 0
                for g in cells:
                    span = g["span"]
                    if span > 1:
                        tbl.cell(i, j).merge(tbl.cell(i, j + span - 1))
                    self.fill_cell(tbl.cell(i, j), g["text"], fh + 1, True, c.c["text"], "left", None,
                                   {"B": None})
                    for jj in range(j + 1, j + span):
                        self.fill_cell(tbl.cell(i, jj), "", fh, False, c.c["text"], "left", None, {})
                    j += span
                continue
            for j, cell in enumerate(cells):
                col = self.cols[j]
                accent = col.get("accent")
                if kind == "head":
                    fill = c.c["accent"] if accent else None
                    color = "FFFFFF" if accent else c.c["muted"]
                    self.fill_cell(tbl.cell(i, j), cell["text"], fh, True, color, col["align"], fill,
                                   {"B": (1.25, c.c["rule"])}, anchor="bottom")
                    continue
                is_total = total and i == last
                bold = is_total or self.cell_bold(j, cell)
                color = c.tone(cell["tone"], "text") if cell.get("tone") else (
                    c.c["accent_text"] if accent else c.c["text"])
                borders = {"B": (0.5, c.c["line"])} if i < last else {}
                if is_total:
                    borders = {"T": (1.25, c.c["rule"])}
                self.fill_cell(tbl.cell(i, j), cell["text"], f, bold, color, col["align"],
                               c.c["accent_tint"] if accent else None, borders)
        self.draw_marks(slide, x, y, widths, heights, rows)

    def draw_marks(self, slide, x, y, widths, heights, rows):
        """Borders of accent columns and block dividers: shapes drawn over the table."""
        c = self.ctx
        xs = [x + sum(widths[:j]) for j in range(len(widths) + 1)]
        ys = [y + sum(heights[:i]) for i in range(len(heights) + 1)]
        head = next(i for i, (k, _) in enumerate(rows) if k == "head")
        if self.d.get("dividers") and self.d.get("header_groups"):
            j = 0
            for g in self.d["header_groups"][:-1]:
                j += int(g.get("span", 1))
                add_rect(slide, xs[j] - 0.007, ys[0], 0.014, ys[-1] - ys[0], c.c["rule"])
        for i in self.row_div:
            add_rect(slide, xs[0], ys[head + 1 + i] - 0.009, xs[-1] - xs[0], 0.018, c.c["rule"])
        for j, col in enumerate(self.cols):
            if col.get("frame"):
                add_box(slide, xs[j] + 0.01, ys[head] + 0.01, widths[j] - 0.02, ys[-1] - ys[head] - 0.02, None,
                        c.c["accent"], 0.04, 2)

    def fill_cell(self, cell, text, size, bold, color, align, fill, borders, anchor="middle"):
        c = self.ctx
        tcPr = cell._tc.get_or_add_tcPr()
        for child in list(tcPr):
            tcPr.remove(child)
        for side in "LRTB":
            ln = OxmlElement("a:ln" + side)
            b = borders.get(side)
            if b:
                ln.set("w", str(int(b[0] * 12700)))
                sf = OxmlElement("a:solidFill")
                clr = OxmlElement("a:srgbClr")
                clr.set("val", b[1])
                sf.append(clr)
                ln.append(sf)
            else:
                ln.set("w", "0")
                ln.append(OxmlElement("a:noFill"))
            tcPr.append(ln)
        if fill:
            sf = OxmlElement("a:solidFill")
            clr = OxmlElement("a:srgbClr")
            clr.set("val", fill)
            sf.append(clr)
            tcPr.append(sf)
        else:
            tcPr.append(OxmlElement("a:noFill"))
        cell.margin_left = cell.margin_right = E(self.CPAD)
        cell.margin_top = cell.margin_bottom = E(self.VPAD)
        cell.vertical_anchor = {"middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
        tf = cell.text_frame
        tf.word_wrap = True
        para = tf.paragraphs[0]
        para.alignment = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER}[align]
        para.line_spacing = Pt(size * LS)
        for seg, b in segments(str(text), bold):
            r = para.add_run()
            r.text = seg
            r.font.size, r.font.bold, r.font.name = Pt(size), b, c.font
            r.font.color.rgb = rgb(color)


# ---------------------------------------------------------------- chart

CHART_KINDS = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
    "percent_column": XL_CHART_TYPE.COLUMN_STACKED_100,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
    "percent_bar": XL_CHART_TYPE.BAR_STACKED_100,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "area": XL_CHART_TYPE.AREA,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "combo": XL_CHART_TYPE.COLUMN_CLUSTERED,  # columns; series with "line": true become a line (can use the right axis)
}


class ChartBlock(Block):
    keys = {"kind", "categories", "series", "labels", "legend", "format", "csv", "sheet"}
    flex = True

    def validate(self):
        d, c = self.d, self.ctx
        if d.get("csv"):
            data = load_table(c.path(d["csv"]), d.get("sheet"))
            d.setdefault("categories", [r[0] for r in data[1:]])
            d.setdefault("series", [{"name": data[0][j], "values": [to_number(r[j]) for r in data[1:]]}
                                    for j in range(1, len(data[0]))])
        kind = d.get("kind", "column")
        if kind not in CHART_KINDS:
            raise SpecError("unknown kind \"%s\"; allowed: %s" % (kind, ", ".join(CHART_KINDS)))
        cats, series = d.get("categories"), d.get("series")
        if not isinstance(cats, list) or not cats:
            raise SpecError("categories must be a non-empty list of axis labels")
        if not isinstance(series, list) or not series:
            raise SpecError("series must be a non-empty list of {name, values}")
        for i, s in enumerate(series):
            vals = s.get("values")
            if not isinstance(vals, list) or len(vals) != len(cats):
                raise SpecError("series[%d].values: need %d numbers (one per category), got %s"
                                % (i, len(cats), len(vals) if isinstance(vals, list) else "not a list"))
            try:
                s["values"] = [to_number(v) for v in vals]
            except ValueError:
                raise SpecError("series[%d].values: numbers only, no text" % i)
        if kind == "combo":
            lines = [sp for sp in series if sp.get("line")]
            if not lines or len(lines) == len(series):
                raise SpecError("combo needs both columns and lines: mark line series with the field \"line\": true, "
                                "and at least one series must stay as columns")
        if kind in ("pie", "doughnut"):
            if len(series) > 1:
                raise SpecError("pie/doughnut takes exactly one series")
            total = sum(v or 0 for v in series[0]["values"])
            # shares in percent (0.82 with format 0% or 82) must add up to a whole; counts outside 95-105 are left alone
            if ("%" in str(d.get("format", "")) or 0.95 <= total <= 1.05 or 95 <= total <= 105) \
                    and not (abs(total - 1) <= 0.01 or abs(total - 100) <= 1):
                c.r.err(c.slide_no, self.path, "the shares add up to %s instead of 100%%; fix the values or compute them in data"
                        % figures.fmt(total * (100 if total <= 1.05 else 1), None, False, c.t["_loc"]["decimal"] == "," and "ru" or "en"))
            if len(cats) > 6:
                c.r.warn(c.slide_no, self.path, "%d slices in a pie chart; keep up to 6 or use bar" % len(cats))
        elif len(cats) > 14:
            c.r.warn(c.slide_no, self.path, "%d categories; the labels will be small" % len(cats))
        self.kind = kind

    def body_min(self, w):
        return 1.8

    def body_nat(self, w):
        return 4.0

    def color(self, i, s):
        c = self.ctx
        if s.get("tone"):
            t = c.t["tones"].get(s["tone"], {})
            return t.get("series") or c.tone(s["tone"], "strong")
        pal = c.t["series"]
        return pal[i % len(pal)]

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        c, d = self.ctx, self.d
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, 1)
            py += p.height(c, inner, 1) + p.gap
        ch = y + h - self.pad - py
        if ch < 1.5:
            c.r.err(c.slide_no, self.path, "only %.1f inches left for the chart. Options: remove "
                    "neighbouring rows, put the chart beside the text, move it to a separate slide" % ch)
            ch = max(ch, 0.8)
        data = CategoryChartData()
        data.categories = [str(x) for x in d["categories"]]
        for s in d["series"]:
            data.add_series(str(s.get("name", "")), s["values"])
        gf = slide.shapes.add_chart(CHART_KINDS[self.kind], E(px), E(py), E(inner), E(ch), data)
        set_alt(gf, " ".join(str(self.d.get(k, "")) for k in ("heading", "subtitle")).strip() or "Chart")
        self.style(gf.chart)
        if self.kind == "combo":
            self.combo(gf.chart)

    def combo(self, chart):
        """Moves series with line: true from columns to a line chart; right: true puts them on the right axis.

        python-pptx supports only single-type charts, so the second chart is built in XML
        the way PowerPoint itself saves it: lineChart next to barChart, the right axis has its own pair of axes.
        """
        c, d = self.ctx, self.d
        area = chart._chartSpace.chart.plotArea
        bar = area.find(qn("c:barChart"))
        ids = [a.get("val") for a in bar.findall(qn("c:axId"))]
        sers = bar.findall(qn("c:ser"))
        right = any(sp.get("right") for sp in d["series"] if sp.get("line"))
        line = OxmlElement("c:lineChart")
        for tag, val in (("c:grouping", "standard"), ("c:varyColors", "0")):
            el = OxmlElement(tag)
            el.set("val", val)
            line.append(el)
        for el, sp in zip(sers, d["series"]):
            if sp.get("line"):
                for tag in ("c:invertIfNegative", "c:spPr", "c:dLbls"):
                    for x in el.findall(qn(tag)):
                        el.remove(x)
                line.append(el)
        mk = OxmlElement("c:marker")
        mk.set("val", "1")
        line.append(mk)
        axes = ["2094734552", "2094734553"] if right else ids
        for a in axes:
            el = OxmlElement("c:axId")
            el.set("val", a)
            line.append(el)
        bar.addnext(line)
        if right:
            last = area.findall(qn("c:valAx"))[-1]
            # the left axis hidden via delete passes its columns to the right scale, so hide its labels another way
            for tag, v in (("c:delete", "0"), ("c:tickLblPos", "none")):
                el = last.find(qn(tag))
                if el is not None:
                    el.set("val", v)
            # columns in the lower half, the line in the upper half, so the labels do not collide
            mx = last.find(qn("c:scaling")).find(qn("c:max"))
            bars = [v for sp in d["series"] if not sp.get("line") for v in sp["values"] if v is not None]
            if mx is not None and bars and max(bars) > 0:
                mx.set("val", "%g" % (max(bars) * 2.0))
            cat = OxmlElement("c:catAx")
            val = OxmlElement("c:valAx")
            for parent, kids in ((cat, [("c:axId", axes[0]), ("c:scaling", None), ("c:delete", "1"),
                                        ("c:axPos", "b"), ("c:majorTickMark", "out"), ("c:minorTickMark", "none"),
                                        ("c:tickLblPos", "nextTo"), ("c:crossAx", axes[1]),
                                        ("c:crosses", "autoZero"), ("c:auto", "1"), ("c:lblAlgn", "ctr"),
                                        ("c:lblOffset", "100"), ("c:noMultiLvlLbl", "0")]),
                                 (val, [("c:axId", axes[1]), ("c:scaling", None), ("c:delete", "0"),
                                        ("c:axPos", "r"), ("c:majorTickMark", "none"), ("c:minorTickMark", "none"),
                                        ("c:tickLblPos", "none"), ("c:spPr", None), ("c:crossAx", axes[0]),
                                        ("c:crosses", "max"),
                                        ("c:crossBetween", "between")])):
                for tag, v in kids:
                    el = OxmlElement(tag)
                    if tag == "c:spPr":  # axis without a line
                        ln_ = OxmlElement("a:ln")
                        ln_.append(OxmlElement("a:noFill"))
                        el.append(ln_)
                    elif tag == "c:scaling":
                        o = OxmlElement("c:orientation")
                        o.set("val", "minMax")
                        el.append(o)
                        top = max([v for sp in d["series"] if sp.get("right") for v in sp["values"] if v is not None]
                                  or [0])
                        if parent is val and top > 0:  # line in the upper part, above the columns
                            for t_, v_ in (("c:max", top * 1.15), ("c:min", -top)):
                                e_ = OxmlElement(t_)
                                e_.set("val", "%g" % v_)
                                el.append(e_)
                    else:
                        el.set("val", v)
                    parent.append(el)
            last.addnext(val)  # PowerPoint order: the right value axis, then the hidden category axis
            val.addnext(cat)
        from pptx.chart.plot import PlotFactory
        plot = PlotFactory(line, chart)
        specs = [sp for sp in d["series"] if sp.get("line")]
        n_bar = len(d["series"]) - len(specs)
        for i, (s_, sp) in enumerate(zip(plot.series, specs)):
            col = rgb(self.color(n_bar + i, sp))
            s_.smooth = False
            s_.format.line.color.rgb = col
            s_.format.line.width = Pt(2.5)
            s_.marker.style = XL_MARKER_STYLE.CIRCLE
            s_.marker.size = 7
            s_.marker.format.fill.solid()
            s_.marker.format.fill.fore_color.rgb = col
            s_.marker.format.line.color.rgb = col
        if d.get("labels", True):
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.font.size = Pt(c.s["chart"])
            dl.font.bold = True
            dl.font.color.rgb = rgb(c.c["text"])
            fmt = next((sp.get("format") for sp in specs if sp.get("format")), None)
            if fmt:
                dl.number_format = fmt
                dl.number_format_is_linked = False
            dl.show_value = True
            dl.position = XL_LABEL_POSITION.ABOVE

    def style(self, chart):
        c, d, kind = self.ctx, self.d, self.kind
        size = c.s["chart"]
        chart.font.name = c.font
        chart.font.size = Pt(size)
        chart.font.color.rgb = rgb(c.c["muted"])
        chart.has_title = False
        series = d["series"]
        round_ = kind in ("pie", "doughnut")
        legend = d.get("legend", len(series) > 1 or round_)
        chart.has_legend = bool(legend)
        if legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(size - 1)
        plot = chart.plots[0]
        if not round_:
            if kind != "line":
                plot.gap_width = 60 if len(series) == 1 else 80
            if kind.startswith(("stacked", "percent")):
                plot.overlap = 100
            va, ca = chart.value_axis, chart.category_axis
            va.has_major_gridlines = not d.get("labels", True)
            if va.has_major_gridlines:
                va.major_gridlines.format.line.color.rgb = rgb(c.c["line"])
            va.visible = not d.get("labels", True)
            va.format.line.fill.background()
            if d.get("format"):
                va.tick_labels.number_format = d["format"]
                va.tick_labels.number_format_is_linked = False
            ca.format.line.color.rgb = rgb(c.c["line"])
            ca.has_major_gridlines = False
            ca.tick_labels.font.size = Pt(size - 1)
            if kind.endswith("bar"):
                ca.reverse_order = True  # first category on top, as in a table
            vals = [v for sp in series for v in sp["values"] if v is not None]
            if kind == "combo":
                vals = [v for sp in series if not sp.get("line") for v in sp["values"] if v is not None]
            if kind in ("column", "bar", "combo") and d.get("labels", True) and vals and min(vals) >= 0 and max(vals) > 0:
                va.minimum_scale = 0
                va.maximum_scale = max(vals) * 1.15  # room for labels above the columns
        if d.get("labels", True):
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.font.size = Pt(size)
            dl.font.bold = True
            dl.font.color.rgb = rgb(c.c["text"])
            fmt = d.get("format")
            if kind.startswith("stacked"):  # zero segments get no label
                fmt = fmt or "General"
                fmt = fmt if ";" in fmt else "%s;-%s;;" % (fmt, fmt)
            if fmt:
                dl.number_format = fmt
                dl.number_format_is_linked = False
            dl.show_value = True
            pos = {"column": XL_LABEL_POSITION.OUTSIDE_END, "bar": XL_LABEL_POSITION.OUTSIDE_END,
                   "combo": XL_LABEL_POSITION.OUTSIDE_END,
                   "line": XL_LABEL_POSITION.ABOVE, "pie": XL_LABEL_POSITION.OUTSIDE_END}.get(kind)
            if kind.startswith(("stacked", "percent")):
                pos = XL_LABEL_POSITION.CENTER
                dl.font.color.rgb = rgb("FFFFFF")
            if pos is not None:  # a position is invalid for doughnut and area: PowerPoint treats the file as corrupt
                dl.position = pos
        if round_:
            plot.vary_by_categories = True
            for i, pt in enumerate(plot.series[0].points):
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = rgb(c.t["series"][i % len(c.t["series"])])
                pt.format.line.color.rgb = rgb("FFFFFF")
            if kind == "doughnut":
                hole = plot._element.find(qn("c:holeSize"))
                if hole is not None:
                    hole.set("val", "60")
            return
        if kind == "combo":
            series = [sp for sp in series if not sp.get("line")]
        for i, (s, spec) in enumerate(zip(plot.series, series)):
            col = rgb(self.color(i, spec))
            if kind == "line":
                s.smooth = False
                s.format.line.color.rgb = col
                s.format.line.width = Pt(2.5)
                s.marker.style = XL_MARKER_STYLE.CIRCLE
                s.marker.size = 7
                s.marker.format.fill.solid()
                s.marker.format.fill.fore_color.rgb = col
                s.marker.format.line.color.rgb = col
            else:
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = col
                s.format.line.fill.background()
                s.invert_if_negative = False


class GaugeBlock(Block):
    """Gauges: a half-ring with the share of the maximum and a big number inside, one per element of items.

    The half-ring is a real PowerPoint doughnut chart: a third, invisible slice takes
    the lower half of the circle, so the value is edited in the chart data like in any chart.
    """
    keys = {"items", "value", "max", "label", "note", "unit"}
    flex = True

    def validate(self):
        d = self.d
        items = d.get("items") or ([{k: d[k] for k in ("value", "max", "label", "note", "unit", "tone") if k in d}]
                                   if "value" in d else None)
        if not isinstance(items, list) or not items:
            raise SpecError("gauge needs value (a number) or items, a list of {value, label}")
        for i, it in enumerate(items):
            try:
                it["_v"] = float(to_number(it.get("value")))
                it["_max"] = float(to_number(it.get("max", 100)))
            except (TypeError, ValueError):
                raise SpecError("items[%d]: value and max must be numbers" % i)
            if it["_max"] <= 0 or not 0 <= it["_v"] <= it["_max"]:
                raise SpecError("items[%d]: value must be between 0 and max (%g)" % (i, it["_max"]))
        self.items = items
        # more than six: several rows of equal size: 8 → 4 + 4, 10 → 5 + 5
        self.nrows = -(-len(items) // 6)
        self.per = -(-len(items) // self.nrows)

    def unit(self, it):
        u = it.get("unit", self.d.get("unit"))
        return u if u is not None else ("%" if it["_max"] == 100 else "")

    def text_h(self, it, cw, f):
        c = self.ctx
        ps = [P(it.get("label", ""), f, True, align="center")] if it.get("label") else []
        if it.get("note"):
            ps.append(P(it["note"], f - 1, color=c.c["muted"], space=1, align="center"))
        return paras_height(c, ps, cw, 1) if ps else 0, ps

    def dims(self, w, h=None):
        n = self.per
        cw = (w - 0.2 * (n - 1)) / n
        f = self.ctx.s["body"]
        th = max(self.text_h(it, cw, f)[0] for it in self.items)
        r = min(cw * 0.42, 1.6)
        if h is not None:
            r = max(0.35, min(r, (h - 0.35 * (self.nrows - 1)) / self.nrows - th - 0.12))
        return cw, r, th

    def body_min(self, w):
        cw, r, th = self.dims(w)
        return self.nrows * (0.35 + th + 0.12) + 0.35 * (self.nrows - 1)

    def body_nat(self, w):
        cw, r, th = self.dims(w)
        return self.nrows * (r + th + 0.12) + 0.35 * (self.nrows - 1)

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        c = self.ctx
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, 1)
            py += p.height(c, inner, 1) + p.gap
        avail = y + h - self.pad - py
        cw, r, th = self.dims(inner, avail)
        row_h = r + th + 0.12
        top0 = py + max(0, (avail - self.nrows * row_h - 0.35 * (self.nrows - 1)) / 2)
        for i, it in enumerate(self.items):
            q, k = divmod(i, self.per)
            top = top0 + q * (row_h + 0.35)
            cx = px + k * (cw + 0.2) + cw / 2
            data = CategoryChartData()
            data.categories = ["value", "rest", ""]
            data.add_series(str(it.get("label", "")), [it["_v"], it["_max"] - it["_v"], it["_max"]])
            gf = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(cx - r), E(top), E(2 * r), E(2 * r), data)
            ch = gf.chart
            ch.has_legend = False
            ch.has_title = False
            plot = ch.plots[0]
            plot.vary_by_categories = True
            el = plot._element
            for tag, val in (("c:firstSliceAng", "270"), ("c:holeSize", "68")):
                x_ = el.find(qn(tag))
                if x_ is not None:
                    x_.set("val", val)
            area = ch._chartSpace.chart.plotArea  # ring fills the whole rectangle, no margins
            lay = area.find(qn("c:layout"))
            if lay is None:
                lay = OxmlElement("c:layout")
                area.insert(0, lay)
            ml = OxmlElement("c:manualLayout")
            for tag, val in (("c:layoutTarget", "inner"), ("c:xMode", "edge"), ("c:yMode", "edge"),
                             ("c:x", "0"), ("c:y", "0"), ("c:w", "1"), ("c:h", "1")):
                e_ = OxmlElement(tag)
                e_.set("val", val)
                ml.append(e_)
            lay.append(ml)
            fill = c.tone(it["tone"], "strong") if it.get("tone") else c.c["accent"]
            for j, pt in enumerate(plot.series[0].points):
                if j == 2:
                    pt.format.fill.background()
                else:
                    pt.format.fill.solid()
                    pt.format.fill.fore_color.rgb = rgb(fill if j == 0 else c.c["line"])
                pt.format.line.fill.background()
            val = "%g%s" % (round(it["_v"], 1), self.unit(it))
            vs = min(float(c.s["kpi"]), r * 0.55 * 72 / LS)
            while vs > 9 and c.m.width(val, vs, True) > r * 1.15:  # the number fits into the ring hole
                vs -= 1
            vh = vs * LS / 72
            add_paras(c, slide, cx - r, top + r - vh * 0.95, 2 * r, vh, [P(val, vs, True, align="center")], 1,
                      anchor="bottom")
            _, ps = self.text_h(it, cw, c.s["body"])
            if ps:
                add_paras(c, slide, cx - cw / 2, top + r + 0.08, cw, th, ps, 1)


class BarsBlock(Block):
    """Columns and bars drawn as shapes: labels with any text, a target line, its own color per column.

    Needed where a PowerPoint chart looks heavier than the references: "15 h 35 m" above a column,
    a red dashed target, one highlighted column. The data is edited in the shape text, not in Excel,
    so chart stays the default and bars is used for compact cards.
    """
    keys = {"categories", "series", "direction", "stacked", "target", "unit", "total", "legend"}
    flex = True

    def validate(self):
        d = self.d
        cats, series = d.get("categories"), d.get("series")
        if not isinstance(cats, list) or not cats:
            raise SpecError("categories must be a non-empty list of labels")
        if not isinstance(series, list) or not series:
            raise SpecError("series must be a non-empty list of {name, values}")
        for i, sp in enumerate(series):
            vals = sp.get("values")
            if not isinstance(vals, list) or len(vals) != len(cats):
                raise SpecError("series[%d].values: need %d numbers (one per category)" % (i, len(cats)))
            try:
                sp["_v"] = [to_number(v) or 0.0 for v in vals]
            except ValueError:
                raise SpecError("series[%d].values: numbers only; write label text in labels" % i)
            if any(v < 0 for v in sp["_v"]):
                raise SpecError("series[%d].values: bars does not draw negative values; use chart" % i)
            for key in ("labels", "tones"):
                if key in sp and (not isinstance(sp[key], list) or len(sp[key]) != len(cats)):
                    raise SpecError("series[%d].%s: need %d values, use null for empty ones" % (i, key, len(cats)))
        if d.get("direction", "vertical") not in ("vertical", "horizontal"):
            raise SpecError("direction must be vertical (columns) or horizontal (bars)")
        self.horiz = d.get("direction") == "horizontal"
        self.stacked = bool(d.get("stacked")) and len(series) > 1
        sums = [sum(sp["_v"][k] for sp in series) for k in range(len(cats))]
        self.top = max(sums if self.stacked else [v for sp in series for v in sp["_v"]])
        if d.get("target"):
            self.top = max(self.top, float(to_number(d["target"].get("value"))))
        if self.top <= 0:
            raise SpecError("all values are zero; nothing to draw")
        if len(cats) * (1 if self.stacked else len(series)) > 40:
            c = self.ctx
            c.r.warn(c.slide_no, self.path, "more than 40 columns; labels cannot be read, use chart or a table")

    def color(self, i, sp, k):
        c = self.ctx
        t = (sp.get("tones") or [None] * (k + 1))[k] or sp.get("tone")
        if t:
            return c.tone(t, "strong")
        return c.t["series"][i % len(c.t["series"])]

    def text(self, sp, k):
        if sp.get("labels") and sp["labels"][k] is not None:
            return str(sp["labels"][k])
        return self.num(sp["_v"][k])

    def num(self, v):
        return fmt_num(int(v) if float(v).is_integer() else round(v, 2), self.ctx.t.get("decimal", ",")) + \
            str(self.d.get("unit", ""))

    def legend_h(self, f):
        return f * LS / 72 + 0.1 if len(self.d["series"]) > 1 and self.d.get("legend", True) else 0

    def body_min(self, w):
        f = self.ctx.s["chart"]
        n = len(self.d["categories"])
        per = 1 if self.stacked else len(self.d["series"])
        if self.horiz:
            return self.legend_h(f) + n * (per * 0.12 + 0.08)
        return self.legend_h(f) + 1.4

    def body_nat(self, w):
        f = self.ctx.s["chart"]
        n = len(self.d["categories"])
        per = 1 if self.stacked else len(self.d["series"])
        if self.horiz:
            return self.legend_h(f) + n * (per * 0.2 + 0.16)
        return self.legend_h(f) + 3.0

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        c = self.ctx
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, 1)
            py += p.height(c, inner, 1) + p.gap
        f = float(c.s["chart"])
        if self.legend_h(f):
            self.draw_legend(slide, px, py, f)
            py += self.legend_h(f)
        avail = y + h - self.pad - py
        if avail < self.body_min(inner) - self.legend_h(f) - 0.01:
            c.r.err(c.slide_no, self.path, "columns do not fit. Options: give the block more room, "
                    "merge small categories into \"Other\", use chart or a table")
        (self.draw_h if self.horiz else self.draw_v)(slide, px, py, inner, avail, f)

    def draw_legend(self, slide, x, y, f):
        c = self.ctx
        s = f / 72 * 0.8
        for i, sp in enumerate(self.d["series"]):
            add_rect(slide, x, y + 0.03, s, s, c.tone(sp["tone"], "strong") if sp.get("tone")
                     else c.t["series"][i % len(c.t["series"])])
            name = str(sp.get("name", ""))
            add_paras(c, slide, x + s + 0.05, y - 0.02, c.m.width(name, f - 1, False) + 0.1, f * LS / 72,
                      [P(name, f - 1, False, c.c["muted"])], 1)
            x += s + 0.05 + c.m.width(name, f - 1, False) + 0.3

    def label_w(self, f):
        sp_all = self.d["series"]
        return max(self.ctx.m.width(self.text(sp, k), f - 1, True) for sp in sp_all
                   for k in range(len(self.d["categories"]))) + 0.1

    def draw_h(self, slide, x, y, w, h, f):
        c, d = self.ctx, self.d
        cats, series = d["categories"], d["series"]
        name_w = min(max(c.m.width(str(t), f - 1, False) for t in cats) + 0.15, w * 0.4)
        lab_w = self.label_w(f)
        bw_all = w - name_w - lab_w - 0.05
        per = 1 if self.stacked else len(series)
        row_h = min(h / len(cats), per * 0.28 + 0.3)
        y += (h - row_h * len(cats)) / 2  # few bars: keep them together in the centre
        bar = min(0.28, (row_h - 0.08) / per)
        for k, cat in enumerate(cats):
            ry = y + k * row_h
            add_paras(c, slide, x, ry, name_w - 0.1, row_h, [P(cat, f - 1, False, c.c["text"], align="right")], 1,
                      anchor="middle")
            by = ry + (row_h - bar * per) / 2
            bx = x + name_w
            for i, sp in enumerate(series):
                v = sp["_v"][k]
                bl = bw_all * v / self.top
                if bl > 0.003:
                    add_rect(slide, bx, by, bl, bar * 0.86, self.color(i, sp, k))
                if self.stacked:
                    if bl > c.m.width(self.text(sp, k), f - 2, True) + 0.06:
                        add_paras(c, slide, bx, by, bl, bar * 0.86, [P(self.text(sp, k), f - 2, True, "FFFFFF",
                                                                         align="center")], 1, anchor="middle")
                    bx += bl
                else:
                    if v or (sp.get("labels") or [None] * (k + 1))[k] is not None:
                        add_paras(c, slide, bx + bl + 0.05, by - 0.02, lab_w, bar, [P(self.text(sp, k), f - 1, True)],
                                  1, anchor="middle")
                    by += bar
            if self.stacked and d.get("total", True):
                add_paras(c, slide, bx + 0.05, by - 0.02, lab_w, bar,
                          [P(self.num(sum(sp["_v"][k] for sp in series)), f - 1, True)], 1, anchor="middle")
        self.draw_target(slide, x + name_w, y, bw_all, h, f, True)

    def draw_v(self, slide, x, y, w, h, f):
        c, d = self.ctx, self.d
        cats, series = d["categories"], d["series"]
        lab = (d.get("target") or {}).get("label")
        lab_w = c.m.width(str(lab), f - 1, False) + 0.15 if lab else 0
        full_w, w = w, w - lab_w  # the target label gets its own strip on the right, so it never covers a column value
        cat_h = max(c.m.lines(str(t), f - 1, False, w / len(cats) - 0.05) for t in cats) * (f - 1) * LS / 72 + 0.08
        top_pad = (f - 1) * LS / 72 + 0.06
        plot_h = h - cat_h - top_pad
        base = y + top_pad + plot_h
        per = 1 if self.stacked else len(series)
        gw = w / len(cats)
        bar = min(0.55, gw * 0.7 / per)
        add_rect(slide, x, base, w, 0.01, c.c["line"])
        for k, cat in enumerate(cats):
            gx = x + k * gw + (gw - bar * per) / 2
            add_paras(c, slide, x + k * gw, base + 0.04, gw, cat_h, [P(cat, f - 1, False, c.c["muted"],
                                                                       align="center")], 1)
            by = base
            for i, sp in enumerate(series):
                v = sp["_v"][k]
                bh = plot_h * v / self.top
                bx = gx if self.stacked else gx + i * bar
                if bh > 0.003:
                    add_rect(slide, bx + bar * 0.07, by - bh, bar * 0.86, bh, self.color(i, sp, k))
                t = self.text(sp, k)
                if self.stacked:
                    if bh > (f - 2) * LS / 72 + 0.02 and c.m.width(t, f - 2, True) < bar:
                        add_paras(c, slide, bx, by - bh, bar, bh, [P(t, f - 2, True, "FFFFFF", align="center")], 1,
                                  anchor="middle")
                    by -= bh
                elif v or (sp.get("labels") or [None] * (k + 1))[k] is not None:
                    lw = max(bar, c.m.width(t, f - 1, True) + 0.1)
                    add_paras(c, slide, bx + bar / 2 - lw / 2, base - bh - top_pad, lw, top_pad,
                              [P(t, f - 1, True, align="center")], 1, anchor="bottom")
            if self.stacked and d.get("total", True):
                t = self.num(sum(sp["_v"][k] for sp in series))
                lw = max(bar, c.m.width(t, f - 1, True) + 0.1)
                add_paras(c, slide, gx + bar / 2 - lw / 2, by - top_pad, lw, top_pad,
                          [P(t, f - 1, True, align="center")], 1, anchor="bottom")
        self.draw_target(slide, x, y + top_pad, full_w, plot_h, f, False)

    def draw_target(self, slide, x, y, w, h, f, horiz):
        """Target: a red dashed line across the columns with a label at the edge."""
        c, t = self.ctx, self.d.get("target")
        if not t:
            return
        v = float(to_number(t.get("value")))
        if horiz:
            tx = x + w * v / self.top
            ln = slide.shapes.add_connector(1, E(tx), E(y), E(tx), E(y + h))
        else:
            ty = y + h - h * v / self.top
            ln = slide.shapes.add_connector(1, E(x), E(ty), E(x + w), E(ty))
        ln.line.color.rgb = rgb(c.t["milestone"])
        ln.line.width = Pt(1.25)
        ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        if t.get("label"):
            lab = str(t["label"])
            lw = c.m.width(lab, f - 1, False) + 0.1
            lh = (f - 1) * LS / 72
            if horiz:
                tb = add_paras(c, slide, tx + 0.04, y - lh - 0.04, lw, lh,
                               [P(lab, f - 1, False, c.t["milestone"])], 1)
            else:
                tb = add_paras(c, slide, x + w - lw, ty - lh / 2, lw, lh,
                               [P(lab, f - 1, False, c.t["milestone"], align="center")], 1, anchor="middle")
            tb.fill.solid()
            tb.fill.fore_color.rgb = rgb(c.c["card"])


class SchemeBlock(Block):
    """Architecture diagram: columns with groups of systems, systems as tiles, links as arrows with a label.

    The model gives only the composition: which groups are in which column, which systems are in a group, who
    is linked to whom. Sizes, font size, wrapping and arrow routing are computed by the script. There is no limit on the number of columns,
    systems and links: long names wrap, a wide diagram goes into two bands, tall
    groups split into two or three columns, distant arrows run along separate lanes.
    """
    keys = {"columns", "links", "legend"}
    flex = True
    F_MAX, F_MIN = 12.0, 5.0

    def validate(self):
        d = self.d
        cols = d.get("columns")
        if not isinstance(cols, list) or not cols:
            raise SpecError("columns must be a list of columns; a column is a list of groups {id, title, items}")
        self.groups = {}
        for i, col in enumerate(cols):
            if isinstance(col, dict):
                col = col.get("groups")
            if not isinstance(col, list) or not col:
                raise SpecError("columns[%d]: a column must be a non-empty list of groups" % i)
            cols[i] = col
            for j, g in enumerate(col):
                where = "columns[%d][%d]" % (i, j)
                if not isinstance(g, dict) or not g.get("title"):
                    raise SpecError("%s: a group needs a title" % where)
                items = g.get("items", [])
                if not isinstance(items, list):
                    raise SpecError("%s.items must be a list of systems" % where)
                g["items"] = [it if isinstance(it, dict) else {"text": str(it)} for it in items]
                gid = str(g.get("id", g["title"]))
                if gid in self.groups:
                    raise SpecError("%s: id \"%s\" is already used by another group" % (where, gid))
                self.groups[gid] = g
                g["_col"] = i
                g["_n"] = max(1, int(g.get("cols", 1)))
        for k, ln in enumerate(d.get("links", [])):
            for end in ("from", "to"):
                if str(ln.get(end)) not in self.groups:
                    raise SpecError("links[%d].%s \"%s\": no group with this id; available: %s"
                                    % (k, end, ln.get(end), ", ".join(self.groups)))
        self.set_bands(1)

    # ---- bands and column positions

    def set_bands(self, nb):
        """Splits columns into nb bands of equal width, each band with at least two columns."""
        n = len(self.d["columns"])
        nb = max(1, min(nb, n // 2))
        w = [max(g["_n"] for g in col) for col in self.d["columns"]]
        bands, start = [], 0
        for b in range(nb):
            left = nb - b  # how many bands are still to split, including this one
            if left == 1:
                bands.append(list(range(start, n)))
                break
            k, acc, goal = start, 0, sum(w[start:]) / left
            while k < n and acc + w[k] <= goal + 1e-9:
                acc += w[k]
                k += 1
            k = max(start + 2, min(k, n - 2 * (left - 1)))
            bands.append(list(range(start, k)))
            start = k
        self.bands = bands

    def widths(self, inner):
        cols = self.d["columns"]
        texts = [str(ln.get("text", "")) for ln in self.d.get("links", [])]
        gap = min(1.3, max(0.4, max([self.ctx.m.width(t, 7, False) / 2 + 0.2 for t in texts] + [0])))
        longest = max(len(b) for b in self.bands)
        # many columns: the gaps shrink, but not below 0.25 inch: arrows run in them
        gap = max(0.25, min(gap, inner * 0.2 / max(longest - 1, 1)))
        inner = inner - self.corridor_w()
        weights = [max(g["_n"] for g in col) for col in cols]
        cw = [0.0] * len(cols)
        for band in self.bands:
            tot = sum(weights[i] for i in band)
            for i in band:
                cw[i] = (inner - gap * (len(band) - 1)) * weights[i] / tot
        return gap, cw

    def plan(self, inner):
        """Column positions by x (from the left edge of the diagram) and the gaps between them."""
        gap, cw = self.widths(inner)
        pos, gaps = {}, {}
        for b, band in enumerate(self.bands):
            x = self.corridor_w()
            for i, ci in enumerate(band):
                pos[ci] = (x, cw[ci], b, i)
                x += cw[ci]
                if i < len(band) - 1:
                    gaps[(b, i)] = x
                x += gap
        return gap, cw, pos, gaps

    def corridor_links(self):
        if len(self.bands) < 3:
            return []
        band = {ci: b for b, cols in enumerate(self.bands) for ci in cols}
        return [ln for ln in self.d.get("links", [])
                if abs(band[self.col(ln, "from")] - band[self.col(ln, "to")]) > 1]

    def corridor_w(self):
        n = len(self.corridor_links())
        return 0.1 + 0.12 * n if n else 0.0

    def col(self, ln, end):
        return self.groups[str(ln[end])]["_col"]

    def kind(self, ln, pos):
        (_, _, ba, ia), (_, _, bb, ib) = pos[self.col(ln, "from")], pos[self.col(ln, "to")]
        if self.col(ln, "from") == self.col(ln, "to"):
            return "v"
        return "adj" if ba == bb and abs(ia - ib) == 1 else "far"  # far includes links across bands

    def side(self, ln, end, pos):
        pa, pb = pos[self.col(ln, "from")], pos[self.col(ln, "to")]
        if self.col(ln, "from") == self.col(ln, "to"):
            return "v"
        if pa[2] == pb[2]:
            return "right" if (pa[0] < pb[0]) == (end == "from") else "left"
        # between bands: exit into the nearest gap of its own band
        p = pos[self.col(ln, end)]
        last = len(self.bands[p[2]]) - 1
        if end == "from":
            return "right" if p[3] < last else "left"
        return "left" if p[3] > 0 else "right"

    def gap_key(self, ln, end, pos):
        p = pos[self.col(ln, end)]
        return (p[2], p[3] if self.side(ln, end, pos) == "right" else p[3] - 1)

    def lanes(self, inner):
        """Lanes under the bands for distant arrows: arrows that do not overlap in x share a lane.

        An arrow within a band runs along the lane under its band; between neighbouring bands, along the lane between them.
        An arrow across a band exits onto the lane at the source, goes along the left corridor to the lane
        at the target and then along it to the target. Returns the number of lanes under each band and, for each arrow,
        the list of (band of the lane, lane number) for its horizontal segments.
        """
        gap, cw, pos, gaps = self.plan(inner)
        busy = [[] for _ in self.bands]
        where = {}

        def take(b, xa, xb):
            for k, lane in enumerate(busy[b]):
                if all(xb < s_ or xa > e for s_, e in lane):
                    lane.append((xa, xb))
                    return b, k
            busy[b].append([(xa, xb)])
            return b, len(busy[b]) - 1

        far = [ln for ln in self.d.get("links", []) if self.kind(ln, pos) == "far"]
        for ln in sorted(far, key=lambda l: -abs(gaps[self.gap_key(l, "from", pos)] -
                                                 gaps[self.gap_key(l, "to", pos)])):
            ga, gb = gaps[self.gap_key(ln, "from", pos)], gaps[self.gap_key(ln, "to", pos)]
            sb, tb = pos[self.col(ln, "from")][2], pos[self.col(ln, "to")][2]
            if abs(sb - tb) <= 1:
                xa, xb = sorted((ga, gb))
                where[id(ln)] = [take(min(sb, tb), xa - 0.05, xb + gap + 0.05)]
            else:  # across a band: two lanes and a corridor
                bs = sb if sb < tb else sb - 1
                bt = tb - 1 if sb < tb else tb
                where[id(ln)] = [take(bs, 0, ga + gap + 0.05), take(bt, 0, gb + gap + 0.05)]
        return [len(x) for x in busy], where

    # ---- sizes

    def title_h(self, g, w, f):
        return self.ctx.m.lines(str(g["title"]), f + 1, True, w - 0.16) * (f + 1) * LS / 72

    def row_hs(self, g, w, f):
        """Heights of tile rows: a row is as tall as its longest label, long names wrap."""
        n = g["_n"]
        iw = (w - 0.16 - 0.06 * (n - 1)) / n
        hs = []
        for r in range(0, len(g["items"]), n):
            k = max(self.ctx.m.lines(it["text"], f, bool(it.get("mark")), iw - 0.08) for it in g["items"][r:r + n])
            hs.append(k * f * LS / 72 + 0.07)
        return hs

    def group_h(self, g, w, f):
        rows = self.row_hs(g, w, f)
        return 0.06 + self.title_h(g, w, f) + 0.06 + sum(rows) + 0.035 * max(len(rows) - 1, 0) + 0.08

    def col_h(self, ci, w, f):
        col = self.d["columns"][ci]
        return sum(self.group_h(g, w, f) for g in col) + 0.15 * (len(col) - 1)

    def band_hs(self, inner, f):
        _, cw = self.widths(inner)
        return [max(self.col_h(ci, cw[ci], f) for ci in band) for band in self.bands]

    @staticmethod
    def bus_h(n):
        return 0.2 + 0.2 * n if n else 0.0

    def legend_h(self, f):
        return f * LS / 72 + 0.15 if self.d.get("legend") else 0

    def total_h(self, inner, f):
        counts, _ = self.lanes(inner)
        return sum(self.band_hs(inner, f)) + sum(self.bus_h(n) for n in counts) + \
            0.2 * (len(self.bands) - 1) + self.legend_h(f)

    def bad_words(self, inner, f):
        """Words that do not fit into a tile or a group title and would break in the middle.

        PowerPoint wraps a line after a hyphen and a slash, so parts split by them count as words.
        """
        m = self.ctx.m
        _, cw = self.widths(inner)
        out = []
        for ci, col in enumerate(self.d["columns"]):
            w = cw[ci]
            for g in col:
                iw = (w - 0.16 - 0.06 * (g["_n"] - 1)) / g["_n"] - 0.08
                out += [wd for wd in re.split(r"[\s/-]+", str(g["title"]))
                        if m.width(wd, f + 1, True) > (w - 0.16) * 0.96]
                out += [wd for it in g["items"] for wd in re.split(r"[\s/-]+", it["text"])
                        if m.width(wd, f, bool(it.get("mark"))) > iw * 0.96]
        return out

    def body_min(self, w):
        return self.total_h(w, 6.0)

    def body_nat(self, w):
        return self.total_h(w, 10.0)

    # ---- fitting

    def best_f(self, inner, avail):
        f = self.F_MAX
        while f > self.F_MIN and (self.total_h(inner, f) > avail or self.bad_words(inner, f)):
            f -= 0.5
        return f

    def grow(self, inner, avail):
        """Splits the longest groups of the tallest column into two or three columns while the font size grows."""
        f, changed = self.best_f(inner, avail), []
        while f < 9:
            _, cw = self.widths(inner)
            tall = max(range(len(cw)), key=lambda i: self.col_h(i, cw[i], f))
            g = max(self.d["columns"][tall], key=lambda g: len(g["items"]) / g["_n"])
            if g["_n"] >= 3 or len(g["items"]) <= g["_n"]:
                break
            g["_n"] += 1
            f2 = self.best_f(inner, avail)
            if f2 <= f:
                g["_n"] -= 1
                break
            f = f2
            changed.append(g)
        return f, changed

    def fit(self, inner, avail):
        """Chooses the number of bands and the group layout so that the font size comes out largest."""
        c = self.ctx
        n = len(self.d["columns"])
        start = {k: g["_n"] for k, g in self.groups.items()}

        def reset():
            for k, g in self.groups.items():
                g["_n"] = start[k]

        sizes = {}
        for nb in range(1, max(1, min(4, n // 2)) + 1):
            reset()
            self.set_bands(nb)
            sizes[nb] = self.grow(inner, avail)[0]
        # an extra band only if it noticeably increases the font size
        nb = min(k for k in sizes if sizes[k] >= max(sizes.values()) - 1.0)
        reset()
        self.set_bands(nb)
        f, changed = self.grow(inner, avail)
        if nb > 1:
            c.r.note(c.slide_no, self.path, "diagram is wide, so it is placed in %d bands: %s" % (nb, "; ".join(
                "columns %d–%d" % (b[0] + 1, b[-1] + 1) for b in self.bands)))
        for g in dict((id(g), g) for g in changed).values():
            c.r.note(c.slide_no, self.path, "group \"%s\" is split into %d columns to make the diagram larger"
                     % (g["title"], g["_n"]))
        return f

    # ---- drawing

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        c, d = self.ctx, self.d
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, 1)
            py += p.height(c, inner, 1) + p.gap
        avail = y + h - self.pad - py
        n = len(d["columns"])
        f = self.fit(inner, avail)
        self.gap, cw, pos, gaps = self.plan(inner)
        counts, self.where = self.lanes(inner)
        tips = ("Options: give the diagram the whole slide (neighbouring blocks go in a row below or on the next slide), "
                "split it into two slides, columns 1–%d and %d–%d, collapse minor systems of a group "
                "into one tile \"… and N more\"" % ((n + 1) // 2, (n + 1) // 2 + 1, n))
        if self.total_h(inner, f) > avail + 0.01:
            c.r.err(c.slide_no, self.path, "diagram does not fit even at %s pt. %s" % (f, tips))
        elif f < 7:
            c.r.warn(c.slide_no, self.path, "diagram is small (%s pt). %s" % (f, tips))
        bad = sorted(set(self.bad_words(inner, f)))
        if bad:
            c.r.warn(c.slide_no, self.path, "words %s do not fit in the tiles and break by letters. "
                     "Options: shorten them, remove cols from their groups, give the diagram more width"
                     % ", ".join("\"%s\"" % b for b in bad[:5]))
        py += max(0.0, (avail - self.total_h(inner, f)) / 2)  # short diagram: centred in the card
        self.px, self.bottoms = px, []
        by = py
        for b, band in enumerate(self.bands):
            body = max(self.col_h(ci, cw[ci], f) for ci in band)
            for ci in band:
                col = d["columns"][ci]
                gx = px + pos[ci][0]
                extra = body - self.col_h(ci, cw[ci], f) if len(col) == 1 else 0
                gy = by
                for g in col:
                    gh = self.group_h(g, cw[ci], f) + extra
                    self.draw_group(slide, g, gx, gy, cw[ci], gh, f)
                    g["_box"] = (gx, gy, cw[ci], gh)
                    gy += gh + 0.15
            self.bottoms.append(by + body)
            by += body + self.bus_h(counts[b]) + 0.2
        self.draw_links(slide, f, pos, gaps)
        if d.get("legend"):
            self.draw_legend(slide, px, by - 0.2 + 0.08, f)

    def draw_group(self, slide, g, x, y, w, h, f):
        c = self.ctx
        mark = g.get("mark")
        add_box(slide, x, y, w, h, c.c["accent_tint"] if mark else c.c["card"],
                c.c["accent"] if mark else c.c["line"], 0.06, 1 if mark else 0.75)
        th = self.title_h(g, w, f)
        add_paras(c, slide, x + 0.08, y + 0.06, w - 0.16, th, [P(g["title"], f + 1, True, align="center")], 1)
        n = g["_n"]
        iw = (w - 0.16 - 0.06 * (n - 1)) / n
        iy = y + 0.06 + th + 0.06
        for r, rh in enumerate(self.row_hs(g, w, f)):
            for q, it in enumerate(g["items"][r * n:(r + 1) * n]):
                ix = x + 0.08 + q * (iw + 0.06)
                on = it.get("mark")
                fill = c.tone(it["tone"], "tint") if it.get("tone") else (c.c["accent_tint"] if on else c.c["card"])
                border = c.tone(it["tone"], "border") if it.get("tone") else (c.c["accent"] if on else c.c["muted"])
                add_box(slide, ix, iy, iw, rh, fill, border, 0.04, 0.75)
                add_paras(c, slide, ix + 0.04, iy, iw - 0.08, rh,
                          [P(it["text"], f, bool(on), c.c["accent_text"] if on else c.c["text"], align="center")],
                          1, anchor="middle")
            iy += rh + 0.035

    def draw_links(self, slide, f, pos, gaps):
        """Neighbouring columns: an arrow across the gap; distant ones: into the gap, along their own lane, to the target.

        Arrow ends on the same side of a group are spread over its height, verticals in one
        gap over its width; labels are drawn after the lines, on a white backing.
        """
        c = self.ctx
        links = self.d.get("links", [])
        fs = min(f - 1, 7)
        labels = []

        def label(*args, fill=False, **kw):
            labels.append((args, kw, fill))

        corridor = [id(ln) for ln in self.corridor_links()]
        ends, gap_users = {}, {}
        for ln in links:
            for end in ("from", "to"):
                ends.setdefault((str(ln[end]), self.side(ln, end, pos)), []).append((id(ln), end))
                if self.kind(ln, pos) == "far":
                    gap_users.setdefault(self.gap_key(ln, end, pos), []).append((id(ln), end))

        def end_xy(ln, end):
            g = self.groups[str(ln[end])]
            gx, gy, gw, gh = g["_box"]
            key = (str(ln[end]), self.side(ln, end, pos))
            lst = ends[key]
            i, n = lst.index((id(ln), end)), len(lst)
            if key[1] == "v":
                return gx + gw * (i + 1) / (n + 1), None
            top = gy + 0.06 + self.title_h(g, gw, f)
            return (gx + gw if key[1] == "right" else gx), top + (gy + gh - top) * (i + 1) / (n + 1)

        def gap_x(ln, end):
            key = self.gap_key(ln, end, pos)
            lst = gap_users[key]
            return self.px + gaps[key] + self.gap * (lst.index((id(ln), end)) + 1) / (len(lst) + 1)

        for ln in links:
            ga, gb = self.groups[str(ln["from"])], self.groups[str(ln["to"])]
            t = str(ln.get("text", ""))
            both = ln.get("both")
            kind = self.kind(ln, pos)
            if kind == "v":  # one column: a vertical
                ax, ay, aw, ah = ga["_box"]
                bx, by, bw, bh = gb["_box"]
                x1 = end_xy(ln, "from")[0]
                y1, y2 = (ay + ah, by) if ay < by else (ay, by + bh)
                self.line(slide, x1, y1, x1, y2, tail=True, head=both)
                if t:
                    label(x1 + 0.05, (y1 + y2) / 2 - fs * LS / 144, c.m.width(t, fs, False) + 0.1, fs * LS / 72,
                          [P(t, fs, False, c.c["muted"])], 1)
                continue
            x1, y1 = end_xy(ln, "from")
            x2, y2 = end_xy(ln, "to")
            if kind == "adj":
                ax, ay, aw, ah = ga["_box"]
                bx, by, bw, bh = gb["_box"]
                lo, hi = max(ay, by), min(ay + ah, by + bh)
                if len(ends[(str(ln["from"]), self.side(ln, "from", pos))]) == 1 and \
                        len(ends[(str(ln["to"]), self.side(ln, "to", pos))]) == 1 and hi - lo > 0.3:
                    y1 = y2 = lo + min(0.45, (hi - lo) / 2)
                if abs(y1 - y2) > 0.01:
                    mx = (x1 + x2) / 2
                    self.line(slide, x1, y1, mx, y1, head=both)
                    self.line(slide, mx, y1, mx, y2)
                    self.line(slide, mx, y2, x2, y2, tail=True)
                else:
                    self.line(slide, x1, y1, x2, y2, tail=True, head=both)
                if t:
                    tw = self.gap - 0.04
                    th = paras_height(c, [P(t, fs)], tw, 1)
                    label(min(x1, x2) + 0.02, y1 - th - 0.03, tw, th,
                          [P(t, fs, False, c.c["muted"], align="center")], 1, anchor="bottom", fill=True)
                continue
            # distant link: into the gap next to the group, along the lane under the band, into the gap at the target
            xa, xb = gap_x(ln, "from"), gap_x(ln, "to")
            segs = self.where[id(ln)]
            yl = self.bottoms[segs[0][0]] + 0.2 + 0.2 * segs[0][1]
            self.line(slide, x1, y1, xa, y1, head=both)
            self.line(slide, xa, y1, xa, yl)
            if len(segs) == 2:  # across a band: along the corridor on the left
                xc = self.px + 0.08 + 0.12 * corridor.index(id(ln))
                y3 = self.bottoms[segs[1][0]] + 0.2 + 0.2 * segs[1][1]
                self.line(slide, xa, yl, xc, yl)
                self.line(slide, xc, yl, xc, y3)
                self.line(slide, xc, y3, xb, y3)
                xa, yl = xc, y3  # label on the segment at the target
            else:
                self.line(slide, xa, yl, xb, yl)
            self.line(slide, xb, yl, xb, y2)
            self.line(slide, xb, y2, x2, y2, tail=True)
            if t:
                tw = c.m.width(t, fs, False) + 0.1
                if abs(xb - xa) > tw + 0.1:  # label on the lane
                    lx, ly = (xa + xb) / 2 - tw / 2, yl - fs * LS / 144
                else:  # lane shorter than the label: label at the vertical to the target
                    lx, ly = xb + 0.04, (yl + y2) / 2 - fs * LS / 144
                label(lx, ly, tw, fs * LS / 72, [P(t, fs, False, c.c["muted"], align="center")], 1,
                      anchor="middle", fill=True)
        for args, kw, fill in labels:
            tb = add_paras(c, slide, *args, **kw)
            if fill:
                tb.fill.solid()
                tb.fill.fore_color.rgb = rgb(c.c["card"])

    def line(self, slide, x1, y1, x2, y2, tail=False, head=False):
        con = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, E(x1), E(y1), E(x2), E(y2))
        con.line.color.rgb = rgb(self.ctx.c["muted"])
        con.line.width = Pt(1)
        el = con.line._get_or_add_ln()
        for tag, on in (("a:headEnd", head), ("a:tailEnd", tail)):
            if on:
                e_ = OxmlElement(tag)
                e_.set("type", "triangle")
                el.append(e_)

    def draw_legend(self, slide, x, y, f):
        c = self.ctx
        names = self.d["legend"] if isinstance(self.d["legend"], dict) else {}
        s = f * 1.3 / 72
        for key, fill, border in (("mark", c.c["accent_tint"], c.c["accent"]), ("plain", c.c["card"], c.c["muted"])):
            if key not in names:
                continue
            add_box(slide, x, y, s * 2, s, fill, border, 0.03, 0.75)
            t = str(names[key])
            add_paras(c, slide, x + s * 2 + 0.06, y - 0.02, c.m.width(t, f, False) + 0.1, s + 0.04,
                      [P(t, f, False, c.c["muted"])], 1, anchor="middle")
            x += s * 2 + 0.06 + c.m.width(t, f, False) + 0.35


# ---------------------------------------------------------------- roadmap and Gantt chart

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# Words the script itself puts on slides. The language is picked from the deck text, so nobody has to set it.
# shortcut: only English and Russian; add a language here when a deck in it shows English labels.
LOCALES = {
    "en": {"months": MONTHS, "quarter": "Q{q} {y}", "roman": False, "short_year": "'%02d", "from": "from %s → ",
           "decimal": ".", "milestone": "Milestone", "key": "Key task",
           "status": {"done": "Done", "work": "In progress", "plan": "Planned", "late": "Delayed",
                      "risk": "At risk", "ok": "Ready to launch"}},
    "ru": {"months": ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"],
           "quarter": "{q} кв. {y}", "roman": True, "short_year": "%02d", "from": "с %s → ",
           "decimal": ",", "milestone": "Веха", "key": "Ключевая задача",
           "status": {"done": "Сделано", "work": "В работе", "plan": "План", "late": "Отстаёт",
                      "risk": "Под угрозой", "ok": "Готово к запуску"}},
}
NOT_TEXT = {"type", "kind", "tone", "tones", "status", "csv", "sheet", "path", "theme", "template", "id", "after",
            "date", "start", "end", "today", "format", "direction", "lang", "from", "to"}


def detect_lang(spec, base="."):
    """Language of the slide labels: an explicit "lang", else the script of the deck text, else the system locale."""
    lang = spec.get("lang")
    if lang in LOCALES:
        return lang
    letters = []

    def walk(v, key=None):
        if isinstance(v, str) and key not in NOT_TEXT:
            letters.extend(ch for ch in v if ch.isalpha())
        elif isinstance(v, dict):
            for k, x in v.items():
                walk(x, k)
            if isinstance(v.get("csv"), str):  # the table text is deck text too
                try:
                    walk(load_table(sources.local(base, v["csv"]), v.get("sheet")))
                except Exception:
                    pass  # the block itself reports a bad file
        elif isinstance(v, list):
            for x in v:
                walk(x, key)
    walk(spec.get("slides"))
    walk(spec.get("footer"))
    if len(letters) >= 20:
        cyr = sum("\u0400" <= ch <= "\u04ff" for ch in letters)
        return "ru" if cyr * 2 > len(letters) else "en"
    import locale
    sys_lang = (locale.getlocale()[0] or os.environ.get("LC_ALL") or os.environ.get("LANG") or "").lower()
    return "ru" if sys_lang.startswith("ru") else "en"


def apply_locale(theme, lang):
    """Fills what the theme leaves out (status labels, decimal mark) with the words of the deck language."""
    loc = theme["_loc"] = LOCALES[lang]
    theme.setdefault("decimal", loc["decimal"])
    for code, st in theme["status"].items():
        st.setdefault("label", loc["status"].get(code, code))
    return theme


def quarter_label(loc, q, year):
    n = (q % 12) // 3 + 1
    return loc["quarter"].format(q=("I", "II", "III", "IV")[n - 1] if loc["roman"] else n, y=year)
DATE_RE = re.compile(r"^\s*(\d{4})(?:[-.](\d{1,2}))?(?:[-.](\d{1,2}))?\s*$")
QUARTER_RE = re.compile(r"^\s*(?:(\d{4})\s*[-\s]?\s*[QqКк]([1-4])|[QqКк]([1-4])\s*[-\s'’]?\s*(\d{2,4}))\s*$")  # К = Russian "квартал"


def parse_date(v, edge):
    """Date as a number of months from year zero. edge: start is the period start, end is the period end, mid is the middle.

    Understands 2027-07-29, 2027-07, 2027-Q3, Q3 2027 and 2027.
    """
    import calendar
    t = str(v).strip()
    m = QUARTER_RE.match(t)
    if m:
        year = int(m.group(1) or m.group(4))
        year += 2000 if year < 100 else 0
        q = int(m.group(2) or m.group(3))
        a, b = year * 12 + (q - 1) * 3, year * 12 + q * 3
        return {"start": a, "end": b, "mid": (a + b) / 2.0}[edge]
    m = DATE_RE.match(t)
    if not m:
        raise SpecError("date \"%s\" not understood: write 2027-07-29, 2027-07 or 2027-Q3" % v)
    y = int(m.group(1))
    if not m.group(2):
        a, b = y * 12, y * 12 + 12
        return {"start": a, "end": b, "mid": (a + b) / 2.0}[edge]
    mo = int(m.group(2))
    if not 1 <= mo <= 12:
        raise SpecError("month in date \"%s\" must be from 1 to 12" % v)
    base = y * 12 + mo - 1
    if m.group(3):
        days = calendar.monthrange(y, mo)[1]
        d = min(int(m.group(3)), days)
        return base + {"start": d - 1, "end": d, "mid": d - 0.5}[edge] / float(days)
    return {"start": base, "end": base + 1, "mid": base + 0.5}[edge]


class RoadmapBlock(Block):
    """Time bars: lanes (rows), stages with statuses, milestones and a "today" line.

    Built from PowerPoint shapes: this way bars with labels, milestones and several stages in a row
    look like the reference roadmaps and are edited by ordinary dragging.
    """
    keys = {"start", "end", "scale", "columns", "lanes", "tasks", "today", "legend", "csv", "sheet", "checks"}
    flex = True
    min_scale = 1.0
    NAME_MIN, NAME_MAX = 1.5, 3.2
    ITEM_KEYS = ("start", "end", "date", "status", "text", "tone", "id", "after", "key")

    def validate(self):
        d, c = self.d, self.ctx
        if d.get("csv"):
            lanes = self.from_table(load_table(c.path(d["csv"]), d.get("sheet")))
            if d.get("type") == "gantt":  # one task per row; the table lane becomes the gray note under the name
                d.setdefault("tasks", [dict({k: v for k, v in it.items() if k != "text"}, name=it["text"],
                                            note=ln["name"] if ln["name"] != it["text"] else None)
                                       for ln in lanes for it in ln["items"]])
            else:
                d.setdefault("lanes", lanes)
        if self.d.get("type") == "gantt" or d.get("tasks"):
            tasks = d.get("tasks")
            if not isinstance(tasks, list) or not tasks:
                raise SpecError("tasks must be a non-empty list of tasks {name, start, end, status}")
            lanes = []
            for t in tasks:
                item = {k: t[k] for k in self.ITEM_KEYS if k in t}
                lanes.append({"name": t.get("name", ""), "note": t.get("note"), "cells": t.get("cells", []),
                              "items": [item]})
            d["lanes"] = lanes
        lanes = d.get("lanes")
        if not isinstance(lanes, list) or not lanes:
            raise SpecError("lanes must be a non-empty list of rows {name, items}")
        self.ncols = len(d.get("columns", []))
        lo, hi = [], []
        for i, ln in enumerate(lanes):
            items = ln.get("items", [])
            if not isinstance(items, list):
                raise SpecError("lanes[%d].items must be a list" % i)
            cells = ln.get("cells", [])
            if len(cells) > self.ncols:
                raise SpecError("lanes[%d].cells: %d values but columns has %d" % (i, len(cells), self.ncols))
            for j, it in enumerate(items):
                where = "lanes[%d].items[%d]" % (i, j)
                if "date" in it:
                    it["_a"] = it["_b"] = parse_date(it["date"], "mid")
                elif "start" in it and "end" in it:
                    it["_a"], it["_b"] = parse_date(it["start"], "start"), parse_date(it["end"], "end")
                    if it["_b"] <= it["_a"]:
                        raise SpecError("%s: end is earlier than start" % where)
                else:
                    raise SpecError("%s: need start and end (a stage) or date (a milestone)" % where)
                st = it.get("status", "plan")
                if st not in c.t["status"]:
                    raise SpecError("%s: unknown status \"%s\"; allowed: %s"
                                    % (where, st, ", ".join(c.t["status"])))
                it["_name"] = str(it.get("text") or ln.get("name") or it.get("date") or where)
                lo.append(it["_a"])
                hi.append(it["_b"])
        if not lo:
            raise SpecError("lanes has no stages or milestones")
        a = parse_date(d["start"], "start") if d.get("start") else min(lo)
        b = parse_date(d["end"], "end") if d.get("end") else max(hi)
        span = b - a
        scale = d.get("scale") or ("month" if span <= 13 else "quarter")
        if scale not in ("month", "quarter"):
            raise SpecError("scale must be month or quarter")
        step = 1 if scale == "month" else 3
        self.a = int(a // step * step)
        self.b = int(-(-b // step) * step)
        self.scale = scale
        if self.b - self.a > 36:
            c.r.warn(c.slide_no, self.path, "roadmap is longer than three years; the labels will be small")
        self.today = parse_date(d["today"], "mid") if d.get("today") else None
        self.ids = {}
        for ln in lanes:
            for it in ln.get("items", []):
                if it.get("id") is not None:
                    self.ids[str(it["id"])] = it
        for ln in lanes:
            for it in ln.get("items", []):
                if it.get("after") is not None and str(it["after"]) not in self.ids:
                    raise SpecError("after \"%s\" of \"%s\": no stage with this id" % (it["after"], it["_name"]))
        if d.get("checks", True):
            self.check_plan(lanes)
        self.clip(lanes)
        for ln in lanes:
            ln["_rows"] = self.pack(ln.get("items", []))
        if sum(len(ln["_rows"]) for ln in lanes) > 24:
            c.r.warn(c.slide_no, self.path, "more than 24 bars; split the roadmap into two slides")

    # Russian and English status words, matched as substrings of the lowercased cell; order matters
    STATUS_WORDS = (("выполн", "done"), ("готово к", "ok"), ("готов", "done"), ("сделан", "done"),
                    ("закрыт", "done"), ("в работе", "work"), ("работ", "work"), ("сдвиг", "late"),
                    ("просроч", "late"), ("риск", "risk"), ("план", "plan"),
                    ("ready", "ok"), ("done", "done"), ("complete", "done"), ("in progress", "work"), ("progress", "work"),
                    ("delay", "late"), ("late", "late"), ("overdue", "late"), ("at risk", "risk"), ("risk", "risk"),
                    ("plan", "plan"))
    COLUMN_WORDS = {"name": ("задача", "работа", "этап", "название", "name", "task", "work", "stage"),
                    "start": ("начало", "старт", "start", "с "), "end": ("конец", "окончание", "срок", "end", "finish", "due", "до"),
                    "date": ("веха", "дата", "date", "milestone"), "status": ("статус", "status"),
                    "lane": ("блок", "строка", "направление", "домен", "lane", "row", "area", "stream", "domain", "team", "команда", "поток"),
                    "key": ("ключев", "wow", "key"), "id": ("id", "№", "номер"),
                    "after": ("после", "зависит", "after", "depends", "предшеств")}

    def from_table(self, data):
        """Builds lanes from a table: columns are recognised by headers (Задача/Task, Начало/Start, Конец/End, Статус/Status, Блок/Lane...)."""
        head = [h.strip().lower() for h in data[0]]
        col = {}
        for key, words in self.COLUMN_WORDS.items():
            for i, h in enumerate(head):
                if i not in col.values() and any(h == w.strip() or h.startswith(w) for w in words):
                    col[key] = i
                    break
        if "name" not in col or not ({"start", "end"} <= set(col) or "date" in col):
            raise SpecError("table columns not found: need \"Task\" and \"Start\" with \"End\" (or \"Milestone\"); "
                            "found: %s" % ", ".join(data[0]))
        lanes, order = {}, []
        for r in data[1:]:
            get = lambda k: r[col[k]].strip() if k in col and col[k] < len(r) else ""
            if not get("name"):
                continue
            it = {"text": get("name")}
            st = get("status").lower()
            codes = {v for _, v in self.STATUS_WORDS}
            # in a table the status is written as a word ("in progress") or as a code, like in the spec ("work")
            it["status"] = st if st in codes else next((v for w, v in self.STATUS_WORDS if w in st), "plan")
            if get("start") and get("end"):
                it["start"], it["end"] = get("start"), get("end")
            elif get("date") or get("end"):
                it["date"] = get("date") or get("end")
            else:
                continue
            for k in ("id", "after"):
                if get(k):
                    it[k] = get(k)
            if get("key").lower() in ("да", "yes", "1", "true", "+", "x", "wow", "ключевая", "key"):
                it["key"] = True
            lane = get("lane") or it["text"]
            if lane not in lanes:
                lanes[lane] = {"name": lane, "items": []}
                order.append(lane)
            lanes[lane]["items"].append(it)
        if not order:
            raise SpecError("the table has no row with a task and dates")
        return [lanes[k] for k in order]

    def check_plan(self, lanes):
        """Warns about things that make a roadmap look untrustworthy."""
        c, r = self.ctx, self.ctx.r
        bars = [it for ln in lanes for it in ln.get("items", []) if "date" not in it]
        long_ = [it["_name"] for it in bars if it["_b"] - it["_a"] > 6.01]
        if long_:
            r.warn(c.slide_no, self.path, "long bars (over 6 months): %s. They look untrustworthy; "
                   "split them into stages of 1–3 months" % ", ".join("\"%s\"" % n for n in long_[:4]))
        if bars:
            lo, hi = int(min(it["_a"] for it in bars)), int(-(-max(it["_b"] for it in bars) // 1))
            load = [sum(1 for it in bars if it["_a"] < m + 1 - 1e-6 and it["_b"] > m + 1e-6) for m in range(lo, hi)]
            empty = [lo + i for i, n in enumerate(load) if n == 0]
            if empty:
                r.warn(c.slide_no, self.path, "no work at all in months %s; check that the plan does not break off"
                       % ", ".join("%s %d" % (MONTHS[m % 12], m // 12) for m in empty[:6]))
            if len(load) >= 4:
                avg = sum(load) / float(len(load))
                top = max(load)
                if top >= 2 * avg and top - avg >= 3:
                    m = lo + load.index(top)
                    r.warn(c.slide_no, self.path, "in %s %d there are %d works at once, %.0f on average; the load "
                           "is uneven, spread the plan out" % (MONTHS[m % 12], m // 12, top, avg))
        for ln in lanes:
            items = ln.get("items", [])
            for it in items:
                pre = self.ids.get(str(it.get("after"))) if it.get("after") is not None else None
                if pre is not None and it["_a"] < pre["_b"] - 0.02:
                    r.warn(c.slide_no, self.path, "\"%s\" starts before \"%s\" ends, although it follows it"
                           % (it["_name"], pre["_name"]))
                if "date" in it and pre is None:
                    lane_bars = [b for b in items if "date" not in b]
                    if lane_bars and not any(b["_b"] <= it["_a"] + 0.05 for b in lane_bars):
                        r.warn(c.slide_no, self.path, "before milestone \"%s\" no work ends in its row: "
                               "put the milestone after the work that leads to it" % it["_name"])

    def clip(self, lanes):
        """Stages outside the grid are cut off, and the label shows where they continue: "→ 2028"."""
        for ln in lanes:
            keep = []
            for it in ln.get("items", []):
                if it["_b"] <= self.a or it["_a"] >= self.b:
                    self.ctx.r.warn(self.ctx.slide_no, self.path, "\"%s\" is outside the grid %s–%s and is not shown"
                                    % (it["_name"], self.d.get("start", ""), self.d.get("end", "")))
                    continue
                if it["_b"] > self.b + 1e-6:
                    m = int(it["_b"] - 1e-6)  # last month of the stage: the year if it goes into the next one, otherwise the month
                    it["_tail"] = " → %s" % (m // 12 if m // 12 > (self.b - 1) // 12 else self.ctx.t["_loc"]["months"][m % 12])
                    it["_b"] = float(self.b)
                if it["_a"] < self.a - 1e-6:
                    m = int(it["_a"])
                    it["_head"] = self.ctx.t["_loc"]["from"] % (m // 12 if m // 12 < self.a // 12 else self.ctx.t["_loc"]["months"][m % 12])
                    it["_a"] = float(self.a)
                keep.append(it)
            ln["items"] = keep

    def label(self, it):
        text = str(it.get("text", ""))
        if it.get("key"):
            text = "★ " + text
        return it.get("_head", "") + text + it.get("_tail", "")

    def footnotes(self, w, f):
        """Labels that do not fit in their bar go to footnotes under the roadmap (the number is in the bar)."""
        name_w, col_w = self.geometry(w, f)
        x0 = name_w + sum(col_w) + 0.1
        tw = w - x0
        bar = f * 2.0 / 72
        out = []
        for ln in self.d["lanes"]:
            for row in ln["_rows"]:
                for it in row:
                    it.pop("_fn", None)
                    text = self.label(it)
                    if "date" in it or not text.strip():
                        continue
                    bw = self.x_of(it["_b"], 0, tw) - self.x_of(it["_a"], 0, tw) - 0.03
                    if self.ctx.m.width(text, f, True) + bar * 0.8 > bw:
                        out.append(text)
                        it["_fn"] = len(out)
        return out

    def notes_paras(self, notes, f):
        return [P("   ".join("%d — %s" % (i, t) for i, t in enumerate(notes, 1)), f - 0.5, color=self.ctx.c["muted"])]

    def notes_h(self, w, f):
        notes = self.footnotes(w, f)
        return paras_height(self.ctx, self.notes_paras(notes, f), w, 1) + 0.08 if notes else 0

    @staticmethod
    def pack(items):
        """Distributes the stages of a row over sub-rows so that bars do not overlap."""
        rows = []
        # shortcut: a milestone label sits right of the diamond and takes about 1.5 scale steps; measure the text
        # width instead if milestones with long labels meet in one row
        end = lambda x: x["_a"] + 1.5 if "date" in x else x["_b"]
        for it in sorted(items, key=lambda x: x["_a"]):
            for r in rows:
                if end(r[-1]) <= it["_a"] + 1e-6:
                    r.append(it)
                    break
            else:
                rows.append([it])
        return rows or [[]]

    def geometry(self, w, f):
        m = self.ctx.m
        d = self.d
        names = [m.width(plain(ln.get("name", "")), f + 1, True) for ln in d["lanes"]]
        notes = [m.width(plain(ln.get("note") or ""), f - 1, False) for ln in d["lanes"]]
        name_w = min(max(max(names + notes) + 0.15, self.NAME_MIN), self.NAME_MAX, w * 0.3)
        col_w = []
        for j, title in enumerate(d.get("columns", [])):
            vals = [str(ln.get("cells", [])[j]) for ln in d["lanes"] if j < len(ln.get("cells", []))]
            col_w.append(min(max([m.width(v, f, True) for v in vals + [title]] + [0.4]) + 0.15, 1.6))
        return name_w, col_w

    def lane_heights(self, w, f):
        c = self.ctx
        name_w, _ = self.geometry(w, f)
        bar = f * 2.0 / 72
        out = []
        for ln in self.d["lanes"]:
            rows = len(ln["_rows"])
            th = paras_height(c, self.lane_paras(ln, f), name_w - 0.1, 1)
            out.append(max(rows * (bar + 0.05) + 0.06, th + 0.1))
        return out

    def lane_paras(self, ln, f):
        c = self.ctx
        ps = [P(ln.get("name", ""), f + 1, True)]
        if ln.get("note"):
            ps.append(P(ln["note"], f - 1, color=c.c["muted"], space=1))
        return ps

    def used_status(self):
        return sorted({it.get("status", "plan") for ln in self.d["lanes"] for it in ln.get("items", [])
                       if "date" not in it}, key=list(self.ctx.t["status"]).index)

    def extra_h(self, f, w):
        head = (f * LS / 72 + 0.08) * (2 if self.scale == "month" else 1) + 0.04
        legend = f * 1.8 / 72 + 0.12 if self.d.get("legend", True) else 0
        return head + legend + self.notes_h(w, f)

    def body_min(self, w):
        f = self.ctx.s["roadmap_min"]
        return self.extra_h(f, w) + sum(self.lane_heights(w, f))

    def body_nat(self, w):
        f = self.ctx.s["roadmap"]
        return (self.extra_h(f, w) + sum(self.lane_heights(w, f))) * 1.3

    def x_of(self, t, x0, tw):
        return x0 + (t - self.a) / float(self.b - self.a) * tw

    def render(self, slide, x, y, w, h):
        self.card(slide, x, y, w, h)
        c, d = self.ctx, self.d
        px, py, inner = x + self.pad, y + self.pad, w - 2 * self.pad
        for p in self.head():
            p.render(c, slide, px, py, inner, 1)
            py += p.height(c, inner, 1) + p.gap
        avail = y + h - self.pad - py
        f = float(c.s["roadmap"])
        while f > c.s["roadmap_min"] and self.extra_h(f, inner) + sum(self.lane_heights(inner, f)) > avail:
            f -= 0.5
        lh = self.lane_heights(inner, f)
        extra = self.extra_h(f, inner)
        need = extra + sum(lh)
        if need > avail + 1e-6:
            c.r.err(c.slide_no, self.path, "roadmap does not fit. Options: merge stages, "
                    "split the roadmap into two slides by lanes or by half-years, make the scale coarser (quarters)")
        else:
            lh = [v * min(2.4, (avail - extra) / sum(lh)) for v in lh]
        notes = self.footnotes(inner, f)
        name_w, col_w = self.geometry(inner, f)
        x0 = px + name_w + sum(col_w) + 0.1
        tw = px + inner - x0
        self.draw_header(slide, px, py, name_w, col_w, x0, tw, f)
        hy = py + (f * LS / 72 + 0.08) * (2 if self.scale == "month" else 1) + 0.04
        grid_h = sum(lh)
        self.draw_grid(slide, x0, hy, tw, grid_h)
        yy = hy
        bar = f * 2.0 / 72
        for i, (ln, hh) in enumerate(zip(d["lanes"], lh)):
            if i:
                add_rect(slide, px, yy, inner, 0.008, c.c["line"])
            ps = self.lane_paras(ln, f)
            add_paras(c, slide, px, yy, name_w - 0.1, hh, ps, 1, anchor="middle")  # centred, like the bars
            cx = px + name_w
            for j, cw in enumerate(col_w):
                cells = ln.get("cells", [])
                if j < len(cells):
                    add_paras(c, slide, cx, yy, cw - 0.1, hh, [P(cells[j], f, True)], 1, anchor="middle")
                cx += cw
            rows = ln["_rows"]
            top = yy + (hh - len(rows) * (bar + 0.05) + 0.05) / 2
            for r, items in enumerate(rows):
                by = top + r * (bar + 0.05)
                for it in items:
                    self.draw_item(slide, it, x0, tw, by, bar, f)
            yy += hh
        if self.today is not None and self.a <= self.today <= self.b:
            tx = self.x_of(self.today, x0, tw)
            add_rect(slide, tx - 0.008, hy - 0.04, 0.016, grid_h + 0.04, c.t["milestone"])
        self.draw_links(slide)
        ly = yy + 0.12
        if d.get("legend", True):
            self.draw_legend(slide, px, ly, f)
            ly += f * 1.8 / 72 + 0.04
        if notes:
            ps = self.notes_paras(notes, f)
            add_paras(c, slide, px, ly, inner, paras_height(c, ps, inner, 1), ps, 1)

    def draw_header(self, slide, px, py, name_w, col_w, x0, tw, f):
        c = self.ctx
        rh = f * LS / 72 + 0.08
        cx = px + name_w
        for title, cw in zip(self.d.get("columns", []), col_w):
            add_paras(c, slide, cx, py + (rh if self.scale == "month" else 0), cw, rh,
                      [P(title, f, True, c.c["muted"])], 1)
            cx += cw
        top_y = py
        if self.scale == "month":
            q0 = self.a // 3 * 3
            q = q0
            while q < self.b:
                a, b = max(q, self.a), min(q + 3, self.b)
                label = quarter_label(c.t["_loc"], q, q // 12)
                add_paras(c, slide, self.x_of(a, x0, tw) + 0.04, top_y, self.x_of(b, x0, tw) - self.x_of(a, x0, tw),
                          rh, [P(label, f, True)], 1)
                q += 3
            for mth in range(self.a, self.b):
                xa = self.x_of(mth, x0, tw)
                add_paras(c, slide, xa, top_y + rh, self.x_of(mth + 1, x0, tw) - xa, rh,
                          [P(c.t["_loc"]["months"][mth % 12], f, False, c.c["muted"], align="center")], 1)
        else:
            qw = self.x_of(3 + self.a, x0, tw) - x0
            long_ = c.m.width(quarter_label(c.t["_loc"], 6, 2027), f, True) + 0.1 <= qw
            for q in range(self.a, self.b, 3):
                yr = q // 12
                label = quarter_label(c.t["_loc"], q, yr if long_ else c.t["_loc"]["short_year"] % (yr % 100))
                add_paras(c, slide, self.x_of(q, x0, tw), top_y, qw, rh,
                          [P(label, f, True, align="center")], 1)
        add_rect(slide, px, py + rh * (2 if self.scale == "month" else 1), x0 - px + tw, 0.014, c.c["rule"])

    def draw_grid(self, slide, x0, y, tw, h):
        c = self.ctx
        step = 1 if self.scale == "month" else 3
        for t in range(self.a, self.b + 1, step):
            strong = t % 3 == 0 if self.scale == "month" else t % 12 == 0
            add_rect(slide, self.x_of(t, x0, tw) - 0.004, y, 0.008, h, "D5D7DC" if strong else c.c["line"])

    def draw_item(self, slide, it, x0, tw, by, bar, f):
        c = self.ctx
        st = c.t["status"][it.get("status", "plan")]
        text = self.label(it)
        if "date" in it:
            s = bar * 0.8
            mx = self.x_of(it["_a"], x0, tw)
            it["_box"] = (mx - s / 2, mx + s / 2, by + bar / 2)
            shp = add_rect(slide, mx - s / 2, by + (bar - s) / 2, s, s, c.tone(it["tone"], "strong")
                           if it.get("tone") else c.t["milestone"], MSO_SHAPE.DIAMOND)
            label = text or str(it["date"])
            add_paras(c, slide, mx + s / 2 + 0.05, by, c.m.width(label, f, True) + 0.15, bar,
                      [P(label, f, True)], 1, anchor="middle")
            return shp
        xa, xb = self.x_of(it["_a"], x0, tw) + 0.015, self.x_of(it["_b"], x0, tw) - 0.015
        fill = c.tone(it["tone"], "strong") if it.get("tone") else st["fill"]
        it["_box"] = (xa, xb, by + bar / 2)
        shp = add_box(slide, xa, by, xb - xa, bar, fill, st.get("border"), radius=bar / 2, width_pt=1.25)
        if not text.strip():
            return shp
        if it.get("_fn"):  # did not fit: a footnote number, inside the bar if there is room, otherwise right after it
            mark = str(it["_fn"])
            inside = c.m.width(mark, f, True) + bar * 0.6 <= xb - xa
            add_paras(c, slide, xa if inside else xb + 0.03, by, xb - xa if inside else c.m.width(mark, f, True) + 0.12,
                      bar, [P(mark, f, True, st["text"] if inside else None, align="center")], 1, anchor="middle")
        else:
            add_paras(c, slide, xa, by, xb - xa, bar, [P(text, f, True, st["text"], align="center")], 1,
                      anchor="middle")
        return shp

    def draw_links(self, slide):
        """Dependency arrows: from the end of the after stage to the start of the dependent stage or milestone."""
        from pptx.enum.shapes import MSO_CONNECTOR
        c = self.ctx
        for ln in self.d["lanes"]:
            for it in ln.get("items", []):
                pre = self.ids.get(str(it.get("after"))) if it.get("after") is not None else None
                if pre is None or "_box" not in pre or "_box" not in it:
                    continue
                (_, x1, y1), (x2, _, y2) = pre["_box"], it["_box"]
                kind = MSO_CONNECTOR.STRAIGHT if abs(y1 - y2) < 0.01 else MSO_CONNECTOR.ELBOW
                con = slide.shapes.add_connector(kind, E(x1), E(y1), E(max(x2, x1 + 0.05)), E(y2))
                con.line.color.rgb = rgb(c.c["muted"])
                con.line.width = Pt(1)
                ln_el = con.line._get_or_add_ln()
                tail = OxmlElement("a:tailEnd")
                tail.set("type", "triangle")
                tail.set("w", "sm")
                tail.set("len", "sm")
                ln_el.append(tail)

    def draw_legend(self, slide, x, y, f):
        c = self.ctx
        names = self.d.get("legend") if isinstance(self.d.get("legend"), dict) else {}
        bar = f * 1.6 / 72
        for key in self.used_status():
            st = c.t["status"][key]
            add_box(slide, x, y, bar * 2.2, bar, st["fill"], st.get("border"), radius=bar / 2, width_pt=1)
            label = names.get(key, st["label"])
            add_paras(c, slide, x + bar * 2.2 + 0.08, y - 0.01, c.m.width(label, f, False) + 0.1, bar + 0.04,
                      [P(label, f, False, c.c["muted"])], 1, anchor="middle")
            x += bar * 2.2 + 0.08 + c.m.width(label, f, False) + 0.3
        if any("date" in it for ln in self.d["lanes"] for it in ln.get("items", [])):
            s = bar
            add_rect(slide, x, y, s, s, c.t["milestone"], MSO_SHAPE.DIAMOND)
            label = names.get("milestone", c.t["_loc"]["milestone"])
            add_paras(c, slide, x + s + 0.08, y - 0.01, c.m.width(label, f, False) + 0.1, bar + 0.04,
                      [P(label, f, False, c.c["muted"])], 1, anchor="middle")
            x += s + 0.08 + c.m.width(label, f, False) + 0.3
        if any(it.get("key") for ln in self.d["lanes"] for it in ln.get("items", [])):
            label = "★ " + names.get("key", c.t["_loc"]["key"])
            add_paras(c, slide, x, y - 0.01, c.m.width(label, f, False) + 0.1, bar + 0.04,
                      [P(label, f, False, c.c["muted"])], 1, anchor="middle")


BLOCKS = {"text": TextBlock, "kpi": KpiBlock, "table": TableBlock, "chart": ChartBlock,
          "image": ImageBlock, "timeline": TimelineBlock, "gauge": GaugeBlock,
          "bars": BarsBlock, "scheme": SchemeBlock, "roadmap": RoadmapBlock, "gantt": RoadmapBlock}


# ---------------------------------------------------------------- slides

SLIDE_KEYS = {"type", "title", "subtitle", "kicker", "rows", "blocks", "notes", "date", "author", "number", "auto"}


class Builder:
    def __init__(self, spec, base_dir, out, prs=None, report=None):
        """prs is an already open presentation: new slides are added after its slides (edit mode)."""
        self.spec, self.base, self.out = spec, base_dir, out
        self.marker = None  # mark in the file properties: build uses it to recognise its earlier output and overwrite it
        self.report = report or Report()
        tpl = spec.get("template")
        if prs is None and tpl:
            if not isinstance(tpl, str) or os.path.splitext(tpl)[1].lower() not in (".pptx", ".potx"):
                raise SpecError("template must be a path to a .pptx or .potx file, not %r" % (tpl,))
            path = tpl if os.path.isabs(tpl) else os.path.join(base_dir, tpl)
            if not os.path.isfile(path):
                raise SpecError("template not found: %s" % tpl)
            try:
                prs = open_presentation(path)
            except Exception as e:
                raise SpecError("template %s cannot be opened as a presentation (%s). Options: re-save it in "
                                "PowerPoint as .pptx or build without template" % (tpl, type(e).__name__))
            drop_slides(prs)
        palette = template_palette(prs) if prs is not None and spec.get("template_colors", True) else None
        theme = spec.get("theme", "default")
        if not isinstance(theme, str):
            raise SpecError("theme must be a string: default or a path to a JSON theme, not %r" % (theme,))
        self.theme = apply_locale(load_theme(theme, base_dir, palette), detect_lang(spec, base_dir))
        self.meter = Meter(self.theme["font"])
        self.ctx = Ctx(self.theme, self.meter, base_dir, self.report)
        if prs is not None:
            tpl = True
            self.prs = prs
            self.layout = min(self.prs.slide_layouts, key=lambda l: len(l.placeholders))
        else:
            self.prs = Presentation()
            self.prs.slide_width, self.prs.slide_height = Emu(12192000), Emu(6858000)
            self.layout = self.prs.slide_layouts[6]
            write_palette(self.prs, self.theme)
        self.W = self.prs.slide_width / EMU
        self.H = self.prs.slide_height / EMU
        self.paint_bg = not tpl or self.theme.get("paint_bg_on_template", False)
        self.dark = False

    def new_slide(self, dark=False):
        s = self.prs.slides.add_slide(self.layout)
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
        if self.paint_bg or dark:
            s.background.fill.solid()
            s.background.fill.fore_color.rgb = rgb(self.theme["dark"]["bg"] if dark else self.theme["colors"]["bg"])
        return s

    def label_w(self):
        lb = self.theme.get("label") or {}
        if not lb.get("path") or self.spec.get("label") is False:
            return 0
        path = lb["path"] if os.path.isabs(lb["path"]) else os.path.join(ROOT, lb["path"])
        if not os.path.isfile(path):
            return 0
        from PIL import Image
        with Image.open(path) as im:
            iw, ih = im.size
        self._label = (path, lb.get("height", 0.32) * iw / ih, lb.get("height", 0.32))
        return self._label[1]

    def add_label(self, slide):
        """Label in the top right corner of every slide; the path is set in the theme (label.path)."""
        if not self.label_w():
            return
        path, lw, lh = self._label
        m = self.theme["margin"]
        slide.shapes.add_picture(path, E(self.W - m - 0.05 - lw), E(0.3), E(lw), E(lh))

    def add_footer(self, slide, no):
        c, m = self.ctx, self.theme["margin"]
        size = c.s["footer"]
        if self.spec.get("footer"):
            add_paras(c, slide, m + 0.05, self.H - 0.34, self.W / 2, 0.25,
                      [P(self.spec["footer"], size, color=c.c["muted"])], 1)
        if self.theme.get("page_numbers", True):
            tb = add_paras(c, slide, self.W - m - 1.05, self.H - 0.34, 1.0, 0.25,
                           [P(str(no), size, color=c.c["muted"], align="right")], 1)
            # slide number field: PowerPoint recalculates it when slides are moved or deleted
            r = tb.text_frame.paragraphs[0].runs[0]._r
            fld = OxmlElement("a:fld")
            fld.set("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}")
            fld.set("type", "slidenum")
            for child in list(r):
                fld.append(child)
            r.addprevious(fld)
            r.getparent().remove(r)

    def kicker(self, slide, x, y, w, text, color):
        size = self.ctx.s["kicker"]
        add_paras(self.ctx, slide, x, y, w, size * LS / 72 + 0.05, [P(str(text).upper(), size, True, color)], 1)
        return size * LS / 72 + 0.08

    def build(self):
        slides = self.spec.get("slides")
        if not isinstance(slides, list) or not slides:
            raise SpecError("spec has no slides list")
        if self.spec.get("title"):
            self.prs.core_properties.title = str(self.spec["title"])
        if self.marker:
            self.prs.core_properties.comments = self.marker
        self.check_font()
        run_numbers(self.spec, self.base, self.report, self.theme["_loc"]["decimal"])
        slides = self.spec["slides"]
        seen = {}
        for i, sd in enumerate(slides):
            self.build_slide(sd, i + 1, "slides[%d]" % i)
            t = " ".join(str(sd.get("title", "")).lower().split()) if isinstance(sd, dict) else ""
            if t.startswith(("draft:", "черновик:")):
                self.report.warn(i + 1, "slides[%d].title" % i, "draft title: rewrite it into the takeaway of the slide")
            if t and t in seen:
                self.report.warn(i + 1, "slides[%d].title" % i, "the same title as slide %d; every slide title must be"
                                 " unique so the titles read as a story and screen readers can tell slides apart" % seen[t])
            seen.setdefault(t, i + 1)
        self.prs.save(self.out)

    def fail(self, path, e, what="block"):
        """Any error while building one block or slide goes into the report with an address, not a traceback for the whole run."""
        if isinstance(e, SpecError):
            msg = str(e)
        else:
            msg = ("could not build %s: %s: %s. Check the field types: numbers as numbers, texts as strings"
                   % (what, type(e).__name__, " ".join(str(e).split())[:120]))
        self.report.err(self.ctx.slide_no, path, msg)

    def check_font(self):
        if not self.meter.exact:
            self.report.warn(0, "theme.font", "font \"%s\" not found on this system; sizes are estimated roughly"
                             % self.theme["font"])

    def build_slide(self, sd, no, path):
        """Adds one slide to the end of the presentation and returns it (None if its description has an error)."""
        i = no - 1
        self.ctx.slide_no = no
        slide = None
        try:
            if not isinstance(sd, dict):
                raise SpecError("a slide must be an object {...}")
            unknown = set(sd) - SLIDE_KEYS
            if unknown:
                self.report.warn(i + 1, path, "unknown fields %s are ignored; allowed: %s"
                                 % (sorted(unknown), ", ".join(sorted(SLIDE_KEYS))))
            kind = sd.get("type", "content")
            fn = {"cover": self.cover, "section": self.section, "content": self.content}.get(kind)
            if not fn:
                raise SpecError("unknown type \"%s\"; allowed: cover, section, content" % kind)
            dark = (kind == "section" and self.theme.get("section_dark", True)) or \
                   (kind == "cover" and self.theme.get("cover_dark", True))
            self.dark = dark
            slide = self.new_slide(dark)
            fn(slide, sd, path)
            self.add_label(slide)
            if kind == "content":
                self.add_footer(slide, i + 1)
            if sd.get("notes"):
                slide.notes_slide.notes_text_frame.text = str(sd["notes"])
        except Exception as e:
            self.fail(path, e, "slide")
        return slide

    # ----- cover and section

    def palette(self):
        """Text colors for the current background: a dark cover and section, or a light slide."""
        if self.dark:
            d = self.theme["dark"]
            return d["text"], d["muted"], d["accent"]
        return self.ctx.c["text"], self.ctx.c["muted"], self.ctx.c["accent"]

    def cover(self, slide, sd, path):
        c, m = self.ctx, self.theme["margin"] + 0.4
        w = self.W - 2 * m
        fg, muted, accent = self.palette()
        y = self.H * 0.36
        if sd.get("kicker"):
            self.kicker(slide, m, y - 0.4, w, sd["kicker"], accent)
        add_rect(slide, m, y, 0.9, 0.08, accent)
        title = [P(sd.get("title", ""), c.s["cover"], True, fg)]
        s = self.fit_title(title, w, self.H * 0.3, path)
        th = paras_height(c, title, w, s)
        y += 0.3
        add_paras(c, slide, m, y, w, th + 0.1, title, s)
        y += th + 0.2
        if sd.get("subtitle"):
            sub = [P(sd["subtitle"], c.s["cover_sub"], color=muted)]
            sh = paras_height(c, sub, w, 1)
            add_paras(c, slide, m, y, w, sh + 0.1, sub, 1)
        meta = " · ".join(str(sd[k]) for k in ("author", "date") if sd.get(k))
        if meta:
            add_paras(c, slide, m, self.H - 0.9, w, 0.4, [P(meta, c.s["small"] + 1, color=muted)], 1)

    def section(self, slide, sd, path):
        c, m = self.ctx, self.theme["margin"] + 0.4
        w = self.W - 2 * m
        fg, muted, accent = self.palette()
        y = self.H * 0.4
        if sd.get("number"):
            add_paras(c, slide, m, y - 0.75, w, 0.6, [P(str(sd["number"]), 28, True, accent)], 1)
        title = [P(sd.get("title", ""), c.s["section"], True, fg)]
        s = self.fit_title(title, w, self.H * 0.3, path)
        th = paras_height(c, title, w, s)
        add_paras(c, slide, m, y, w, th + 0.1, title, s)
        y += th + 0.2
        if sd.get("subtitle"):
            sub = [P(sd["subtitle"], c.s["cover_sub"] - 2, color=muted)]
            add_paras(c, slide, m, y, w, paras_height(c, sub, w, 1) + 0.1, sub, 1)
            y += paras_height(c, sub, w, 1) + 0.2
        add_rect(slide, m, y + 0.1, 0.9, 0.06, accent)

    def fit_title(self, paras, w, h, path):
        s = 1.0
        while s > 0.7 and paras_height(self.ctx, paras, w, s) > h:
            s -= 0.05
        if paras_height(self.ctx, paras, w, s) > h:
            self.report.err(self.ctx.slide_no, path + ".title", "title is too long; cut it to one idea")
        return s

    # ----- content slide

    def content(self, slide, sd, path):
        c, t = self.ctx, self.theme
        m, gap = t["margin"], t["gap"]
        w = self.W - 2 * m
        tx = m + 0.05
        lw = self.label_w()
        title_w = w - (lw + 0.3 if lw else 0)
        y = 0.28
        if sd.get("kicker"):
            y += self.kicker(slide, tx, y, title_w, sd["kicker"], c.c["accent"])
        title = [P(sd.get("title", ""), c.s["title"], True)]
        if not sd.get("title"):
            self.report.warn(c.slide_no, path, "no title; the slide title must state the conclusion")
        s = 1.0
        while s > 0.76 and paras_height(c, title, title_w, s) > c.s["title"] * LS / 72 * 1.01:
            s -= 0.04  # first try to fit the title on one line
        th = paras_height(c, title, title_w, s)
        if th > c.s["title"] * s * LS / 72 * 2.05:
            self.report.err(c.slide_no, path + ".title", "title takes more than two lines; shorten it")
        add_paras(c, slide, tx, y, title_w, th + 0.05, title, s)
        y += th + 0.1
        if sd.get("subtitle"):
            sub = [P(sd["subtitle"], c.s["subtitle"], color=c.c["muted"])]
            sh = paras_height(c, sub, w, 1)
            add_paras(c, slide, tx, y, w, sh + 0.05, sub, 1)
            y += sh + 0.08
        y += 0.17
        rows = self.parse_rows(sd, path)
        if not rows:
            return
        footer = 0.22 if (self.spec.get("footer") or t.get("page_numbers", True)) else 0
        avail = self.H - m - footer - y - gap * (len(rows) - 1)
        heights = self.row_heights(rows, w, avail)
        for (rspec, blocks), rh in zip(rows, heights):
            ws = [float(b.d.get("w", 1)) for b in blocks]
            free = w - gap * (len(blocks) - 1)
            x = m
            for b, wk in zip(blocks, ws):
                bw = free * wk / sum(ws)
                if not getattr(b, "broken", False):
                    try:
                        b.render(slide, x, y, bw, rh)
                    except Exception as e:
                        self.fail(b.path, e)
                x += bw + gap
            y += rh + gap

    def parse_rows(self, sd, path):
        raw = sd.get("rows")
        if raw is None and "blocks" in sd:
            raw = [sd["blocks"]]
        if raw is None:
            self.report.warn(self.ctx.slide_no, path, "the slide has only a title: add rows or blocks")
            return []
        if not isinstance(raw, list):
            raise SpecError("rows must be a list of rows, each row is a list of blocks")
        rows = []
        for i, r in enumerate(raw):
            rp = "%s.rows[%d]" % (path, i)
            rspec = {}
            if isinstance(r, dict):
                rspec, r = r, r.get("blocks")
                if "h" in rspec and (isinstance(rspec["h"], bool) or not isinstance(rspec["h"], (int, float))
                                     or not 0 < rspec["h"] < float("inf")):
                    raise SpecError("%s: h must be a positive number (share of the height), not %r" % (rp, rspec["h"]))
            if isinstance(r, dict):
                r = [r]
            if not isinstance(r, list) or not r:
                raise SpecError("%s: a row must be a list of blocks" % rp)
            blocks = []
            for j, bd in enumerate(r):
                bp = "%s[%d]" % (rp, j)
                if not isinstance(bd, dict) or bd.get("type") not in BLOCKS:
                    got = bd.get("type") if isinstance(bd, dict) else type(bd).__name__
                    self.report.err(self.ctx.slide_no, bp, "unknown block type \"%s\"; allowed: %s"
                                    % (got, ", ".join(BLOCKS)))
                    continue
                try:
                    blocks.append(BLOCKS[bd["type"]](bd, self.ctx, bp + " (%s)" % bd["type"]))
                except Exception as e:
                    self.fail(bp + " (%s)" % bd["type"], e)
            if blocks:
                rows.append((rspec, blocks))
        tones = set()
        for _, blocks in rows:
            for b in blocks:
                tones.add(b.d.get("tone"))
                for part in [p for k in ("series", "items") if isinstance(b.d.get(k), list) for p in b.d[k]]:
                    if isinstance(part, dict):
                        tones.add(part.get("tone"))
        tones -= {None, "dark", "gray"}  # gray and dark are neutral, they add no variegation
        if len(tones) > 3:
            self.report.warn(self.ctx.slide_no, path, "%d accent colors on the slide (%s); too colorful, keep "
                             "up to three: make the rest plain cards" % (len(tones), ", ".join(sorted(tones))))
        n = sum(len(b) for _, b in rows)
        if n > 6:
            self.report.warn(self.ctx.slide_no, path, "%d blocks on the slide; overloaded, split it" % n)
        return rows

    def safe_sizes(self, b, w):
        """Block sizes; a block that cannot be measured is marked and gets its own error in the report."""
        try:
            return b.sizes(w)
        except Exception as e:
            b.broken = True
            self.fail(b.path, e)
            return 0.5, 0.5

    def row_heights(self, rows, w, avail):
        gap = self.theme["gap"]
        if all("h" in r for r, _ in rows):
            tot = float(sum(r["h"] for r, _ in rows))
            return [avail * r["h"] / tot for r, _ in rows]
        mins, nats, flex = [], [], []
        for rspec, blocks in rows:
            ws = [float(b.d.get("w", 1)) for b in blocks]
            free = w - gap * (len(blocks) - 1)
            sz = [self.safe_sizes(b, free * wk / sum(ws)) for b, wk in zip(blocks, ws)]
            mins.append(max(a for a, _ in sz))
            nats.append(max(b for _, b in sz))
            flex.append(any(b.flex for b in blocks))
        if sum(nats) <= avail:
            extra = avail - sum(nats)
            if any(flex):
                k = extra / sum(flex)
                return [n + (k if f else 0) for n, f in zip(nats, flex)]
            # Cards without tables and charts stretch no more than 1.6 times: empty cards are worse than free space at the bottom.
            return [n + min(extra * n / sum(nats), 0.6 * n) for n in nats]
        # Tables and charts shrink first: they have slack, and shrinking text is worse.
        fixed = sum(n for n, f in zip(nats, flex) if not f)
        fmin = sum(a for a, f in zip(mins, flex) if f)
        if any(flex) and fixed + fmin <= avail:
            spare = sum(n - a for n, a, f in zip(nats, mins, flex) if f) or 1.0
            room = avail - fixed - fmin
            return [a + room * (n - a) / spare if f else n for n, a, f in zip(nats, mins, flex)]
        if sum(mins) <= avail:
            spare = sum(nats) - sum(mins)
            return [a + (avail - sum(mins)) * (b - a) / spare for a, b in zip(mins, nats)]
        return [avail * a / sum(mins) for a in mins]


def drop_slides(prs):
    lst = prs.slides._sldIdLst
    for sid in list(lst):
        prs.part.drop_rel(sid.rId)
        lst.remove(sid)


A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _mix(a, b, t):
    """Color between a and b: t=0 is a, t=1 is b."""
    pa, pb = [int(a[i:i + 2], 16) for i in (0, 2, 4)], [int(b[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join("%02X" % round(x + (y - x) * t) for x, y in zip(pa, pb))


def _lum(c):
    r, g, b = [int(c[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def template_palette(prs):
    """Colors and font from the template master theme as overrides of the skill theme.

    Red, orange and green tones are left alone: they mean risk and success on any template.
    If there is no theme or it is empty, returns an empty dict.
    """
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from lxml import etree
    try:
        part = prs.slide_masters[0].part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob)
    except Exception:
        return {}
    cs = {}
    scheme = root.find(".//" + A_NS + "clrScheme")
    for el in (scheme if scheme is not None else []):
        tag = el.tag.replace(A_NS, "")
        c = el.find(A_NS + "srgbClr")
        val = c.get("val") if c is not None else None
        if val is None:
            c = el.find(A_NS + "sysClr")
            val = c.get("lastClr") if c is not None else None
        if val and re.match(r"^[0-9A-Fa-f]{6}$", val):
            cs[tag] = val.upper()
    out = {}
    font = root.find(".//" + A_NS + "minorFont/" + A_NS + "latin")
    if font is not None and font.get("typeface"):
        out["font"] = font.get("typeface")
    dark, light, acc = cs.get("dk1"), cs.get("lt1", "FFFFFF"), cs.get("accent1")
    if dark and _lum(dark) < 0.35:
        # the template background is usually light (lt1), so cards are slightly darker than it, otherwise they blend into the background
        out["colors"] = {"text": dark, "rule": dark, "muted": _mix(dark, light, 0.45), "line": _mix(dark, light, 0.88),
                         "card": _mix(dark, light, 0.955)}
    if acc and 0.08 < _lum(acc) < 0.85:
        c = out.setdefault("colors", {})
        c.update({"accent": acc, "accent_tint": _mix(acc, "FFFFFF", 0.9),
                  "accent_text": acc if _lum(acc) < 0.45 else _mix(acc, "000000", 0.3)})
        out["tones"] = {"blue": {"strong": acc, "text": c["accent_text"], "tint": c["accent_tint"],
                                 "border": _mix(acc, "FFFFFF", 0.7)}}
        out["status"] = {"work": {"fill": acc, "text": "FFFFFF" if _lum(acc) < 0.6 else "1E1E22"}}
        series = [cs[k] for k in ("accent%d" % i for i in range(1, 7)) if k in cs and 0.08 < _lum(cs[k]) < 0.85]
        out["series"] = list(dict.fromkeys(series)) + ["C5C8D0"]
    bg = next((cs[k] for k in ("dk2", "dk1") if k in cs and _lum(cs[k]) < 0.2), None)
    if bg:
        out["dark"] = {"bg": bg}
        if acc:
            out["dark"]["accent"] = acc if _lum(acc) > 0.25 else _mix(acc, "FFFFFF", 0.4)
    return out


def write_palette(prs, theme):
    """Writes the skill colors and font into the theme and the master slide background of the built file.

    Then, when the file is edited (deck.py edit), new slides and PowerPoint colors match the skill style.
    """
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from lxml import etree
    master = prs.slide_masters[0]
    master.background.fill.solid()
    master.background.fill.fore_color.rgb = rgb(theme["colors"]["bg"])
    part = master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    c, series = theme["colors"], theme["series"]
    want = {"dk1": c["text"], "lt1": "FFFFFF", "dk2": theme["dark"]["bg"], "lt2": c["bg"],
            "accent1": c["accent"]}
    for i, v in enumerate(series[1:6], 2):
        want["accent%d" % i] = v
    scheme = root.find(".//" + A_NS + "clrScheme")
    for el in scheme:
        tag = el.tag.replace(A_NS, "")
        if tag in want:
            for ch in list(el):
                el.remove(ch)
            etree.SubElement(el, A_NS + "srgbClr", val=want[tag])
    for kind in ("majorFont", "minorFont"):
        latin = root.find(".//" + A_NS + kind + "/" + A_NS + "latin")
        if latin is not None:
            latin.set("typeface", theme["font"])
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def merge_theme(theme, over):
    """A theme inherits the base one and overrides only what is given (one level deep)."""
    for k, v in over.items():
        if isinstance(v, dict) and isinstance(theme.get(k), dict):
            for kk, vv in v.items():
                if isinstance(vv, dict) and isinstance(theme[k].get(kk), dict):
                    theme[k][kk].update(vv)
                else:
                    theme[k][kk] = vv
        else:
            theme[k] = v
    return theme


def load_theme(name, base, palette=None):
    path = name if name.endswith(".json") else os.path.join(ROOT, "themes", name + ".json")
    if not os.path.isabs(path) and not os.path.isfile(path):
        path = os.path.join(base, path)
    with open(os.path.join(ROOT, "themes", "default.json"), encoding="utf-8") as f:
        theme = json.load(f)
    if palette:  # template colors on top of the default style, an explicit theme on top of them
        merge_theme(theme, palette)
    if os.path.abspath(path) != os.path.abspath(os.path.join(ROOT, "themes", "default.json")):
        if not os.path.isfile(path):
            raise SpecError("theme not found: %s" % name)
        with open(path, encoding="utf-8") as f:
            merge_theme(theme, json.load(f))
    return theme


def _slide_of(path):
    m = re.match(r"slides\[(\d+)\]", path)
    return int(m.group(1)) + 1 if m else 0


def run_numbers(spec, base, report, decimal):
    """Computes data, puts the values into the slides, checks slide numbers against the sources.

    Changes spec["slides"] and footer; errors and warnings go to report. Returns (data result, known numbers, texts).
    """
    lang = "ru" if decimal == "," else "en"
    data, files = spec.get("data"), figures.source_files(spec)
    if any(".xls" in f.lower() or sources.is_url(f) for f in files):
        _ensure_pptx("openpyxl", "openpyxl>=3.1,<4")
    res = figures.compute(data, base)
    for path, msg in res.errors:
        report.err(0, path, msg)
    for path, msg in res.warnings:
        report.warn(0, path, msg)
    if data:
        for key in ("slides", "footer"):
            if key in spec:
                spec[key], errs = figures.substitute(spec[key], res.values, lang, res.failed, key)
                for path, msg in errs:
                    report.err(_slide_of(path), path, msg)
    for path, msg in figures.run_checks(spec.get("checks"), res.values):
        report.err(0, path, msg)
    known, errs = figures.known_numbers(files, base, res)
    for path, msg in errs:
        report.err(0, path, msg)
    texts = figures.slide_texts(spec)
    if not files and not data:
        if any(not f.skip for f in figures.trace_numbers(texts, known)):
            report.note(0, "sources", "slide numbers are not checked against sources: the spec has no sources and no data")
    else:
        for f in figures.trace_numbers(texts, known):
            where = "on slide %d" % f.slide if f.slide else "in the footer"
            if f.origin is None and not f.skip:
                report.warn(f.slide, f.path, "number \"%s\" %s not found in the sources and calculations" % (f.raw, where))
            elif f.ident_only:
                report.warn(f.slide, f.path, "number \"%s\" %s matches only an identifier column (%s): "
                                             "looks like a row number, not a figure" % (f.raw, where, f.origin))
    return res, known, texts


def trace(spec_path):
    """deck.py trace: where every number of the presentation comes from."""
    if not os.path.isfile(spec_path):
        print("ERR  spec file not found: %s" % spec_path)
        return 1
    try:
        spec = read_json(spec_path)
    except json.JSONDecodeError as e:
        print("ERR  %s: cannot parse JSON: line %d, column %d: %s" % (spec_path, e.lineno, e.colno, e.msg))
        return 1
    if not isinstance(spec, dict):
        print("ERR  the spec must be an object {\"slides\": [...]}")
        return 1
    base = os.path.dirname(os.path.abspath(spec_path))
    report = Report()
    res, known, texts = run_numbers(spec, base, report, LOCALES[detect_lang(spec, base)]["decimal"])
    print("Calculations (data):")
    for name, v in res.values.items():
        shown = "; ".join("%s = %s" % (k, figures.fmt(x, None, False, "ru")) for k, x in v.items()) \
            if isinstance(v, dict) else figures.fmt(v, None, False, "ru")
        print("  %s = %s - %s" % (name, shown, res.queries[name]))
    if not res.values:
        print("  none")
    for path, msg in res.warnings:
        print("WARN %s: %s" % (path, msg))
    print("Numbers on slides:")
    for f in figures.trace_numbers(texts, known):
        where = "slide %d" % f.slide if f.slide else "footer"
        print("  %s, %s: \"%s\" - %s" % (where, f.path, f.raw, "skipped (%s)" % f.skip if f.skip else
                                        ("%s; cells and numbers matched: %d%s" % (f.origin, f.n, "; WARNING: identifier column only"
                                                                                  if f.ident_only else "")) if f.origin else "not found"))
    for lvl, _, path, msg in report.items:
        if lvl != "WARN":
            print("%-4s %s: %s" % (lvl, path, msg))
    return 1 if report.count("ERR") else 0


def print_report(builder, out):
    r, slides = builder.report, builder.spec.get("slides") or []
    by_slide = {}
    for lvl, sn, path, msg in r.items:
        by_slide.setdefault(sn, []).append((lvl, path, msg))
    for lvl, path, msg in by_slide.get(0, []):
        print("%-4s %s: %s" % (lvl, path, msg))
    for i, sd in enumerate(slides):
        title = (sd.get("title") if isinstance(sd, dict) else "") or ""
        title = plain(str(title))
        title = title if len(title) <= 60 else title[:57] + "..."
        items = by_slide.get(i + 1, [])
        levels = {x[0] for x in items}
        mark = "ERR" if "ERR" in levels else "WARN" if "WARN" in levels else "OK"
        print("%-4s slide %d \"%s\"" % (mark, i + 1, title))
        for lvl, path, msg in items:
            print("     %-4s %s: %s" % (lvl, path, msg))
    print("Result: errors %d, warnings %d. File: %s" % (r.count("ERR"), r.count("WARN"), out))
    if r.count("ERR"):
        print("Fix the ERR items in the spec and run build again.")


def same_path(a, b):
    try:
        return os.path.samefile(a, b)
    except OSError:  # one of the files does not exist yet
        return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def choose_out(out, marker, tpl_path):
    """Where to write: the earlier output of this spec is overwritten, a foreign file and the template are left alone.

    Returns (path, explanation or None); for a template the explanation is an error when the path is None.
    """
    if tpl_path and os.path.exists(out) and same_path(out, tpl_path):
        return None, "result file %s is the same as the template, and the template would be overwritten. Options: give another " \
                     "path with -o or do not name the result like the template" % out
    if not os.path.exists(out):
        return out, None
    def mine(path):
        try:
            return open_presentation(path).core_properties.comments == marker
        except Exception:
            return False

    if mine(out):
        return out, None
    sys.path.insert(0, HERE)
    import edit
    # rebuild after a foreign file moved to _vN: write to the same own version instead of making new ones
    folder, name = os.path.split(os.path.abspath(out))
    stem, ext = os.path.splitext(name)
    for n in range(int(edit.next_version(out).rsplit("_v", 1)[1].split(".")[0]) - 1, 1, -1):
        cand = os.path.join(folder, "%s_v%d%s" % (stem, n, ext))
        if os.path.exists(cand) and mine(cand):
            return cand, "file %s was not built from this spec, the result is updated in %s" % (out, cand)
    new = edit.next_version(out)
    return new, "file %s already exists and was not built from this spec; not overwriting, the result is saved as %s" % (out, new)


def main(argv):
    setup_stdio()
    if len(argv) < 2 or argv[1] in ("-h", "--help"):
        print(__doc__)
        return 0
    cmd = argv[1]
    if cmd == "extract":
        sys.path.insert(0, HERE)
        import extract
        return extract.main(argv[2:])
    if cmd in ("show", "edit", "pick"):
        sys.path.insert(0, HERE)
        import edit
        return edit.main(argv[1:])
    if cmd == "trace" and len(argv) >= 3:
        return trace(argv[2])
    if cmd == "preview" and len(argv) >= 3:
        sys.path.insert(0, HERE)
        import preview
        return preview.main(argv[2])
    if cmd != "build" or len(argv) < 3:
        print(__doc__)
        return 2
    spec_path = argv[2]
    if "-o" in argv and (argv.index("-o") + 1 >= len(argv) or argv[argv.index("-o") + 1].startswith("-")):
        print("ERR  a path to the result file is needed after -o, for example -o Report.pptx")
        return 1
    out = argv[argv.index("-o") + 1] if "-o" in argv else os.path.splitext(spec_path)[0] + ".pptx"
    if not os.path.isfile(spec_path):
        print("ERR  spec file not found: %s" % spec_path)
        return 1
    try:
        spec = read_json(spec_path)
    except json.JSONDecodeError as e:
        print("ERR  %s: JSON cannot be parsed: line %d, column %d: %s" % (spec_path, e.lineno, e.colno, e.msg))
        return 1
    if not isinstance(spec, dict):
        print("ERR  spec must be an object {\"slides\": [...]}, but the file contains %s" % type(spec).__name__)
        return 1
    base = os.path.dirname(os.path.abspath(spec_path))
    tpl = spec.get("template")
    tpl_path = (tpl if os.path.isabs(tpl) else os.path.join(base, tpl)) if isinstance(tpl, str) else None
    marker = "pptx-deck:" + os.path.abspath(spec_path)
    out, info = choose_out(out, marker, tpl_path)
    if out is None:
        print("ERR  %s" % info)
        return 1
    try:
        b = Builder(spec, base, out)
        b.marker = marker
        if info:
            b.report.note(0, "-o", info)
        b.build()
    except SpecError as e:
        print("ERR  %s" % e)
        return 1
    except Exception as e:
        print("ERR  could not build the presentation: %s: %s. Check the spec field types: numbers as numbers, "
              "texts as strings" % (type(e).__name__, " ".join(str(e).split())[:150]))
        return 1
    print_report(b, out)
    return 1 if b.report.count("ERR") else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
