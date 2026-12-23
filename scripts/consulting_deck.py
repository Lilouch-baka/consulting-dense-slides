"""Drawing library for condensed consulting slides. Everything is native and editable. Needs only python-pptx.

The slide is 960 units wide (540 high for 16:9). A rect is (x, y, w, h). Divide d.body with split(), then draw one
form in each rect. In any text, **double stars** make words bold and highlighted: use them for conclusions only."""
import re
from forms_more import MoreForms
from pptx import Presentation
from pptx.util import Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE as S
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION, XL_TICK_MARK

PALETTES = {
    "maroon": dict(dark="5E0F1C", accent="7A1626", muted="8A7674", panel="E9E2DE", soft="F4F0ED", ink="1A1A1A", grey="595959", gold="E0A33A"),
    "navy": dict(dark="14284B", accent="1F5FA8", muted="76818F", panel="DCE6F3", soft="F0F4F9", ink="1A1A1A", grey="595959", gold="E0A33A"),
    "forest": dict(dark="12372A", accent="1E7A4C", muted="75857C", panel="DDEBE2", soft="F1F6F3", ink="1A1A1A", grey="595959", gold="E0A33A"),
    "slate": dict(dark="22303C", accent="B5452C", muted="7A858E", panel="E3E8EC", soft="F3F5F7", ink="1A1A1A", grey="595959", gold="E8B04A"),
    "teal": dict(dark="0B3C49", accent="0F7C86", muted="748488", panel="D9EAEC", soft="F0F6F7", ink="1A1A1A", grey="595959", gold="F0A93B"),
}

# Slide looks: title font, and how the title area is drawn.
STYLES = {
    "board": dict(title_font=None, head="bar"),          # thin colour bar on top, bold title: works for most decks
    "editorial": dict(title_font="Georgia", head="rule"),  # serif title above a fine line: reports and strategy papers
    "banker": dict(title_font=None, head="band"),        # white title on a dark band: finance and valuation decks
}

# Icons on a 24 x 24 grid. p polygon, r rectangle, o circle, l line. Trailing "x" cuts out in the background colour.
ICONS = {
    "clipboard": [("r", 4, 4, 16, 19), ("r", 9, 1, 6, 5), ("rx", 7, 9, 10, 1.6), ("rx", 7, 13, 10, 1.6), ("rx", 7, 17, 7, 1.6)],
    "document": [("p", [(5, 2), (15, 2), (20, 7), (20, 22), (5, 22)]), ("rx", 8, 10, 9, 1.6), ("rx", 8, 14, 9, 1.6), ("rx", 8, 18, 6, 1.6)],
    "map": [("p", [(1, 10), (8, 8), (8, 21), (1, 23)]), ("p", [(9, 8), (15, 10), (15, 23), (9, 21)]), ("p", [(16, 10), (23, 8), (23, 21), (16, 23)]), ("ox", 12, 7, 6.6), ("o", 12, 6, 5), ("p", [(7.6, 8.5), (16.4, 8.5), (12, 15.5)]), ("ox", 12, 6, 2)],
    "pulse": [("l", [(1, 14), (5, 14), (5, 6), (11, 6), (11, 20), (16, 20), (16, 11), (23, 11)], 2.4)],
    "buildings": [("r", 1, 11, 7, 12), ("r", 9, 4, 7, 19), ("r", 17, 9, 6, 14)] + [("rx", x, y, 1.6, 1.8) for x in (2.6, 5.4) for y in (13.5, 17.5)] + [("rx", x, y, 1.6, 1.8) for x in (10.6, 13.2) for y in (7, 11, 15)] + [("rx", 19.2, y, 1.8, 1.8) for y in (12, 16)],
    "tower": [("r", 6, 1, 12, 22)] + [("rx", x, y, 2, 2) for x in (8.4, 13.6) for y in (4, 8, 12)] + [("rx", 10.5, 17, 3, 6)],
    "drop": [("p", [(12, 1), (17, 8.5), (19.5, 13.5), (4.5, 13.5), (7, 8.5)]), ("o", 12, 15, 7.7)],
    "flame": [("p", [(11, 1), (14, 6), (17.5, 9), (19.5, 14), (4.5, 14), (6.5, 9), (8, 10.5), (10.5, 6)]), ("o", 12, 15.3, 7.6), ("ox", 12, 17.5, 3.3), ("px", [(12, 11), (15, 16.5), (9, 16.5)])],
    "shop": [("p", [(4, 2), (20, 2), (23, 9), (1, 9)]), ("r", 3, 11, 18, 12), ("rx", 6, 13.5, 12, 6)],
    "lock": [("l", [(7.5, 11), (7.5, 6.5), (9.5, 3.5), (12, 2.8), (14.5, 3.5), (16.5, 6.5), (16.5, 11)], 2.6), ("r", 4, 10.5, 16, 12)],
    "trend": [("l", [(2, 2), (2, 21), (23, 21)], 2.2), ("l", [(5.5, 15), (10, 10), (14, 13), (20, 6)], 2.2), ("p", [(15.5, 4), (22.5, 3.5), (21.5, 10.5)])],
    "coins": [("e", 9, y, 14, 7) for y in (12, 8.5, 5, 1.5)] + [("e", 1, y, 14, 7) for y in (16.5, 13)],
    "factory": [("p", [(2, 2), (6, 2), (6, 12), (13, 8), (13, 12), (20, 8), (22, 8), (22, 22), (2, 22)])],
    "hand": [("p", [(1, 15), (6, 14), (10, 16), (15, 16), (15, 18), (22, 14.5), (23, 16.5), (16, 22), (1, 22)]), ("o", 12.5, 6.5, 5.6), ("t", "$", 12.5, 6.5, 8.5)],
    "bank": [("p", [(12, 1), (23, 8), (1, 8)]), ("r", 3.5, 10, 2.6, 8), ("r", 8.3, 10, 2.6, 8), ("r", 13.1, 10, 2.6, 8), ("r", 17.9, 10, 2.6, 8), ("r", 1.5, 19.5, 21, 3)],
    "shield": [("p", [(12, 1), (21, 4), (21, 12), (18, 18.5), (12, 23), (6, 18.5), (3, 12), (3, 4)]), ("lx", [(7.5, 12), (11, 15.5), (16.5, 8.5)], 2.2)],
    "calendar": [("r", 2, 4, 20, 19), ("r", 6, 1, 2.4, 5), ("r", 15.6, 1, 2.4, 5), ("rx", 4.5, 9.5, 15, 11)] + [("r", x, y, 3, 2.6) for x in (6, 10.5, 15) for y in (11.5, 16)],
    "person": [("o", 12, 7, 5.4), ("p", [(2.5, 23), (3.5, 17.5), (7, 14.2), (17, 14.2), (20.5, 17.5), (21.5, 23)])],
    "people": [("o", 8, 8, 4.2), ("p", [(1, 22), (2, 16.5), (4.5, 14), (11.5, 14), (14, 16.5), (15, 22)]), ("o", 17.5, 7, 3.4), ("p", [(16, 22), (15.6, 15), (14, 12.5), (20.5, 12.5), (23, 16), (23, 22)])],
    "check": [("o", 12, 12, 11), ("lx", [(6.5, 12.5), (10.5, 16.5), (17.5, 8)], 2.4)],
    "warning": [("p", [(12, 1), (23.5, 22), (.5, 22)]), ("rx", 10.9, 8, 2.2, 7.4), ("ox", 12, 18.4, 1.4)],
    "target": [("o", 12, 12, 11), ("ox", 12, 12, 8), ("o", 12, 12, 5.4), ("ox", 12, 12, 2.2)],
    "clock": [("o", 12, 12, 11), ("lx", [(12, 5.5), (12, 12.5), (17, 15)], 2.2)],
    "bars": [("r", 2, 13, 5, 9), ("r", 9.5, 7, 5, 15), ("r", 17, 2, 5, 20)],
    "calculator": [("r", 4, 1, 16, 22), ("rx", 6.5, 3.5, 11, 5)] + [("rx", x, y, 2.4, 2.2) for x in (6.5, 10.8, 15.1) for y in (11, 14.8, 18.6)],
    "car": [("p", [(5, 5), (19, 5), (22, 12), (22, 19), (2, 19), (2, 12)]), ("px", [(6.6, 7.2), (17.4, 7.2), (19, 11.5), (5, 11.5)]), ("ox", 6, 15, 1.5), ("ox", 18, 15, 1.5), ("r", 3.5, 19, 4, 3), ("r", 16.5, 19, 4, 3)],
    "wrench": [("l", [(4, 20), (14, 10)], 4.4), ("o", 16.5, 7.5, 6), ("px", [(15.5, 8.5), (18.5, 1), (24, 1), (24, 5.5)])],
    "truck": [("r", 1, 6, 13, 11), ("p", [(15, 9), (19.5, 9), (23, 13), (23, 17), (15, 17)]), ("o", 6, 18.5, 3), ("o", 18, 18.5, 3), ("ox", 6, 18.5, 1.2), ("ox", 18, 18.5, 1.2)],
    "home": [("p", [(12, 2), (23, 12), (1, 12)]), ("r", 4, 12, 16, 10), ("rx", 10, 15, 4, 7)],
    "gear": [("r", 10, 1, 4, 22), ("r", 1, 10, 22, 4), ("l", [(5, 5), (19, 19)], 4), ("l", [(19, 5), (5, 19)], 4), ("o", 12, 12, 7.5), ("ox", 12, 12, 3.4)],
    "search": [("l", [(15, 15), (22, 22)], 3.4), ("o", 10, 10, 8.5), ("ox", 10, 10, 5.6)],
    "bulb": [("o", 12, 9, 8), ("p", [(7, 14), (17, 14), (15.5, 18), (8.5, 18)]), ("r", 8.8, 18.8, 6.4, 1.6), ("r", 9.8, 21.2, 4.4, 1.6)],
    "flag": [("r", 4, 1, 2.4, 22), ("p", [(7, 2), (21, 2), (17, 7.5), (21, 13), (7, 13)])],
    "star": [("p", [(12, 1), (15.2, 8.6), (23.4, 9.3), (17.2, 14.7), (19.1, 22.7), (12, 18.4), (4.9, 22.7), (6.8, 14.7), (.6, 9.3), (8.8, 8.6)])],
    "bolt": [("p", [(14, 1), (4, 13.5), (11, 13.5), (9, 23), (20, 9.5), (13, 9.5)])],
    "leaf": [("p", [(21, 2), (21, 10), (18, 16), (12, 19), (7, 18), (4, 14), (5, 9), (10, 5), (16, 4)]), ("lx", [(6, 16.5), (16, 8)], 1.4), ("l", [(2, 22), (6, 17)], 2.2)],
    "scale": [("r", 11, 2, 2, 19), ("r", 6, 21, 12, 2), ("r", 3, 4, 18, 2), ("p", [(0, 14), (8, 14), (6, 17.5), (2, 17.5)]), ("p", [(16, 14), (24, 14), (22, 17.5), (18, 17.5)]), ("l", [(4, 5), (1, 14)], 1), ("l", [(4, 5), (7, 14)], 1), ("l", [(20, 5), (17, 14)], 1), ("l", [(20, 5), (23, 14)], 1)],
    "key": [("o", 6.5, 12, 5.5), ("ox", 6.5, 12, 2.2), ("r", 11, 10.8, 12, 2.6), ("r", 16, 13, 2.4, 3.6), ("r", 20.4, 13, 2.4, 4.6)],
    "chat": [("r", 2, 3, 20, 13), ("p", [(6, 15), (13, 15), (6, 22)]), ("rx", 5.5, 6.7, 13, 1.7), ("rx", 5.5, 10.6, 9, 1.7)],
    "layers": [("p", [(12, 2), (23, 7.5), (12, 13), (1, 7.5)]), ("l", [(2, 12), (12, 17), (22, 12)], 2), ("l", [(2, 16.5), (12, 21.5), (22, 16.5)], 2)],
    "cross": [("o", 12, 12, 11), ("lx", [(7.5, 7.5), (16.5, 16.5)], 2.6), ("lx", [(16.5, 7.5), (7.5, 16.5)], 2.6)],
    "up": [("p", [(12, 2), (22, 13), (16, 13), (16, 22), (8, 22), (8, 13), (2, 13)])],
    "down": [("p", [(12, 22), (22, 11), (16, 11), (16, 2), (8, 2), (8, 11), (2, 11)])],
    "swap": [("l", [(3, 8), (19, 8)], 2.4), ("p", [(16, 3), (23, 8), (16, 13)]), ("l", [(5, 17), (21, 17)], 2.4), ("p", [(8, 12), (1, 17), (8, 22)])],
    "package": [("p", [(12, 1), (22, 6), (12, 11), (2, 6)]), ("p", [(2, 7.8), (11.2, 12.4), (11.2, 23), (2, 18.4)]), ("p", [(22, 7.8), (12.8, 12.4), (12.8, 23), (22, 18.4)])],
    "snow": [("l", [(12, 1), (12, 23)], 2), ("l", [(2.5, 6.5), (21.5, 17.5)], 2), ("l", [(21.5, 6.5), (2.5, 17.5)], 2), ("l", [(8.5, 2.5), (12, 6), (15.5, 2.5)], 1.6), ("l", [(8.5, 21.5), (12, 18), (15.5, 21.5)], 1.6)],
    "pin": [("o", 12, 9, 8), ("p", [(4.8, 12.5), (19.2, 12.5), (12, 23)]), ("ox", 12, 9, 3.2)],
    "cash": [("r", 1, 5, 22, 14), ("ox", 12, 12, 4.4), ("o", 12, 12, 2.6), ("ox", 4.5, 12, 1.2), ("ox", 19.5, 12, 1.2)],
    "percent": [("l", [(19, 3), (5, 21)], 2.6), ("o", 6.5, 6.5, 4.5), ("ox", 6.5, 6.5, 1.9), ("o", 17.5, 17.5, 4.5), ("ox", 17.5, 17.5, 1.9)],
    "funnel": [("p", [(1, 2), (23, 2), (14.5, 12), (14.5, 20), (9.5, 23), (9.5, 12)])],
    "globe": [("o", 12, 12, 11), ("rx", 11.3, 1, 1.4, 22), ("rx", 1, 11.3, 22, 1.4), ("lx", [(8.5, 1.5), (6, 7), (6, 17), (8.5, 22.5)], 1.3), ("lx", [(15.5, 1.5), (18, 7), (18, 17), (15.5, 22.5)], 1.3)],
    "tag": [("p", [(2, 2), (12, 2), (23, 13), (13, 23), (2, 12)]), ("ox", 7, 7, 2)],
    "grid": [("r", 2, 2, 9, 9), ("r", 13, 2, 9, 9), ("r", 2, 13, 9, 9), ("r", 13, 13, 9, 9)],
    "arrow": [("l", [(3, 12), (20, 12)], 2.8), ("l", [(13, 5), (20, 12), (13, 19)], 2.8)],
}


def rgb(h):
    return RGBColor.from_string(h)


def mix(c, share, other="FFFFFF"):
    return "".join(f"{round(int(c[i:i+2], 16)*share + int(other[i:i+2], 16)*(1 - share)):02X}" for i in (0, 2, 4))


def contrast(a, b="FFFFFF"):
    def lum(c):
        v = [int(c[i:i+2], 16)/255 for i in (0, 2, 4)]
        v = [k/12.92 if k <= .03928 else ((k + .055)/1.055)**2.4 for k in v]
        return .2126*v[0] + .7152*v[1] + .0722*v[2]
    p, q = sorted((lum(a), lum(b)), reverse=True)
    return (p + .05)/(q + .05)


K = 1.0   # size of one drawing unit in points; the slide is always 960 units wide


def Pt(v):
    return Emu(int(round(v*12700*K)))


MAIN = {"flow", "waffle", "coverage", "fork", "matrix", "versus", "milestones", "ruler", "story_line", "bridge", "ranges",
        "stairs", "chart", "table", "football", "tree", "gantt", "quadrant", "risks", "bars", "donut", "funnel", "heatmap", "pyramid", "cycle", "process", "targets", "dumbbell", "cards",
        "variance", "stacks", "grid4", "summary", "house", "multiples", "levels", "slope", "mekko", "voices", "org", "scorecard", "issues"}


class Deck(MoreForms):
    pt = staticmethod(Pt)

    def __init__(self, palette="maroon", font="Arial", style="board", story=(), facts=(), template=None, keep=False):
        """palette: a name in PALETTES, or the user's colours: dict(dark=, accent=) plus optional muted, gold, panel, soft.
        story: one (short name, question) per slide, in order. It draws the progress tracker and the link to the next slide.
        template: a reference .pptx or .potx. The slides are built inside a copy of it: same master, logo, fonts, colours, title
        position and page number. Then palette, font and style are read from it; pass palette only to correct a colour.
        keep: True keeps the reference slides and adds the new ones after them. The reference file itself is never changed.
        facts: every number you may use, as text, for example ["240", "20%", "-13.6"]. Numbers outside it are reported."""
        global K
        K = 1.0; self.warnings, self.notices = [], []; self.t = None; self.H = 540; self.body = (28, 94, 904, 372); self.start = 0
        if template:
            from style_match import read_style, open_deck
            self.prs = open_deck(template); self.t = read_style(template, self.prs); K = self.t["k"]; self.H = self.t["h"]
            palette = {**self.t["palette"], **(palette if isinstance(palette, dict) else {})}; font = self.t["font"]
            if self.t["dark_background"]:
                self.warnings.append("The reference has a dark background; these pages are drawn for a light one")
        self.font = font
        if isinstance(palette, str):
            self.c = dict(PALETTES[palette])
        else:
            p = {k: v.lstrip("#").upper() for k, v in palette.items()}
            a = p["accent"]; k = p.get("dark", mix(a, .6, "000000"))
            self.c = {**dict(dark=k, muted=mix(k, .5, "9A9A9A"), panel=mix(a, .15), soft=mix(a, .06), ink="1A1A1A", grey="595959", gold="E0A33A"), **p}
            for n in ("dark", "accent", "muted"):
                if contrast(self.c[n]) < 3.3:
                    self.warnings.append(f"Palette: white text is hard to read on {n} {self.c[n]}. Use it as gold, or choose a darker {n}")
        self.c.setdefault("pale", mix(self.c["muted"], .55)); self.c.setdefault("faint", mix(self.c["muted"], .32))
        self.style = STYLES[style]; self.tfont = self.style["title_font"] or font
        self.story, self.facts = list(story), {self._num(m) for f in facts for m in re.findall(r"\d[\d,]*\.?\d*", str(f))}
        if self.t:
            self._prepare(keep)
        else:
            self.prs = Presentation(); self.prs.slide_width, self.prs.slide_height = Pt(960), Pt(540)
        self.s, self.n, self.boxes, self.icon_count = None, 0, [], 0
        self.forms, self.history, self.texts, self.words, self.marks = [], [], [], [], 0

    @staticmethod
    def _num(s):
        return float(s.replace(",", "").rstrip("."))

    # ---- basic parts --------------------------------------------------
    def col(self, c):
        return self.c.get(c, c)

    def box(self, x, y, w, h, fill=None, line=None, shape=S.RECTANGLE, weight=1, on=None):
        if self.t and self.t["rounded"] and shape == S.RECTANGLE and not on and min(w, h) > 24 and w > 60:
            shape = S.ROUNDED_RECTANGLE
        b = (on or self.s).shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
        if shape == S.ROUNDED_RECTANGLE:
            b.adjustments[0] = min(.5, 5/min(w, h))
        b.shadow.inherit = False
        if fill:
            b.fill.solid(); b.fill.fore_color.rgb = rgb(self.col(fill))
        else:
            b.fill.background()
        if line:
            b.line.color.rgb = rgb(self.col(line)); b.line.width = Pt(weight)
        else:
            b.line.fill.background()
        if not on:
            self.boxes.append((x, y, w, h))
        return b

    def rule(self, x1, y1, x2, y2, color="accent", weight=1.25):
        r = self.box(x1, y1, max(x2 - x1, weight), max(y2 - y1, weight), color); self.boxes.pop()
        r.name = "Rule"

    def text(self, x, y, w, h, paras, size=10, color="ink", bold=False, align="l", anchor="t", italic=False):
        """paras: a string, or a list of paragraphs. A paragraph is a string or a list of runs.
        A run is a string or (text, {size, color, bold, italic})."""
        paras = [paras] if isinstance(paras, str) else paras
        t = self.s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h)); f = t.text_frame
        f.word_wrap = True
        f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0
        f.vertical_anchor = dict(t=MSO_ANCHOR.TOP, m=MSO_ANCHOR.MIDDLE, b=MSO_ANCHOR.BOTTOM)[anchor]
        need = wide = 0; hi = "gold" if self.col(color) == "FFFFFF" else "accent"
        for i, para in enumerate(paras):
            p = f.paragraphs[0] if i == 0 else f.add_paragraph()
            p.alignment = dict(l=PP_ALIGN.LEFT, c=PP_ALIGN.CENTER, r=PP_ALIGN.RIGHT)[align]
            width = big = 0
            runs = []
            for run in ([para] if isinstance(para, (str, tuple)) else para):
                s, o = (run, {}) if isinstance(run, str) else run
                for k, bit in enumerate(s.split("**")):
                    if bit:
                        runs.append((bit, {**o, "bold": True, "color": hi} if k % 2 else o))
                self.marks += s.count("**")//2; self.words.append(s.replace("**", ""))
            for s, o in runs:
                r = p.add_run(); r.text = s
                z = o.get("size", size); b = o.get("bold", bold)
                r.font.name, r.font.size, r.font.bold = self.font, Pt(z), b
                r.font.italic = o.get("italic", italic)
                r.font.color.rgb = rgb(self.col(o.get("color", color)))
                width += len(s) * z * (0.55 if b else 0.5); big = max(big, z)
            need += max(1, -(-width // max(w, 1))) * big * 1.2; wide = max(wide, min(w, width*.92))
        if need > h + 4:
            first = paras[0] if isinstance(paras[0], str) else str(paras[0])
            self.warnings.append(f"Slide {self.n}: text may not fit its box: {first[:50]!r}")
        ty = y + {"t": 0, "m": (h - need)/2, "b": h - need}[anchor]; tx = x + {"l": 0, "c": (w - wide)/2, "r": w - wide}[align]
        self.boxes.append((x, y, w, min(h, need))); self.texts.append((tx, ty, wide, need, str(paras[0])[:40]))
        return t

    def icon(self, name, x, y, size, color="accent", bg="FFFFFF"):
        if name not in ICONS:
            raise ValueError(f"No icon {name!r}. Available: {', '.join(ICONS)}")
        g = self.s.shapes.add_group_shape(); g.name = f"Icon {name}"
        k = size / 24
        for part in ICONS[name]:
            kind, a = part[0], part[1:]
            c = bg if kind.endswith("x") or kind == "t" else color
            kind = kind[0]
            if kind == "r":
                self.box(x + a[0]*k, y + a[1]*k, a[2]*k, a[3]*k, c, on=g)
            elif kind == "e":
                self.box(x + a[0]*k, y + a[1]*k, a[2]*k, a[3]*k, c, bg, S.OVAL, .5, on=g)
            elif kind == "o":
                self.box(x + (a[0]-a[2])*k, y + (a[1]-a[2])*k, 2*a[2]*k, 2*a[2]*k, c, shape=S.OVAL, on=g)
            elif kind == "t":
                b = self.box(x + (a[1]-6)*k, y + (a[2]-6)*k, 12*k, 12*k, on=g); f = b.text_frame
                f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0
                f.word_wrap = False; f.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = f.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = a[0]
                r.font.size, r.font.bold, r.font.name = Pt(max(4, a[3]*k)), True, self.font
                r.font.color.rgb = rgb(self.col(bg))
            else:
                pts = [(Pt(x + px*k), Pt(y + py*k)) for px, py in a[0]]
                fb = g.shapes.build_freeform(pts[0][0], pts[0][1], scale=1.0)
                fb.add_line_segments(pts[1:], close=(kind == "p"))
                sh = fb.convert_to_shape(); sh.shadow.inherit = False
                if kind == "p":
                    sh.fill.solid(); sh.fill.fore_color.rgb = rgb(self.col(c)); sh.line.fill.background()
                else:
                    sh.fill.background(); sh.line.color.rgb = rgb(self.col(c)); sh.line.width = Pt(a[1]*k)
        self.icon_count += 1

    def badge(self, text, x, y, d, fill="accent"):
        self.box(x, y, d, d, fill, shape=S.OVAL)
        self.text(x, y, d, d, text, d*.42, "FFFFFF", True, "c", "m")

    # ---- slide frame --------------------------------------------------
    def new(self, title, source, so_what, question=None):
        """title: the conclusion with its key number. so_what: what it means for the reader, in one sentence.
        The question comes from story; the bottom right names the question that the next slide answers."""
        self._check(); i = self.n; st = self.story
        self.s = self.prs.slides.add_slide(self.t["layout"] if self.t else self.prs.slide_layouts[5]); self.n += 1
        self.boxes, self.icon_count, self.forms, self.texts, self.words, self.marks = [], 0, [], [], [], 0
        if self.t:
            q = question or (st[i][1] if i < len(st) else ""); self._frame_from_template(title, source, q)
            return self._footer(so_what, st[i + 1][1] if i + 1 < len(st) else "", title)
        head = self.style["head"]; band = head == "band"
        if band:
            b = self.box(0, 0, 960, 88, "dark"); tree = self.s.shapes._spTree; tree.remove(b._element); tree.insert(2, b._element)  # behind the title
        elif head == "bar":
            self.box(0, 0, 960, 6, "accent")
        else:
            self.box(28, 87, 904, .75, "muted")
        q = question or (st[i][1] if i < len(st) else ""); tw = min(100, 460/max(1, len(st)))
        x0 = 932 - tw*len(st)
        self.text(28, 12, (x0 if st else 932) - 40, 14, q, 10, "gold" if band else "accent", True)
        for k, (nm, _) in enumerate(st):
            now = k == i; x = x0 + k*tw
            self.box(x + 2, 26, tw - 4, 2.5, ("gold" if band else "accent") if k <= i else ("muted" if band else "D9D5D2"))
            self.text(x + 2, 13, tw - 4, 11, f"{k + 1} {nm}", 8, ("FFFFFF" if band else "ink") if now else ("D0D0D0" if band else "grey"), now, "c")
        t = self.s.shapes.title
        t.left, t.top, t.width, t.height = Pt(28), Pt(33), Pt(904), Pt(52)
        f = t.text_frame; f.word_wrap = True; f.vertical_anchor = MSO_ANCHOR.TOP
        f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0
        p = f.paragraphs[0]; p.alignment = PP_ALIGN.LEFT; r = p.add_run(); r.text = title
        r.font.name, r.font.size, r.font.bold = self.tfont, Pt(20), True; r.font.color.rgb = rgb("FFFFFF" if band else self.col("ink"))
        self._footer(so_what, st[i + 1][1] if i + 1 < len(st) else "", title)
        self.text(28, 514, 850, 20, "Source: " + source, 7.5, "grey"); self.words.pop()
        self.text(890, 514, 42, 12, str(self.n), 8, "grey", align="r"); self.words.pop()

    def _footer(self, so_what, nxt, title):
        st = self.story; x, y, w, h = self.body; y += h + 8
        self.words.append(title)
        if len(title) > 160:
            self.warnings.append(f"Slide {self.n}: title is longer than two lines")
        if not re.search(r"\d", title):
            self.warnings.append(f"Slide {self.n}: the title has no key number")
        if len(title.split()) < 7:
            self.warnings.append(f"Slide {self.n}: the title is a topic, not a conclusion")
        sw = w*.653 if nxt else w
        self.box(x, y, sw, 32, "dark"); lead = "So what:  " if nxt or not st else "Decision:  "
        self.text(x + 12, y, sw - 24, 32, [[(lead, dict(bold=True, color="gold")), so_what]], 10.5, "FFFFFF", anchor="m")
        if nxt:
            self.box(x + sw, y, w - sw, 32, "panel", shape=S.PENTAGON)
            self.text(x + 12 + sw, y, w - sw - 36, 32, [[("Next:  ", dict(bold=True, color="accent")), nxt]], 10, anchor="m")

    # ---- building inside a reference deck ------------------------------
    def _prepare(self, keep):
        """Removes the reference slides from the copy and works out the free area."""
        prs, t = self.prs, self.t; P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
        self.start = len(prs.slides) if keep else 0
        if not keep:
            ids = prs.slides._sldIdLst
            for e in list(ids):
                prs.part.drop_rel(e.rId); ids.remove(e)
            root = prs.part._element
            for tag in ("custShowLst", "extLst"):   # sections and custom shows point at the removed slides
                for e in root.findall(P + tag):
                    root.remove(e)
        u = lambda v: v/12700/K; x, y, tw, h = t["title"]; w = max(tw, 960 - 2*x - 4) if x < 80 else tw
        size = (t["title_fmt"]["size"] or 20); top = y + max(size*2.4, min(h, size*2.6)) + 6; end = self.H - 14
        lay = t["layout"]
        for s in [*lay.shapes, *lay.slide_master.shapes]:   # fixed text in the layout may belong to the old content
            tx = s.text_frame.text.strip() if s.has_text_frame and not s.is_placeholder else ""
            if re.match(r"(?i)(source|note)s?\b", tx) and not keep:
                s._element.getparent().remove(s._element); self.notices.append(f"Removed an old source note from the layout: {tx[:70]!r}")
            elif len(tx) > 3:
                self.notices.append(f"Fixed text from the reference is on every slide. Is it still right? {tx[:90]!r}")
        for p in [*lay.placeholders, *lay.slide_master.placeholders]:
            if p.placeholder_format.type in (13, 15, 16) and u(p.top) > self.H*.85:
                end = min(end, u(p.top))
        for s in [*lay.shapes, *lay.slide_master.shapes, *(c[1] for c in t["copy"])]:
            if s.top is not None and not s.is_placeholder and u(s.width) > 30 and u(s.height) < 90:
                if u(s.top) > self.H*.85:
                    end = min(end, u(s.top))
                elif u(s.top) < self.H*.25 and u(s.width) > 400 and u(s.top + s.height) > top - 20:
                    top = max(top, u(s.top + s.height) + 6)
        self.src = (x, end - 15, w - 40, 14); self.body = (x, top, w, end - 17 - 8 - 32 - top)

    def _copy_shape(self, shape):
        from copy import deepcopy
        el = deepcopy(shape._element); R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
        for e in el.iter():
            for a in ("embed", "link", "id"):
                old = e.get(R + a)
                if old:
                    rel = shape.part.rels[old]
                    e.set(R + a, self.s.part.relate_to(rel.target_ref, rel.reltype, True) if rel.is_external else self.s.part.relate_to(rel.target_part, rel.reltype))
        self.s.shapes._spTree.append(el)
        return self.s.shapes[-1]

    def _frame_from_template(self, title, source, question):
        t = self.t; f = t["title_fmt"]; x, y, w, h = t["title"]
        def write(tf, text, z, bold, color, font, like=None):
            if like is not None:   # same inner margins and anchor as in the reference
                from copy import deepcopy
                new = deepcopy(like.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr")); old = tf._txBody.bodyPr
                old.getparent().replace(old, new)
            p = tf.paragraphs[0]
            for q in list(tf.paragraphs)[1:]:
                q._p.getparent().remove(q._p)
            for r in list(p.runs)[1:]:
                r._r.getparent().remove(r._r)
            r = p.runs[0] if p.runs else p.add_run(); r.text = text
            if z:
                r.font.size = Pt(z)
            if bold is not None:
                r.font.bold = bold
            if color:
                r.font.color.rgb = rgb(color)
            if font:
                r.font.name = font
        tp = self.s.shapes.title; kick = None; size = f["size"] or 20
        for p in list(self.s.placeholders):
            if tp is not None and p._element is tp._element:
                continue
            ty = p.placeholder_format.type; g = (p.top or 0)/12700/K
            if kick is None and t["kicker"] and ty == 2 and abs(g - t["kicker"][1]) < 12 and question:
                kick = p
            else:
                p._element.getparent().remove(p._element)
        for c in t["copy"]:
            s = self._copy_shape(c[1])
            if c[2]:
                write(s.text_frame, re.sub(r"\d+", str(self.n + self.start), s.text_frame.text, count=1), None, None, None, None)
        if t["number"] is not None:
            self._copy_shape(t["number"])
        if tp is None:
            tp = self.s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h)); tp.text_frame.word_wrap = True; tp.name = "Title"
        tp.left, tp.top, tp.width, tp.height = Pt(x), Pt(y), Pt(w), Pt(h)
        write(tp.text_frame, title, f["size"], f["bold"], f["color"], f["font"], t["title_el"])
        if len(title)*size*.56 > w*2 - 40:
            self.warnings.append(f"Slide {self.n}: title is longer than two lines in this template")
        if question and t["kicker"]:
            kx, ky, kw, kh = t["kicker"]; kf = t["kicker_fmt"]
            if kick is None:
                kick = self.s.shapes.add_textbox(Pt(kx), Pt(ky), Pt(max(kw, 500)), Pt(kh)); m = kick.text_frame
                m.margin_left = m.margin_right = m.margin_top = m.margin_bottom = 0
            old = t["samples"]["kickers"]; up = sum(k.upper() == k for k in old) > len(old)/2
            write(kick.text_frame, question.upper() if up else question, kf["size"], kf["bold"], kf["color"], kf["font"], t["kicker_el"])
        sx, sy, sw, sh = self.src; self.text(sx, sy, sw, sh, "Source: " + source, max(7.5, min(9, t["source_size"] or 8)), "grey"); self.words.pop()

    def chart(self, rect, cats, columns=(), lines=(), unit="", stacked=False):
        """Native chart. If both columns and lines are given, the lines share the columns' axis."""
        self.forms.append("chart"); x, y, w, h = rect
        series = list(columns) + list(lines)
        for nme, v in series:
            if len(v) != len(cats):
                raise ValueError(f"{nme}: {len(v)} values for {len(cats)} categories")
        cd = CategoryChartData(); cd.categories = cats
        for nme, v in (columns or lines):
            cd.add_series(nme, v)
        kind = (XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED) if columns else XL_CHART_TYPE.LINE
        gf = self.s.shapes.add_chart(kind, Pt(x), Pt(y + 12), Pt(w), Pt(h - 12), cd); ch = gf.chart
        cols = ["muted", "accent", "gold", "dark"] if columns and lines else ["dark", "muted", "gold", "accent"]
        ch.font.size, ch.font.name = Pt(9), self.font
        if columns and lines:
            self._add_lines(ch, cd, cats, columns, lines)
        for i, s in enumerate(sr for p in ch.plots for sr in p.series):
            c = rgb(self.col(cols[i % 4]))
            if i < len(columns):
                s.format.fill.solid(); s.format.fill.fore_color.rgb = c; s.invert_if_negative = False
            else:
                s.format.line.color.rgb = c; s.format.line.width = Pt(2.25); s.smooth = False; s.marker.style = XL_MARKER_STYLE.NONE
        if columns:
            ch.plots[0].gap_width = 45
            if stacked:
                ch.plots[0].overlap = 100
        ch.has_legend = len(series) > 1
        if ch.has_legend:
            ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
        ch.has_title = False
        ch.value_axis.major_gridlines.format.line.color.rgb = rgb("E3DEDB")
        ch.value_axis.format.line.fill.background()
        if len(series) == 1 or stacked:
            for s in ch.plots[0].series:
                s.data_labels.show_value = True; s.data_labels.font.size = Pt(9); s.data_labels.font.bold = True
            if stacked:
                for i, s in enumerate(ch.plots[0].series):
                    s.data_labels.font.color.rgb = rgb("1A1A1A" if cols[i % 4] == "gold" else "FFFFFF")
        self.text(x, y, w, 12, unit, 8.5, "grey"); self.boxes.append((x, y, w, h))

    @staticmethod
    def _add_lines(ch, cd, cats, columns, lines):
        """python-pptx cannot mix chart kinds, so build the full data first, then move series into a line plot."""
        from copy import deepcopy
        full = CategoryChartData(); full.categories = cats
        for nme, v in list(columns) + list(lines):
            full.add_series(nme, v)
        ch.replace_data(full)
        bar = ch._chartSpace.chart.plotArea.xpath("c:barChart")[0]
        C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        ln = bar.makeelement(C + "lineChart", {})
        ln.append(ln.makeelement(C + "grouping", {"val": "standard"})); ln.append(ln.makeelement(C + "varyColors", {"val": "0"}))
        for ser in bar.findall(C + "ser")[len(columns):]:
            bar.remove(ser)
            for tag in ("invertIfNegative", "spPr"):
                for e in ser.findall(C + tag):
                    ser.remove(e)
            ln.append(ser)
        ln.append(ln.makeelement(C + "marker", {"val": "1"}))
        for ax in bar.findall(C + "axId"):
            ln.append(deepcopy(ax))
        bar.addnext(ln)

    # ---- composing ----------------------------------------------------
    def split(self, rect, weights, gap=14, down=False):
        """Divides a rect into parts, side by side, or one above the other if down=True."""
        x, y, w, h = rect; total = sum(weights); out = []
        room = (h if down else w) - gap*(len(weights) - 1); at = y if down else x
        for k in weights:
            d = room*k/total
            out.append((x, at, w, d) if down else (at, y, d, h)); at += d + gap
        return out

    def pad(self, rect, p=10):
        x, y, w, h = rect
        return x + p, y + p, w - 2*p, h - 2*p

    def panel(self, rect, fill="soft", line=None):
        self.box(*rect, fill, line); return self.pad(rect)

    def heading(self, rect, text, sub="", color="accent"):
        """Small section heading that states a finding. Returns the space below it."""
        x, y, w, h = rect; look = self.t or {}; r = 5 if look.get("ruled") else 0
        self.text(x, y, w, 15, text.upper() if look.get("caps") else text, 10.5 if look.get("caps") else 11.5, color, True)
        if r:
            self.rule(x, y + 17, x + w, y + 17, color, 1)
        if sub:
            self.text(x, y + 16 + r, w, 12, sub, 8.5, "grey")
        d = (34 if sub else 22) + r
        return x, y + d, w, h - d

    def _poly(self, pts, fill, closed=True, line=None, weight=1.5):
        fb = self.s.shapes.build_freeform(Pt(pts[0][0]), Pt(pts[0][1]), scale=1.0)
        fb.add_line_segments([(Pt(a), Pt(b)) for a, b in pts[1:]], close=closed)
        sh = fb.convert_to_shape(); sh.shadow.inherit = False
        if fill:
            sh.fill.solid(); sh.fill.fore_color.rgb = rgb(self.col(fill))
        else:
            sh.fill.background()
        if line:
            sh.line.color.rgb = rgb(self.col(line)); sh.line.width = Pt(weight)
        else:
            sh.line.fill.background()
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        self.boxes.append((min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)))
        return sh

    def _tone(self, tone):
        return {"bad": "accent", "good": "dark", "watch": "gold", "calm": "muted"}.get(tone, tone)

    # ---- forms: parts of a whole --------------------------------------
    def flow(self, rect, total, parts, ends):
        """Ribbons from a total, to its parts, to who receives or pays. Ribbon thickness = value.
        total: (big text, small text). parts: [dict(name, value, show, note, end)], end = index in ends.
        ends: [(icon, name, note)]. Order parts so that the same ends sit together."""
        self.forms.append("flow"); x, y, w, h = rect; s = sum(p["value"] for p in parts)
        lw, mw, ew = w*.17, w*.27, w*.2; mx = x + w*.33; ex = x + w - ew
        gap = 6; low = 24; room = h - gap*(len(parts) - 1); k = room/s
        for _ in range(20):  # one scale for every ribbon; small parts keep a readable box
            small = [p for p in parts if p["value"]*k < low]
            k = (room - low*len(small))/max(1e-9, sum(p["value"] for p in parts if p not in small))
            if k <= 0:
                raise ValueError("flow: too many parts for this height")
        hs = [max(low, k*p["value"]) for p in parts]; big = hs.index(max(hs)); th0 = s*k; ty = y + (h - th0)/2
        self.box(x, ty, lw, th0, "dark")
        self.text(x + 10, ty, lw - 20, th0, [(total[0], dict(size=20, bold=True)), (total[1], dict(size=9.5))], color="FFFFFF", anchor="m")
        tops = [y + sum(hs[:i]) + gap*i for i in range(len(parts))]
        shades = ["accent", "muted", "gold", "dark"]
        groups = [[i for i, p in enumerate(parts) if p["end"] == e] for e in range(len(ends))]
        ly = ty
        for i, p in enumerate(parts):
            c = shades[p["end"] % 4]; th = k*p["value"]; m = tops[i] + hs[i]/2; t2 = th
            self._ribbon(x + lw, ly, ly + th, mx, m - t2/2, m + t2/2, c); ly += th
            self.box(mx, tops[i], mw, hs[i], "panel" if i == big else "soft"); self.box(mx, tops[i], 5, hs[i], c)
            nm = (p["name"], dict(bold=True, size=10.5)); nt = (p["note"], dict(size=8.5, color="grey"))
            self.text(mx + 14, tops[i], mw*.68 - 14, hs[i], [nm, nt] if hs[i] > 30 and p["note"] else [nm], anchor="m")
            self.text(mx + mw*.68, tops[i], mw*.32 - 10, hs[i], p["show"], 17 if i == big else 13, "accent" if i == big else "ink", True, "r", "m")
        for e, (ic, nm, nt) in enumerate(ends):
            g = groups[e]
            if not g:
                continue
            a, b = tops[g[0]], tops[g[-1]] + hs[g[-1]]; m = (a + b)/2; c = shades[e % 4]
            for i in g:
                t2 = k*parts[i]["value"]; mm = tops[i] + hs[i]/2
                self._ribbon(mx + mw, mm - t2/2, mm + t2/2, ex, mm - t2/2, mm + t2/2, c)
            self.box(ex, a, ew, b - a, c)
            self.icon(ic, ex + 10, m - 10, 20, "FFFFFF" if c != "gold" else "ink", c)
            self.text(ex + 38, a, ew - 44, b - a, [(nm, dict(bold=True, size=11)), (nt, dict(size=8.5))] if b - a > 32 else [[(nm + "  ", dict(bold=True, size=10)), (nt, dict(size=8.5))]], color="FFFFFF" if c != "gold" else "ink", anchor="m")

    def _ribbon(self, x1, a1, b1, x2, a2, b2, color):
        def curve(p, q, back=False):
            pts = []
            for k in range(17):
                t = k/16; e = t*t*(3 - 2*t); pts.append((x1 + (x2 - x1)*t, p + (q - p)*e))
            return pts[::-1] if back else pts
        if b1 - a1 < 1.2:
            b1 = a1 + 1.2
        if b2 - a2 < 1.2:
            b2 = a2 + 1.2
        base = self.col(color); tint = "".join(f"{int(int(base[i:i+2], 16)*.45 + 255*.55):02X}" for i in (0, 2, 4))
        self._poly(curve(a1, a2) + curve(b1, b2, True), tint)

    def waffle(self, rect, percent, yes, no):
        """100 squares: percent of them filled. yes and no: (big text, small text)."""
        self.forms.append("waffle"); x, y, w, h = rect; d = min(h, w*.7); c = d/10
        for i in range(100):
            r, k = 9 - i//10, i % 10
            self.box(x + k*c, y + r*c, c*.84, c*.84, "dark" if i < round(percent) else "faint")
        for (big, small), yy, col in ((no, y, "accent"), (yes, y + d*.5, "dark")):
            self.text(x + d + 14, yy, w - d - 14, d*.5 - 2, [(big, dict(size=19, bold=True, color=col)), (small, dict(size=9.5))])

    # ---- forms: options and choices -----------------------------------
    def coverage(self, rect, rows, done, left):
        """Shows what each option achieves and what it leaves undone.
        rows: [dict(name, note, percent, big, unit, best)]. done and left: names of the filled and empty parts."""
        self.forms.append("coverage"); x, y, w, h = rect; bx = x + w*.24; bw = w*.54
        self.box(bx, y + 2, 9, 9, "dark"); self.text(bx + 14, y, 150, 13, done, 8.5, "grey")
        self.box(bx + 170, y + 2, 9, 9, "faint"); self.text(bx + 184, y, 200, 13, left, 8.5, "grey")
        rh = (h - 18)/len(rows)
        for i, r in enumerate(rows):
            yy = y + 18 + i*rh; best = r.get("best")
            if best:
                self.box(x - 6, yy, w + 12, rh - 4, "panel", "accent", weight=1.5)
            self.text(x + 4, yy, w*.24 - 12, rh - 4, [(r["name"], dict(bold=True, size=12)), (r["note"], dict(size=8.5, color="grey"))], anchor="m")
            t = min(30, rh*.55); ty = yy + (rh - 4 - t)/2; f = bw*r["percent"]/100
            self.box(bx, ty, bw, t, "faint"); self.box(bx, ty, f, t, "accent" if best else "muted")
            self.text(bx, ty, f - 8, t, f"{r['percent']:g}%", 13, "FFFFFF", True, "r", "m")
            self.text(bx + bw + 14, yy, x + w - bx - bw - 16, rh - 4, [(r["big"], dict(bold=True, size=17, color="accent" if best else "ink")), (r["unit"], dict(size=8.5, color="grey"))], anchor="m")

    def fork(self, rect, question, branches):
        """One question and 2-4 answers. branches: [dict(icon, name, big, text, best)]."""
        self.forms.append("fork"); x, y, w, h = rect; qw = w*.24; bx = x + w*.36; n = len(branches); bh = (h - 10*(n - 1))/n
        q = min(h, 110); self.box(x, y + (h - q)/2, qw, q, "dark"); self.text(x + 10, y + (h - q)/2, qw - 20, q, question, 13, "FFFFFF", True, "c", "m")
        sx = x + qw + (bx - x - qw)/2; self.rule(x + qw, y + h/2 - 1, sx, y + h/2 - 1, "muted", 2)
        self.rule(sx, y + bh/2, sx, y + h - bh/2, "muted", 2)
        for i, b in enumerate(branches):
            yy = y + i*(bh + 10); best = b.get("best")
            self.rule(sx, yy + bh/2 - 1, bx, yy + bh/2 - 1, "accent" if best else "muted", 3 if best else 2)
            self.box(bx, yy, x + w - bx, bh, "panel" if best else "soft", "accent" if best else None, weight=2)
            self.icon(b["icon"], bx + 12, yy + bh/2 - 13, 26, "accent" if best else "muted", "panel" if best else "soft")
            r = x + w - bx - 50
            self.text(bx + 50, yy, r*.42, bh, [(b["name"], dict(bold=True, size=11)), (b["big"], dict(bold=True, size=19, color="accent" if best else "ink"))], anchor="m")
            self.text(bx + 50 + r*.44, yy, r*.54 - 8, bh, b["text"], 10, anchor="m")

    def matrix(self, rect, criteria, options, best=None):
        """Options against criteria, scored 0-4 with filled circles. options: [(name, note, [scores])]."""
        self.forms.append("matrix"); x, y, w, h = rect; nw = w*.3; cw = (w - nw)/len(criteria); rh = (h - 30)/len(options)
        for k, c in enumerate(criteria):
            self.text(x + nw + k*cw + 3, y, cw - 6, 26, c, 9.5, "accent", True, "c", "b")
        for i, (nm, nt, sc) in enumerate(options):
            yy = y + 30 + i*rh; hi = i == best
            self.box(x, yy, w, rh - 5, "panel" if hi else "soft", "accent" if hi else None, weight=1.5)
            self.text(x + 12, yy, nw - 16, rh - 5, [(nm, dict(bold=True, size=11.5))] + ([(nt, dict(size=8.5, color="grey"))] if nt else []), anchor="m")
            for k, v in enumerate(sc):
                d = min(26, rh - 16); cx = x + nw + k*cw + (cw - d)/2; cy = yy + (rh - 5 - d)/2; c = "accent" if hi else "muted"
                self.box(cx, cy, d, d, c if v >= 4 else "FFFFFF", c, S.OVAL, 1.5)
                if 0 < v < 4:
                    p = self.box(cx, cy, d, d, c, shape=S.PIE); p.adjustments[0] = 270*.6; p.adjustments[1] = ((270 + 90*v) % 360)*.6

    def versus(self, rect, left, right, why):
        """Today against proposed. left/right: dict(kicker, big, text, points=[(icon, text)]). why: text on the arrow."""
        self.forms.append("versus"); x, y, w, h = rect; a = w*.12; pw = (w - a)/2
        for d, px, fill, fg, sub in ((left, x, "soft", "ink", "grey"), (right, x + pw + a, "dark", "FFFFFF", "gold")):
            self.box(px, y, pw, h, fill)
            self.text(px + 18, y + 14, pw - 36, 14, d["kicker"].upper(), 9.5, sub, True)
            self.text(px + 18, y + 30, pw - 36, 42, d["big"], 30, "accent" if fill == "soft" else fg, True)
            self.text(px + 18, y + 74, pw - 36, 28, d["text"], 10.5, fg)
            st = (h - 114)/len(d["points"])
            for i, (ic, t) in enumerate(d["points"]):
                yy = y + 108 + i*st; self.rule(px + 18, yy, px + pw - 18, yy, "C9C0BB", .75)
                self.icon(ic, px + 18, yy + st/2 - 10, 20, "muted" if fill == "soft" else "gold", fill)
                self.text(px + 50, yy, pw - 68, st, t, 10.5, fg, anchor="m")
        self.box(x + pw + 6, y + h/2 - 40, a - 12, 80, "accent", shape=S.RIGHT_ARROW)
        self.text(x + pw + 4, y + h/2 + 44, a - 8, 40, why, 9.5, "accent", True, "c")

    # ---- forms: time, movement and position ---------------------------
    def milestones(self, rect, start, end, events):
        """True-to-scale time axis. events: [dict(at, big, text, icon, tone)]; tone good, watch, bad or calm."""
        self.forms.append("milestones"); x, y, w, h = rect; h = min(h, 170); n = len(events); cw = (w - 10*(n - 1))/n; ay = y + 20
        px = lambda v: x + 12 + (w - 24)*(v - start)/(end - start)
        self.box(x, ay - 3, w, 6, "faint"); prev = px(start)
        for e in events:
            if px(e["at"]) > prev:
                self.box(prev, ay - 3, px(e["at"]) - prev, 6, self._tone(e.get("tone", "calm")))
            prev = px(e["at"])
        for i, e in enumerate(events):
            c = self._tone(e.get("tone", "calm")); p = px(e["at"]); cx = x + i*(cw + 10)
            top = y + 50; m = min(max(p, cx + 8), cx + cw - 8)
            self._poly([(p, ay), (m, top)], None, False, c, 1.5)
            self.box(p - 7, ay - 7, 14, 14, c, "FFFFFF", S.OVAL, 1.5)
            self.box(cx, top, cw, h - 50, "soft"); self.box(cx, top, cw, 4, c)
            self.icon(e["icon"], cx + 8, top + 13, 18, c, "soft")
            self.text(cx + 32, top + 10, cw - 36, 24, e["big"], 17, "ink", True, anchor="m")
            self.text(cx + 8, top + 38, cw - 14, h - 90, e["text"], 9.5)

    def ruler(self, rect, low, high, marks, zones=(), unit=""):
        """Values placed on a scale, so distance shows the gap. marks: [dict(at, big, text, tone, up)].
        zones: [(from, to, text, color)]."""
        self.forms.append("ruler"); x, y, w, h = rect; ay = y + h/2 - 9
        px = lambda v: x + w*(v - low)/(high - low)
        self.box(x, ay, w, 18, "faint")
        for a, b, t, c in zones:
            self.box(px(a), ay, px(b) - px(a), 18, c)
            if t:
                self.text(px(a), ay, px(b) - px(a), 18, t, 9, "ink" if c in ("gold", "soft", "panel") else "FFFFFF", True, "c", "m")
        for m in marks:
            p = px(m["at"]); up = m.get("up", True); c = self._tone(m.get("tone", "calm")); bw = m.get("width", 120)
            bx = min(max(p - bw/2, x), x + w - bw); ty = y if up else ay + 34; bh = ay - 16 - y if up else y + h - ay - 34
            self.box(p - 1, ay - 14 if up else ay + 18, 2, 14, c); self.box(p - 5, ay + 4, 10, 10, "FFFFFF", c, S.OVAL, 2)
            self.text(bx, ty - (34 - bh if up and bh < 34 else 0), bw, max(bh, 34), [(m["big"], dict(size=17, bold=True, color=c if c != "gold" else "ink")), (m["text"], dict(size=9))], align="c", anchor="b" if up else "t")
        if unit:
            self.text(x, ay + 20, 160, 11, unit, 8, "grey")

    def _plot(self, rect, cats, kind, series, lo, hi, gap=45):
        """Native chart whose plot area fills the rect exactly, so shapes can be placed on its values."""
        x, y, w, h = rect; cd = CategoryChartData(); cd.categories = cats
        for nme, v in series:
            cd.add_series(nme, v)
        gf = self.s.shapes.add_chart(kind, Pt(x), Pt(y), Pt(w), Pt(h), cd); ch = gf.chart
        ch.has_legend = ch.has_title = False; ch.font.size, ch.font.name = Pt(9), self.font
        va = ch.value_axis; va.minimum_scale, va.maximum_scale = lo, hi; va.visible = False; va.has_major_gridlines = False
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        ch.category_axis.format.line.color.rgb = rgb("A6A6A6"); ch.category_axis.major_tick_mark = XL_TICK_MARK.NONE
        pa = ch._chartSpace.chart.plotArea; C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        for old in pa.findall(C + "layout"):
            pa.remove(old)
        lay = pa.makeelement(C + "layout", {}); man = lay.makeelement(C + "manualLayout", {}); lay.append(man)
        ph = (h - 20)/h
        for tag, val in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"), ("x", "0"), ("y", "0"), ("w", "1"), ("h", f"{ph:.5f}")):
            man.append(man.makeelement(C + tag, {"val": val}))
        pa.insert(0, lay); self.boxes.append(rect)
        n = len(cats)
        return ch, (lambda i: x + w*(i + .5)/n), (lambda v: y + (h - 20)*(hi - v)/(hi - lo))

    def story_line(self, rect, cats, lines, notes, floor=None, unit=""):
        """Line chart with explanations on the points that matter. lines: [(name, values, color)], named at their end.
        notes: [dict(line, at, text, tone, dx, dy)], at = category index; dx, dy move the note. floor: (value, name)."""
        self.forms.append("story_line"); x, y, w, h = rect; r = (x, y + 14, w - 96, h - 14)
        vals = [v for _, vs, _ in lines for v in vs] + ([floor[0]] if floor else []) + [0]
        lo, hi = min(vals), max(vals); m = (hi - lo)*.12; lo, hi = lo - (m if lo < 0 else 0), hi + m
        ch, px, py = self._plot(r, cats, XL_CHART_TYPE.LINE, [(a, b) for a, b, _ in lines], lo, hi)
        self.text(x, y, 200, 12, unit, 8.5, "grey")
        for s, (nm, vs, c) in zip(ch.plots[0].series, lines):
            s.format.line.color.rgb = rgb(self.col(c)); s.format.line.width = Pt(3); s.smooth = False; s.marker.style = XL_MARKER_STYLE.NONE
            self.text(x + w - 94, py(vs[-1]) - 12, 94, 26, nm, 9.5, c if c != "gold" else "ink", True, anchor="m")
        if floor:
            self.box(r[0], py(floor[0]), r[2], 1.2, "gold"); self.text(r[0] + 4, py(floor[0]) - 13, 160, 12, floor[1], 8.5, "grey", italic=True)
        for t in notes:
            vs = lines[t["line"]][1]; a, b = px(t["at"]), py(vs[t["at"]]); c = self._tone(t.get("tone", "bad"))
            nx, ny = a + t.get("dx", 14), b + t.get("dy", -46); nw = t.get("width", 116)
            self._poly([(a, b), (min(max(a, nx), nx + nw), ny + (26 if ny < b else 0))], None, False, c, 1)
            self.box(a - 5, b - 5, 10, 10, c, "FFFFFF", S.OVAL, 1.5)
            self.box(nx, ny, nw, 28, "FFFFFF", c); self.text(nx + 5, ny, nw - 10, 28, t["text"], 9, bold=True, anchor="m")

    def bridge(self, rect, steps, unit="", up_is_bad=True):
        """Explains how one total becomes another. steps: [(name, value)]; the first and last are totals.
        Stops if the movements do not add up."""
        self.forms.append("bridge"); x, y, w, h = rect; run = steps[0][1]; lo, vis, tops = [0], [run], [run]
        for _, v in steps[1:-1]:
            lo.append(min(run, run + v)); vis.append(abs(v)); tops.append(max(run, run + v)); run += v
        if abs(run - steps[-1][1]) > .051:
            raise ValueError(f"bridge: movements lead to {run:g}, but the last total is {steps[-1][1]:g}")
        if min(lo) < 0:
            raise ValueError("bridge: values below zero are not supported")
        lo.append(0); vis.append(steps[-1][1]); tops.append(steps[-1][1]); top = max(tops)*1.14
        ch, px, py = self._plot((x, y + 12, w, h - 12), [s[0] for s in steps], XL_CHART_TYPE.COLUMN_STACKED, [("Base", lo), ("Value", vis)], 0, top)
        ch.plots[0].gap_width, ch.plots[0].overlap = 40, 100; ch.plots[0].series[0].format.fill.background()
        self.text(x, y, 200, 12, unit, 8.5, "grey")
        for i, (nm, v) in enumerate(steps):
            total = i in (0, len(steps) - 1); c = "dark" if total else "accent" if (v > 0) == up_is_bad else "muted"
            f = ch.plots[0].series[1].points[i].format.fill; f.solid(); f.fore_color.rgb = rgb(self.col(c))
            self.text(px(i) - 40, py(tops[i]) - 19, 80, 17, f"{v:g}" if total else f"{v:+g}", 14, c, True, "c", "b")

    def ranges(self, rect, base, items, unit="", base_name="Base"):
        """What moves the result most. items: [(name, low, high, low text, high text)], sorted by size here."""
        self.forms.append("ranges"); x, y, w, h = rect; nw = w*.3; items = sorted(items, key=lambda i: i[1] - i[2])
        lo = min(i[1] for i in items); hi = max(i[2] for i in items); m = (hi - lo)*.36; lo, hi = lo - m, hi + m
        px = lambda v: x + nw + (w - nw)*(v - lo)/(hi - lo); rh = (h - 22)/len(items)
        self.text(px(base) - 60, y, 120, 16, f"{base_name} {base:g} {unit}", 10, "accent", True, "c")
        for i, (nm, a, b, at, bt) in enumerate(items):
            yy = y + 22 + i*rh; t = min(24, rh*.6); ty = yy + (rh - t)/2
            self.text(x, yy, nw - 10, rh, nm, 10.5, bold=i == 0, anchor="m")
            self.box(px(a), ty, px(base) - px(a), t, "muted"); self.box(px(base), ty, px(b) - px(base), t, "accent")
            self.text(px(a) - 74, ty, 70, t, at, 9.5, "grey", True, "r", "m"); self.text(px(b) + 4, ty, 70, t, bt, 9.5, "accent", True, "l", "m")
        self.box(px(base) - .75, y + 18, 1.5, h - 18, "ink")

    def stairs(self, rect, steps):
        """Steps that build on each other. steps: 3-5 of (icon, name, text)."""
        self.forms.append("stairs"); x, y, w, h = rect; n = len(steps); sw = w/n; low = h*.5
        for i, (ic, nm, tx) in enumerate(steps):
            hh = low + (h - low)*i/(n - 1); px = x + i*sw; last = i == n - 1; c = "accent" if last else "soft"; fg = "FFFFFF" if last else "ink"
            self.box(px, y + h - hh, sw - 4, hh, c); self.box(px, y + h - hh, sw - 4, 4, "dark")
            self.icon(ic, px + 10, y + h - hh + 14, 22, "FFFFFF" if last else "accent", c)
            self.text(px + 38, y + h - hh + 12, sw - 48, 28, nm, 11, fg, True, anchor="m")
            self.text(px + 10, y + h - hh + 44, sw - 22, low - 50, tx, 9.5, fg)

    # ---- forms: finance and planning -----------------------------------
    def table(self, rect, header, rows, widths=None, best=None, total=False, size=10):
        """Native table. First column left, the rest right-aligned. best: index of the row to highlight.
        total: True if the last row is a total. Cells may use **highlight**."""
        self.forms.append("table"); x, y, w, h = rect; n, m = len(rows) + 1, len(header)
        g = self.s.shapes.add_table(n, m, Pt(x), Pt(y), Pt(w), Pt(h)); tb = g.table; el = tb._tbl.tblPr
        tb.first_row = tb.horz_banding = False
        for e in list(el):
            el.remove(e)
        sid = el.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}tableStyleId", {}); sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"; el.append(sid)
        widths = widths or [2] + [1]*(m - 1); hh = min(30, h/n)
        for k, v in enumerate(widths):
            tb.columns[k].width = Pt(w*v/sum(widths))
        for i in range(n):
            tb.rows[i].height = Pt(hh if i == 0 else (h - hh)/(n - 1)); hi = best is not None and i == best + 1; tot = total and i == n - 1
            fill = "dark" if i == 0 else "panel" if hi or tot else "soft" if i % 2 else "FFFFFF"
            if len(rows[i - 1] if i else header) != m:
                raise ValueError(f"table: row {i} does not have {m} cells")
            for k in range(m):
                c = tb.cell(i, k); s = str(header[k] if i == 0 else rows[i - 1][k]); c.fill.solid(); c.fill.fore_color.rgb = rgb(self.col(fill))
                c.margin_left = c.margin_right = Pt(6); c.margin_top = c.margin_bottom = Pt(1); c.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = c.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.LEFT if k == 0 else PP_ALIGN.RIGHT
                z = size - (.5 if i == 0 else 0)
                for q, bit in enumerate(s.split("**")):
                    if bit:
                        r = p.add_run(); r.text = bit; r.font.name, r.font.size = self.font, Pt(z); r.font.bold = i == 0 or hi or tot or q % 2 == 1
                        r.font.color.rgb = rgb("FFFFFF" if i == 0 else self.col("accent" if q % 2 or hi and k else "ink"))
                self.words.append(s.replace("**", ""))
                cw = w*widths[k]/sum(widths) - 12; lines = max(1, -(-len(s)*z*.52//cw))
                if lines*z*1.2 > (hh if i == 0 else (h - hh)/(n - 1)) + 1:
                    self.warnings.append(f"Slide {self.n}: table cell is too full: {s[:40]!r}")
        self.boxes.append(rect)

    def bars(self, rect, items, best=None, mark=None):
        """Ranked horizontal bars. items: [(name, value, shown text)]. mark: (value, text) draws a benchmark line."""
        self.forms.append("bars"); x, y, w, h = rect; nw = w*.3; top = 16 if mark else 0; rh = (h - top)/len(items)
        hi = max([v for _, v, _ in items] + ([mark[0]] if mark else [])); k = (w - nw - 62)/hi
        for i, (nm, v, s) in enumerate(items):
            yy = y + top + i*rh; b = min(22, rh*.66); c = "accent" if i == best else "muted"
            self.text(x, yy, nw - 8, rh, nm, 10, bold=i == best, anchor="m")
            self.box(x + nw, yy + (rh - b)/2, max(1, v*k), b, c)
            self.text(x + w - 56, yy, 54, rh, s, 10.5, "accent" if i == best else "ink", True, "r", "m")
        if mark:
            mx = x + nw + mark[0]*k; self.rule(mx, y + 14, mx, y + h, "gold", 1.75)
            self.text(max(x, min(mx - 80, x + w - 160)), y, 160, 13, mark[1], 9, "grey", True, "c")

    def football(self, rect, items, mark=None, unit=""):
        """Valuation ranges by method. items: [(method, low, high, basis)]. mark: (value, text), for example the offer price."""
        self.forms.append("football"); self.boxes.append(rect); x, y, w, h = rect; nw = w*.32; top = 20 if mark else 0; rh = (h - top)/len(items)
        lo = min(i[1] for i in items); hi = max(i[2] for i in items); m = (hi - lo)*.16; lo, hi = lo - m, hi + m
        px = lambda v: x + nw + (w - nw)*(v - lo)/(hi - lo)
        if mark:
            self.rule(px(mark[0]), y + 16, px(mark[0]), y + h, "gold", 2)
        for i, (nm, a, b, basis) in enumerate(items):
            yy = y + top + i*rh; t = min(26, rh*.6); ty = yy + (rh - t)/2
            self.text(x, yy, nw - 12, rh, [(nm, dict(bold=True, size=10.5)), (basis, dict(size=8.5, color="grey"))], anchor="m")
            self.box(px(a), ty, px(b) - px(a), t, "accent" if i == 0 else "muted")
            self.text(px(a) - 48, ty, 44, t, f"{a:g}", 10.5, "ink", True, "r", "m"); self.text(px(b) + 4, ty, 44, t, f"{b:g}", 10.5, "ink", True, "l", "m")
        if mark:
            self.text(max(x + nw, min(px(mark[0]) - 90, x + w - 180)), y, 180, 14, mark[1], 10, "ink", True, "c")
        if unit:
            self.text(x, y, nw - 10, 12, unit, 8.5, "grey")

    def tree(self, rect, root, branches):
        """What a result is made of. root: (big, text). branches: [dict(icon, name, big, note, tone, items=[(name, value)])]."""
        self.forms.append("tree"); self.boxes.append(rect); x, y, w, h = rect; n = len(branches); rw = w*.19; bx = x + w*.26; bw = w*.34; lx = bx + bw + w*.05; bh = (h - 8*(n - 1))/n
        self.box(x, y + h/2 - 48, rw, 96, "dark"); self.text(x + 8, y + h/2 - 48, rw - 16, 96, [(root[0], dict(size=20, bold=True)), (root[1], dict(size=9.5))], color="FFFFFF", align="c", anchor="m")
        sx = x + rw + (bx - x - rw)/2; self.rule(x + rw, y + h/2, sx, y + h/2, "muted", 1.5); self.rule(sx, y + bh/2, sx, y + h - bh/2, "muted", 1.5)
        for i, b in enumerate(branches):
            yy = y + i*(bh + 8); c = self._tone(b.get("tone", "calm")); it = b["items"]
            self.rule(sx, yy + bh/2, bx, yy + bh/2, "muted", 1.5); self.box(bx, yy, bw, bh, "soft"); self.box(bx, yy, 4, bh, c)
            self.icon(b["icon"], bx + 13, yy + bh/2 - 11, 22, c, "soft")
            self.text(bx + 44, yy, bw*.55 - 40, bh, [(b["name"], dict(bold=True, size=10.5)), (b["note"], dict(size=8.5, color="grey"))], anchor="m")
            self.text(bx + bw*.58, yy, bw*.42 - 8, bh, b["big"], 16, c if c != "gold" else "ink", True, "r", "m")
            self.rule(bx + bw, yy + bh/2, lx - 4, yy + bh/2, "muted", 1); lh = bh/len(it)
            for k, (nm, v) in enumerate(it):
                self.text(lx + 4, yy + k*lh, (x + w - lx)*.68, lh, nm, 9.5, anchor="m"); self.text(lx + (x + w - lx)*.68, yy + k*lh, (x + w - lx)*.32, lh, v, 10.5, bold=True, align="r", anchor="m")
                self.rule(lx, yy + (k + 1)*lh, x + w, yy + (k + 1)*lh, "D9D5D2", .5)

    def gantt(self, rect, periods, rows):
        """Plan. periods: column names. rows: [(name, owner, start, end, text, tone)] in period numbers: 0 = start of the first
        period, 1.5 = middle of the second. If start equals end, it is a milestone."""
        self.forms.append("gantt"); x, y, w, h = rect; nw = w*.27; cw = (w - nw)/len(periods); rh = (h - 18)/len(rows)
        for k, p in enumerate(periods):
            self.box(x + nw + k*cw, y, cw - 1.5, 16, "dark"); self.text(x + nw + k*cw, y, cw - 1.5, 16, p, 9, "FFFFFF", True, "c", "m")
        for i, (nm, own, a, b, s, tone) in enumerate(rows):
            yy = y + 18 + i*rh; c = self._tone(tone); t = min(22, rh*.62); ty = yy + (rh - t)/2; bx = x + nw + a*cw
            self.box(x, yy, w, rh - 1.5, "soft" if i % 2 == 0 else "FFFFFF")
            self.text(x + 6, yy, nw - 12, rh - 1.5, [(nm, dict(bold=True, size=10)), (own, dict(size=8.5, color="grey"))], anchor="m")
            if a == b:
                self.box(bx - t*.45, ty + t*.05, t*.9, t*.9, c, shape=S.DIAMOND); left = a > len(periods)*.6
                self.text(x + nw + 4 if left else bx + t*.6, ty, bx - t*.6 - x - nw - 4 if left else x + w - bx - t*.6, t, s, 9.5, bold=True, align="r" if left else "l", anchor="m")
            else:
                self.box(bx, ty, (b - a)*cw, t, c); inside = len(s)*5 < (b - a)*cw - 10
                self.text(bx + 6 if inside else bx + (b - a)*cw + 5, ty, (b - a)*cw - 10 if inside else x + w - bx - (b - a)*cw - 5, t, s, 9, ("ink" if c == "gold" else "FFFFFF") if inside else "ink", True, anchor="m")

    def quadrant(self, rect, xaxis, yaxis, items, corners=("", "", "", "")):
        """Position on two measures. xaxis, yaxis: (name, low, high). items: [dict(name, x, y, d, tone, side)]; d is the bubble
        size, side "l" puts the name on the left. corners: names for top left, top right, bottom left, bottom right."""
        self.forms.append("quadrant"); x, y, w, h = rect; x += 16; w -= 16; h -= 14
        for k, c in enumerate(corners):
            cx, cy = x + (k % 2)*(w/2 + 1), y + (k//2)*(h/2 + 1); self.box(cx, cy, w/2 - 1, h/2 - 1, "panel" if k == 1 else "soft")
            self.text(cx + 6, cy + 4 if k < 2 else cy + h/2 - 17, w/2 - 14, 12, c, 8.5, "grey", True, "l" if k % 2 == 0 else "r")
        self.text(x, y + h + 3, w, 11, f"{xaxis[0]}   \u2192", 9, "grey", True, "r")
        v = self.text(x - 16 - h/2 + 6, y + h/2 - 6, h, 12, f"{yaxis[0]}   \u2192", 9, "grey", True, "r"); v.rotation = -90; self.texts.pop(); self.boxes.pop()
        for i in items:
            d = i.get("d", 16); c = self._tone(i.get("tone", "calm")); cx = x + w*(i["x"] - xaxis[1])/(xaxis[2] - xaxis[1]); cy = y + h*(1 - (i["y"] - yaxis[1])/(yaxis[2] - yaxis[1]))
            self.box(cx - d/2, cy - d/2, d, d, c, "FFFFFF", S.OVAL); left = i.get("side") == "l"
            self.text(cx - d/2 - 104 if left else cx + d/2 + 4, cy - 7, 100 if left else min(130, x + w - cx - d/2 - 4), 14, i["name"], 9.5, bold=True, align="r" if left else "l", anchor="m")

    def risks(self, rect, rows):
        """rows: [(risk, likelihood 1-3, impact 1-3, answer)], most important first."""
        self.forms.append("risks"); x, y, w, h = rect; a, b = w*.34, w*.13; rh = (h - 18)/len(rows)
        for nm, xx, ww in (("Risk", x + 6, a), ("Likely", x + a, b), ("Impact", x + a + b, b), ("Our answer", x + a + 2*b + 10, w - a - 2*b - 10)):
            self.text(xx, y, ww, 13, nm, 9, "accent", True)
        for i, (nm, p, q, s) in enumerate(rows):
            yy = y + 18 + i*rh; self.box(x, yy, w, rh - 3, "soft"); self.text(x + 6, yy, a - 12, rh - 3, nm, 9.5, bold=True, anchor="m")
            for v, xx in ((p, x + a), (q, x + a + b)):
                for k in range(3):
                    self.box(xx + k*12, yy + (rh - 3)/2 - 4.5, 9, 9, ("accent" if v == 3 else "gold" if v == 2 else "muted") if k < v else "FFFFFF", "muted", S.OVAL, .5)
            self.text(x + a + 2*b + 10, yy, w - a - 2*b - 16, rh - 3, s, 9.5, anchor="m")

    # ---- supports: they carry the reading ------------------------------
    def kpis(self, rect, items, best=None):
        """Strip of key numbers. items: 3-5 of (icon, big, text). best: index of the one that matters most."""
        self.forms.append("kpis"); x, y, w, h = rect; n = len(items); cw = (w - 8*(n - 1))/n
        for i, (ic, big, tx) in enumerate(items):
            hi = i == best; f = "accent" if hi else "soft"; xx = x + i*(cw + 8); self.box(xx, y, cw, h, f)
            self.icon(ic, xx + 11, y + h/2 - 13, 26, "FFFFFF" if hi else "accent", f)
            self.text(xx + 47, y, cw - 52, h, [(big, dict(size=18, bold=True, color="FFFFFF" if hi else "ink")), (tx, dict(size=9))], color="FFFFFF" if hi else "grey", anchor="m")

    def insights(self, rect, title, points):
        """Reading guide beside a visual: why it happens and what it means. points: 2-4 of (icon, lead, text).
        Put **stars** around the one conclusion to remember."""
        self.forms.append("insights"); x, y, w, h = rect; self.box(*rect, "soft"); self.box(x, y, w, 3, "accent")
        self.text(x + 12, y + 10, w - 24, 15, title.upper() if (self.t or {}).get("caps") else title, 10.5 if (self.t or {}).get("caps") else 11.5, "accent", True); ph = (h - 34)/len(points)
        for i, (ic, lead, tx) in enumerate(points):
            yy = y + 30 + i*ph
            if i:
                self.rule(x + 12, yy, x + w - 12, yy, "D9D5D2", .75)
            self.icon(ic, x + 12, yy + ph/2 - 11, 22, "accent", "soft")
            self.text(x + 44, yy, w - 54, ph, [(lead, dict(bold=True, size=10.5)), (tx, dict(size=9.5))], anchor="m")

    # ---- small supporting parts ---------------------------------------
    def fact(self, rect, big, text, icon=None, fill="soft"):
        """One number that supports the main visual."""
        x, y, w, h = rect; dark = fill in ("dark", "accent"); self.box(*rect, fill); d = 0
        if icon:
            self.icon(icon, x + 12, y + h/2 - 13, 26, "FFFFFF" if dark else "accent", fill); d = 38
        self.text(x + 12 + d, y, w - 20 - d, h, [(big, dict(size=20, bold=True, color="FFFFFF" if dark else "accent")), (text, dict(size=9.5))], color="FFFFFF" if dark else "ink", anchor="m")

    def takeaway(self, rect, lead, text, fill="dark"):
        """The answer or decision, in one sentence."""
        x, y, w, h = rect; dark = fill in ("dark", "accent"); self.box(*rect, fill)
        self.text(x + 14, y, w - 28, h, [[(lead + "  ", dict(bold=True, color="gold" if dark else "accent")), text]], 11.5, "FFFFFF" if dark else "ink", anchor="m")

    # ---- checks -------------------------------------------------------
    def _check(self):
        if self.s is None:
            return
        n = self.n; warn = lambda m: self.warnings.append(f"Slide {n}: {m}")
        for a, b, c, d in self.boxes:
            if a < -1 or b < -1 or a + c > 961 or b + d > self.H + 1:
                warn(f"something runs off the slide at x={a:.0f}, y={b:.0f}"); break
        for i, p in enumerate(self.texts):
            for q in self.texts[i + 1:]:
                if min(p[0] + p[2], q[0] + q[2]) - max(p[0], q[0]) > 4 and min(p[1] + p[3], q[1] + q[3]) - max(p[1], q[1]) > 4:
                    warn(f"text overlaps: {p[4]!r} and {q[4]!r}")
        main = [f for f in self.forms if f in MAIN]; words = sum(len(s.split()) for s in self.words)
        if not main:
            warn("no visual form, only text and boxes")
        if len(main) > 3:
            warn(f"{len(main)} main forms compete; keep at most 3")
        full = self.forms and self.forms[0] in ("summary", "cards")   # these fill a page alone
        if len(self.forms) < 2 and not full:
            warn("too thin: add a second form that explains why, or what it means")
        if words < 90:
            warn(f"too thin: only {words} words and numbers. Add evidence, causes or consequences from the data")
        if words > 260:
            warn(f"too full: {words} words. Cut repetition")
        if self.icon_count < 2 and not full:
            warn("fewer than 2 icons")
        if self.marks > 5:
            warn(f"{self.marks} highlights: keep only the conclusions, 5 at most")
        bx, by, bw, bh = self.body; hit = 0
        for i in range(30):
            for k in range(14):
                u, v = bx + bw*(i + .5)/30, by + bh*(k + .5)/14
                hit += any(a - 8 <= u <= a + c + 8 and b - 8 <= v <= b + d + 8 for a, b, c, d in self.boxes)
        if hit < 420*.8:
            warn(f"only {hit*100//420}% of the page is used")
        if tuple(self.forms) in self.history:
            warn("same composition as an earlier slide")
        self.history.append(tuple(self.forms))
        if self.facts:
            for m in sorted(set(re.findall(r"(?<![\w.])\d[\d,]*\.?\d*", " ".join(self.words)))):
                v = self._num(m)
                if v not in self.facts and not (v == int(v) and (v < 10 or 1990 <= v <= 2060)):
                    warn(f"number {m} is not in the fact list")

    def notes(self, text):
        self.s.notes_slide.notes_text_frame.text = text

    def save(self, path):
        self._check(); self.s = None; self.prs.save(path)
        if self.story and len(self.story) != self.n:
            self.warnings.append(f"The story has {len(self.story)} parts but the deck has {self.n} slides")
        print("Saved", path); print("\n".join(self.warnings) or "Checks passed")
        for m in dict.fromkeys(self.notices):
            print("Notice:", m)
        return self.warnings


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")   # prints how to call every form
    import inspect
    skip = {"col", "rule", "save", "contrast"}
    for name, f in sorted({**vars(MoreForms), **vars(Deck)}.items()):
        if inspect.isfunction(f) and not name.startswith("_") and name not in skip and name != "pt":
            print(f"d.{name}{str(inspect.signature(f)).replace('self, ', '')}\n    {' '.join((f.__doc__ or '').split())}")
    print("Icons:", ", ".join(sorted(ICONS)))
