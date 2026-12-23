"""More visual forms for Deck. Same rules: a rect is (x, y, w, h); text may use **highlight**."""

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE as S

LINE = "D9D5D2"


class MoreForms:
    def _shades(self):
        return ["dark", "accent", "muted", "gold", "pale", "panel"]

    def _on(self, fill):
        """Readable text colour on a fill."""
        c = self.col(fill); v = [int(c[i:i+2], 16)/255 for i in (0, 2, 4)]
        return "ink" if .3*v[0] + .59*v[1] + .11*v[2] > .58 else "FFFFFF"

    def donut(self, rect, items, centre):
        """Shares of a total, at most 6. items: [(name, value, shown text)], largest first. centre: (big, text)."""
        self.forms.append("donut"); x, y, w, h = rect; d = min(h, w*.5); cd = CategoryChartData(); cd.categories = [i[0] for i in items]; cd.add_series("Share", [i[1] for i in items])
        ch = self.s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, self.pt(x), self.pt(y + (h - d)/2), self.pt(d), self.pt(d), cd).chart; ch.has_legend = ch.has_title = False; self.boxes.append(rect)
        for i in range(len(items)):
            f = ch.plots[0].series[0].points[i].format.fill; f.solid(); f.fore_color.rgb = RGBColor.from_string(self.col(self._shades()[i]))
        self.text(x + d*.27, y + h/2 - 26, d*.46, 52, [(centre[0], dict(size=18, bold=True)), (centre[1], dict(size=8.5, color="grey"))], align="c", anchor="m")
        rh = min(44, h/len(items)); y0 = y + (h - rh*len(items))/2; lx = x + d + 14
        for i, (nm, _, s) in enumerate(items):
            yy = y0 + i*rh; self.box(lx, yy + rh/2 - 5, 10, 10, self._shades()[i]); self.text(lx + 18, yy, x + w - lx - 74, rh, nm, 10.5, bold=i == 0, anchor="m")
            self.text(x + w - 56, yy, 56, rh, s, 13, "accent" if i == 0 else "ink", True, "r", "m"); self.rule(lx, yy + rh, x + w, yy + rh, LINE, .5)

    def funnel(self, rect, stages):
        """What is lost between steps. stages: [(name, value, shown text, comment)], first is the largest."""
        self.forms.append("funnel"); self.boxes.append(rect); x, y, w, h = rect; n = len(stages); rh = h/n; fw = w*.5; top = stages[0][1]
        for i, (nm, v, s, c) in enumerate(stages):
            b = max(fw*v/top, 46); yy = y + i*rh; f = "accent" if i == n - 1 else "dark" if i == 0 else "muted"; self.box(x + (fw - b)/2, yy, b, rh - 6, f)
            self.text(x + (fw - b)/2, yy, b, rh - 6, s, 14, "FFFFFF", True, "c", "m")
            self.text(x + fw + 14, yy, w - fw - 14, rh - 6, [(nm, dict(bold=True, size=10.5)), (c, dict(size=9.5, color="grey"))], anchor="m"); self.rule(x + fw + 14, yy + rh - 4, x + w, yy + rh - 4, LINE, .5)

    def heatmap(self, rect, columns, rows, show="{:g}", base=None, high_is_good=True, corner=""):
        """Table coloured by value. rows: [(name, [values])]. base: (row, column) outlines the base case. corner: what the axes are."""
        self.forms.append("heatmap"); x, y, w, h = rect; nw = w*.24; cw = (w - nw)/len(columns); rh = (h - 22)/len(rows); vs = [v for _, r in rows for v in r]; lo, hi = min(vs), max(vs)
        self.text(x, y, nw - 6, 18, corner, 8.5, "grey", anchor="m")
        a = self.col("accent")
        for k, c in enumerate(columns):
            self.text(x + nw + k*cw, y, cw, 18, str(c), 9.5, "accent", True, "c", "m")
        for i, (nm, r) in enumerate(rows):
            yy = y + 22 + i*rh; self.text(x, yy, nw - 8, rh - 3, str(nm), 10, bold=True, anchor="m")
            for k, v in enumerate(r):
                q = (v - lo)/((hi - lo) or 1); q = q if high_is_good else 1 - q; f = "".join(f"{round(int(a[j:j+2], 16)*(.06 + .84*q) + 255*(.94 - .84*q)):02X}" for j in (0, 2, 4)); b = base == (i, k)
                self.box(x + nw + k*cw, yy, cw - 3, rh - 3, f, "gold" if b else None, weight=3); self.text(x + nw + k*cw, yy, cw - 3, rh - 3, show.format(v), 11, self._on(f), b, "c", "m")

    def pyramid(self, rect, levels):
        """Levels that rest on each other. levels: 3-5 of (name, text), top first."""
        self.forms.append("pyramid"); self.boxes.append(rect); x, y, w, h = rect; n = len(levels); pw = w*.46; rh = h/n
        for i, (nm, tx) in enumerate(levels):
            a, b = pw*i/n/2, pw*(i + 1)/n/2 - 1; yy = y + i*rh; c = x + pw/2; f = "accent" if i == 0 else "dark" if i == n - 1 else "muted"
            self._poly([(c - a, yy), (c + a + .1, yy), (c + b, yy + rh - 4), (c - b, yy + rh - 4)], f)
            self.text(x + pw + 12, yy, w - pw - 12, rh - 4, [(nm, dict(bold=True, size=11.5, color="accent" if i == 0 else "ink")), (tx, dict(size=9.5))], anchor="m"); self.rule(c + b, yy + rh - 3, x + w, yy + rh - 3, LINE, .75)
            self.text(c - 20, yy + (rh*.3 if i == 0 else 0), 40, rh*(.66 if i == 0 else 1) - 4, str(i + 1), 13, "FFFFFF", True, "c", "m")

    def cycle(self, rect, centre, steps):
        """A loop that feeds itself. centre: short text. steps: exactly 4 of (icon, name, text), clockwise from top left."""
        self.forms.append("cycle"); x, y, w, h = rect; bw, bh = (w - 70)/2, (h - 44)/2; P = [(x, y), (x + bw + 70, y), (x + bw + 70, y + bh + 44), (x, y + bh + 44)]
        for i, ((ic, nm, tx), (px, py)) in enumerate(zip(steps, P)):
            self.box(px, py, bw, bh, "soft"); self.box(px, py, bw, 3, "accent"); self.icon(ic, px + 12, py + 14, 24, "accent", "soft")
            self.text(px + 46, py + 14, bw - 54, 24, f"{i + 1}. {nm}", 11.5, bold=True, anchor="m"); self.text(px + 12, py + 46, bw - 24, bh - 52, tx, 11)
        for sh, a, b in ((S.RIGHT_ARROW, x + bw + 20, y + bh*.3), (S.DOWN_ARROW, x + w - bw/2 - 13, y + bh + 9), (S.LEFT_ARROW, x + bw + 20, y + h - bh*.3 - 26), (S.UP_ARROW, x + bw/2 - 13, y + bh + 9)):
            self.box(a, b, 28, 26, "gold", shape=sh)
        d = 92; self.box(x + w/2 - d/2, y + h/2 - d/2, d, d, "dark", "FFFFFF", S.OVAL, 4); self.text(x + w/2 - d/2 + 8, y + h/2 - d/2, d - 16, d, centre, 11, "FFFFFF", True, "c", "m")

    def process(self, rect, steps, best=None):
        """Steps from left to right with detail below. steps: 3-6 of (icon, name, [short points], result). best: step to highlight."""
        self.forms.append("process"); x, y, w, h = rect; n = len(steps); sw = w/n
        for i, (ic, nm, pts, res) in enumerate(steps):
            px = x + i*sw; f = "accent" if i == best else "dark"; self.box(px, y, sw - 2 + (8 if i < n - 1 else 0), 42, f, "FFFFFF", S.PENTAGON if i == 0 else S.CHEVRON, 1)
            self.icon(ic, px + (12 if i == 0 else 26), y + 12, 18, "FFFFFF", f); self.text(px + (36 if i == 0 else 50), y, sw - 66, 42, nm, 10.5, "FFFFFF", True, anchor="m")
            self.box(px, y + 48, sw - 8, h - 48, "panel" if i == best else "soft"); m = (h - 48 - 40)/len(pts)
            for k, p in enumerate(pts):
                self.box(px + 10, y + 56 + k*m + m/2 - 2.5, 5, 5, "accent", shape=S.OVAL); self.text(px + 22, y + 54 + k*m, sw - 40, m, p, 9.5, anchor="m")
            self.rule(px + 10, y + h - 32, px + sw - 18, y + h - 32, LINE, .75); self.text(px + 10, y + h - 31, sw - 28, 28, res, 11.5, "accent", True, anchor="m")

    def targets(self, rect, items):
        """Result against target. items: [(name, actual, target, shown text, reached True/False)]. Each row has its own scale."""
        self.forms.append("targets"); x, y, w, h = rect; nw, sw = w*.3, w*.2; bw = w - nw - sw; top = 16; rh = (h - top)/len(items)
        self.rule(x + nw, y + 2, x + nw, y + 11, "ink", 2); self.text(x + nw + 6, y, 120, 13, "target", 8.5, "grey")
        for i, (nm, a, t, s, ok) in enumerate(items):
            yy = y + top + i*rh; m = max(a, t)*1.12; b = min(20, rh*.55); c = "muted" if ok else "accent"
            self.text(x, yy, nw - 8, rh, nm, 10.5, bold=not ok, anchor="m"); self.box(x + nw, yy + (rh - b)/2, bw, b, "soft"); self.box(x + nw, yy + (rh - b)/2, bw*a/m, b, c)
            self.rule(x + nw + bw*t/m, yy + (rh - b)/2 - 4, x + nw + bw*t/m, yy + (rh + b)/2 + 4, "ink", 2.25); self.text(x + w - sw + 6, yy, sw - 6, rh, s, 11, "ink" if ok else "accent", True, "r", "m")

    def dumbbell(self, rect, items, names):
        """Distance between two points, one row each. items: [(name, first, second, comment)]. names: what the two points are."""
        self.forms.append("dumbbell"); self.boxes.append(rect); x, y, w, h = rect; nw, cw = w*.24, w*.24; bw = w - nw - cw - 40; vs = [v for i in items for v in i[1:3]]; lo, hi = min(vs), max(vs); px = lambda v: x + nw + 20 + bw*(v - lo)/((hi - lo) or 1); rh = (h - 20)/len(items)
        for k, (nm, c) in enumerate(zip(names, ("muted", "accent"))):
            self.box(x + nw + 12 + k*130, y + 2, 10, 10, c, shape=S.OVAL); self.text(x + nw + 27 + k*130, y, 112, 14, nm, 9, "grey", anchor="m")
        for i, (nm, a, b, s) in enumerate(items):
            yy = y + 20 + i*rh; m = yy + rh/2; self.text(x, yy, nw - 6, rh, nm, 10.5, bold=True, anchor="m"); self.rule(min(px(a), px(b)), m - 1.5, max(px(a), px(b)), m + 1.5, "panel", 3)
            for v, c, left in ((a, "muted", a < b), (b, "accent", b <= a)):
                self.box(px(v) - 7, m - 7, 14, 14, c, "FFFFFF", S.OVAL); self.text(px(v) - 46 if left else px(v) + 10, m - 8, 36, 16, f"{v:g}", 10.5, c, True, "r" if left else "l", "m")
            self.text(x + w - cw + 14, yy, cw - 14, rh, s, 9.5, anchor="m"); self.rule(x, yy + rh, x + w, yy + rh, LINE, .5)

    def cards(self, rect, items):
        """Options or scenarios side by side, 3-5. items: [dict(tag, kicker, name, big, unit, rows=[(label, value)], note, best)]."""
        self.forms.append("cards"); x, y, w, h = rect; n = len(items); cw = (w - 10*(n - 1))/n
        for i, c in enumerate(items):
            px = x + i*(cw + 10); b = c.get("best"); f = "panel" if b else "soft"; self.box(px, y, cw, h, f, "accent" if b else None, weight=2)
            self.badge(c["tag"], px + 10, y + 10, 32, "accent" if b else "muted"); self.text(px + 50, y + 8, cw - 56, 36, [(c["kicker"], dict(size=8.5, bold=True, color="accent" if b else "grey")), (c["name"], dict(size=11, bold=True))], anchor="m")
            self.text(px + 12, y + 50, cw - 20, 27, c["big"], 20, "accent" if b else "ink", True, anchor="m"); self.text(px + 12, y + 77, cw - 20, 13, c["unit"], 9, "grey")
            rh = min(48, (h - 98 - 44)/len(c["rows"]))
            for k, (a, v) in enumerate(c["rows"]):
                yy = y + 98 + k*rh; self.rule(px + 12, yy, px + cw - 12, yy, LINE, .75); self.text(px + 12, yy, (cw - 24)*.62, rh, a, 9.5, "grey", anchor="m"); self.text(px + 12 + (cw - 24)*.62, yy, (cw - 24)*.38, rh, v, 11, "accent" if b else "ink", True, "r", "m")
            self.text(px + 12, y + h - 42, cw - 24, 36, c["note"], 9.5, italic=True, anchor="b")

    def variance(self, rect, rows, names=("Actual", "Plan"), unit=""):
        """Result against plan with the difference drawn. rows: [(name, actual, plan, True if higher is better)]. The last row is the total."""
        self.forms.append("variance"); self.boxes.append(rect); x, y, w, h = rect; a, b, c = w*.3, w*.14, w*.14; z = x + a + b + c + (w - a - b - c)*.5; hw = (w - a - b - c)*.5 - 48; rh = (h - 20)/len(rows); m = max(abs(r[1] - r[2]) for r in rows) or 1
        for t, px, pw, al in ((unit, x, a, "l"), (names[0], x + a, b, "r"), (names[1], x + a + b, c, "r"), ("Difference", x + a + b + c, w - a - b - c, "c")):
            self.text(px, y, pw, 14, t, 9.5, "accent" if al != "l" else "grey", al != "l", al)
        self.rule(x, y + 17, x + w, y + 17, "accent", 1)
        for i, (nm, v, p, up) in enumerate(rows):
            yy = y + 20 + i*rh; tot = i == len(rows) - 1; df = v - p; good = df == 0 or (df > 0) == up
            if tot:
                self.box(x, yy, w, rh, "panel")
            for t, px, pw, al in ((nm, x + 6, a - 6, "l"), (f"{v:g}", x + a, b, "r"), (f"{p:g}", x + a + b, c, "r")):
                self.text(px, yy, pw, rh, t, 10.5, bold=tot or al == "r" and px == x + a, align=al, anchor="m")
            t = min(18, rh*.6); k = hw*abs(df)/m; col = "muted" if good else "accent"; self.box(z if df >= 0 else z - k, yy + (rh - t)/2, max(k, .8), t, col)
            self.text(z + k + 5 if df >= 0 else z - k - 47, yy, 42, rh, f"{df:+.3g}", 10.5, col if not good else "ink", True, "l" if df >= 0 else "r", "m")
            if not tot:
                self.rule(x, yy + rh, x + w, yy + rh, LINE, .5)
        self.rule(z, y + 20, z, y + h, "ink", .75)

    def stacks(self, rect, left, right):
        """Two columns that must be equal, such as uses and sources of money. left, right: (title, [(name, value)]). Stops if totals differ."""
        self.forms.append("stacks"); self.boxes.append(rect); x, y, w, h = rect; tl, tr = (sum(v for _, v in s[1]) for s in (left, right))
        if abs(tl - tr) > .051:
            raise ValueError(f"stacks: {left[0]} {tl:g} is not equal to {right[0]} {tr:g}")
        bw = w*.17; H = h - 24
        for (tt, its), bx, tx, al in ((left, x + w*.3, x, "r"), (right, x + w*.53, x + w*.72, "l")):
            self.text(bx - 30, y, bw + 60, 18, f"{tt}: {tl:g}", 12, "accent", True, "c"); yy = y + 24; free = H - 2*(len(its) - 1); tight = [max(16, free*v/tl) for _, v in its]; k = free/sum(tight)
            for i, (nm, v) in enumerate(its):
                sh = tight[i]*k; f = self._shades()[i % 5]; self.box(bx, yy, bw, sh, f); self.text(bx, yy, bw, sh, f"{v:g}", 12, self._on(f), True, "c", "m")
                self.text(tx, yy, w*.28 - 4, sh, [(nm, dict(bold=True, size=10))] + ([(f"{v/tl:.0%}", dict(size=9, color="grey"))] if sh > 28 else []), align=al, anchor="m"); yy += sh + 2
        self.text(x + w*.47, y + 24, w*.06, H, "=", 24, "muted", True, "c", "m")

    def grid4(self, rect, cells, best=None):
        """Four views of one subject, such as strengths and risks. cells: 4 of (icon, title, [2-4 short points])."""
        self.forms.append("grid4"); x, y, w, h = rect; cw, chh = (w - 12)/2, (h - 12)/2
        for i, (ic, tt, pts) in enumerate(cells):
            px, py = x + (i % 2)*(cw + 12), y + (i//2)*(chh + 12); f = "panel" if i == best else "soft"; self.box(px, py, cw, chh, f); self.box(px, py, 4, chh, "accent" if i == best else "muted")
            self.icon(ic, px + 14, py + 9, 20, "accent", f); self.text(px + 42, py + 9, cw - 50, 20, tt, 11.5, "accent", True, anchor="m"); m = (chh - 38)/len(pts)
            for k, p in enumerate(pts):
                self.box(px + 18, py + 34 + k*m + m/2 - 2, 4.5, 4.5, "muted", shape=S.OVAL); self.text(px + 32, py + 34 + k*m, cw - 42, m, p, 10, anchor="m")

    def summary(self, rect, points):
        """The whole message on one page. points: 3-6 of (icon, lead, text, big number, what the number is)."""
        self.forms.append("summary"); x, y, w, h = rect; rh = (h - 6*(len(points) - 1))/len(points)
        for i, (ic, lead, tx, big, cap) in enumerate(points):
            yy = y + i*(rh + 6); self.box(x, yy, w, rh, "soft"); self.box(x, yy, 46, rh, "dark"); self.text(x, yy, 46, rh, str(i + 1), 18, "FFFFFF", True, "c", "m"); self.icon(ic, x + 60, yy + rh/2 - 13, 26, "accent", "soft")
            self.text(x + 102, yy, w*.72 - 102, rh, [(lead, dict(bold=True, size=12)), (tx, dict(size=10))], anchor="m"); self.rule(x + w*.74, yy + 8, x + w*.74, yy + rh - 8, LINE, .75)
            self.text(x + w*.755, yy, w*.235, rh, [(big, dict(bold=True, size=19, color="accent")), (cap, dict(size=9, color="grey"))], anchor="m")

    def house(self, rect, goal, pillars, base):
        """Strategy on one page: goal on top, 3-5 pillars, base below. pillars: [(icon, name, text)]. base: text."""
        self.forms.append("house"); x, y, w, h = rect; r = h*.2; b = 34; self._poly([(x, y + r), (x + w/2, y), (x + w, y + r)], "dark"); self.text(x + w*.2, y + r*.42, w*.6, r*.52, goal, 12.5, "FFFFFF", True, "c", "m"); n = len(pillars); pw = (w - 10*(n - 1))/n; ph = h - r - b - 16
        for i, (ic, nm, tx) in enumerate(pillars):
            px = x + i*(pw + 10); py = y + r + 8; self.box(px, py, pw, ph, "soft"); self.box(px, py, pw, 4, "accent"); self.icon(ic, px + pw/2 - 14, py + 14, 28, "accent", "soft")
            self.text(px + 8, py + 48, pw - 16, 18, nm, 11.5, bold=True, align="c", anchor="m"); self.text(px + 10, py + 70, pw - 20, ph - 76, tx, 9.5, align="c")
        self.box(x, y + h - b, w, b, "muted"); self.text(x + 10, y + h - b, w - 20, b, base, 11, "FFFFFF", True, "c", "m")

    def multiples(self, rect, cats, panels, across=3):
        """The same small chart for several units, on one scale. panels: [(name, [values], comment, highlight True/False)]."""
        self.forms.append("multiples"); x, y, w, h = rect; rows = -(-len(panels)//across); cw, rh = (w - 14*(across - 1))/across, (h - 12*(rows - 1))/rows; hi = max(v for p in panels for v in p[1])*1.2; lo = min(0, *(v for p in panels for v in p[1]))*1.2
        for i, (nm, vs, s, on) in enumerate(panels):
            px, py = x + (i % across)*(cw + 14), y + (i//across)*(rh + 12); self.text(px, py, cw, 14, nm, 10.5, "accent" if on else "ink", True); self.text(px, py + 14, cw, 12, s, 9, "grey")
            ch, X, Y = self._plot((px, py + 28, cw, rh - 28), cats, XL_CHART_TYPE.COLUMN_CLUSTERED, [(nm, vs)], lo, hi); ch.plots[0].gap_width = 40; f = ch.plots[0].series[0]; f.invert_if_negative = False; f.format.fill.solid(); f.format.fill.fore_color.rgb = RGBColor.from_string(self.col("accent" if on else "muted"))
            for k in (0, len(vs) - 1):
                self.text(X(k) - 22, Y(max(vs[k], 0)) - 13, 44, 12, f"{vs[k]:g}", 9.5, bold=True, align="c")

    def levels(self, rect, names, rows):
        """Where we are and where we want to be. names: 3-5 level names, lowest first. rows: [(topic, now 1-n, target 1-n, what closes the gap)]."""
        self.forms.append("levels"); x, y, w, h = rect; nw, tw = w*.2, w*.32; cw = (w - nw - tw)/len(names); rh = (h - 22)/len(rows)
        for k, n in enumerate(names):
            self.text(x + nw + k*cw, y, cw, 16, n, 9, "accent", True, "c", "m")
        self.text(x + w - tw + 12, y, tw - 12, 16, "What closes the gap", 9, "accent", True, anchor="m")
        for i, (nm, a, b, s) in enumerate(rows):
            yy = y + 22 + i*rh; m = yy + rh/2 - 2; self.box(x, yy, w, rh - 4, "soft"); self.text(x + 8, yy, nw - 10, rh - 4, nm, 10.5, bold=True, anchor="m"); px = lambda v: x + nw + (v - .5)*cw
            self.rule(px(1), m - .5, px(len(names)), m + .5, "pale", 1); self.rule(px(a), m - 2, px(b), m + 2, "accent", 4); self.box(px(a) - 8, m - 8, 16, 16, "muted", "FFFFFF", S.OVAL, 1.5)
            if b != a:
                self.box(px(b) - 8, m - 8, 16, 16, "accent", "FFFFFF", S.OVAL, 1.5)
            self.text(x + w - tw + 12, yy, tw - 18, rh - 4, s, 9.5, anchor="m")

    def slope(self, rect, names, items, show="{:g}"):
        """Who moved up and who moved down between two dates. names: the two dates. items: [(name, first, last, highlight)]."""
        self.forms.append("slope"); x, y, w, h = rect; a, b = x + w*.34, x + w*.66; vs = [v for i in items for v in i[1:3]]; lo, hi = min(vs), max(vs); py = lambda v: y + 30 + (h - 44)*(1 - (v - lo)/((hi - lo) or 1)); self.boxes.append(rect)
        for n, px in zip(names, (a, b)):
            self.text(px - 60, y, 120, 14, n, 10.5, "accent", True, "c"); self.rule(px, y + 18, px, y + h, "pale", 1)
        pos = []
        for side in (1, 2):   # keep the labels apart
            p = {}; last = -99
            for i in sorted(items, key=lambda i: -i[side]):
                last = max(py(i[side]) - 7, last + 15); p[i[0]] = last
            pos.append(p)
        for nm, u, v, on in sorted(items, key=lambda i: i[3]):
            c = "accent" if on else "muted"; self._poly([(a, py(u)), (b, py(v))], None, False, c, 3 if on else 1.75)
            for px, q in ((a, u), (b, v)):
                self.box(px - 4.5, py(q) - 4.5, 9, 9, c, "FFFFFF", S.OVAL)
            self.text(x, pos[0][nm], w*.34 - 12, 14, f"{nm}  {show.format(u)}", 10, c, on, "r", "m"); self.text(b + 12, pos[1][nm], w*.34 - 12, 14, f"{show.format(v)}  {nm}", 10, c, on, "l", "m")

    def mekko(self, rect, columns, segments, best=0):
        """A market in one picture: width = size, height = share. columns: [(name, size, shown size, [shares, adding to 100])].
        segments: names of the shares, bottom first. best: the segment to highlight."""
        self.forms.append("mekko"); x, y, w, h = rect; tot = sum(c[1] for c in columns); W = w - 3*(len(columns) - 1); H = h - 52; px = x; cs = ["muted", "pale", "panel", "soft"]; cs.insert(best, "accent")
        for i, s in enumerate(segments):
            self.box(x + i*130, y + 2, 10, 10, cs[i]); self.text(x + i*130 + 15, y, 112, 14, s, 9, "grey", anchor="m")
        for nm, v, s, sh in columns:
            if abs(sum(sh) - 100) > .6:
                raise ValueError(f"mekko: shares of {nm} add to {sum(sh):g}, not 100")
            cw = W*v/tot; yy = y + 20 + H
            for i, q in enumerate(sh):
                k = H*q/100; yy -= k; self.box(px, yy, cw, max(k - 1.5, .5), cs[i])
                if k > 14 and cw > 30:
                    self.text(px, yy, cw, k - 1.5, f"{q:g}%", 11 if i == best else 10, self._on(cs[i]), i == best, "c", "m")
            self.text(px, y + H + 22, cw, 28, [(nm, dict(bold=True, size=9.5)), (s, dict(size=9, color="grey"))], align="c"); px += cw + 3

    def voices(self, rect, items):
        """Real quotes only, with permission to use them. items: 2-4 of (quote, who, what it tells us)."""
        self.forms.append("voices"); x, y, w, h = rect; n = len(items); rh = (h - 8*(n - 1))/n
        for i, (q, who, so) in enumerate(items):
            yy = y + i*(rh + 8); self.box(x, yy, w, rh, "soft"); self.icon("chat", x + 12, yy + rh/2 - 13, 26, "accent", "soft"); self.text(x + 50, yy, w*.62 - 56, rh, [(f"\u201c{q}\u201d", dict(italic=True, size=11)), (who, dict(size=9, color="grey"))], anchor="m")
            self.rule(x + w*.64, yy + 8, x + w*.64, yy + rh - 8, LINE, .75); self.text(x + w*.66, yy, w*.33 - 6, rh, so, 10, bold=True, anchor="m")

    def org(self, rect, top, teams):
        """Who decides and who does what. top: (role, what it decides). teams: 2-5 of (icon, role, name or team, [duties])."""
        self.forms.append("org"); x, y, w, h = rect; n = len(teams); tw = (w - 12*(n - 1))/n; mx = x + w/2; self.box(mx - 130, y, 260, 48, "dark"); self.text(mx - 122, y, 244, 48, [(top[0], dict(bold=True, size=12)), (top[1], dict(size=9.5))], color="FFFFFF", align="c", anchor="m")
        self.rule(mx, y + 48, mx, y + 62, "muted", 1.5); self.rule(x + tw/2, y + 62, x + w - tw/2, y + 62, "muted", 1.5)
        for i, (ic, role, who, dut) in enumerate(teams):
            px = x + i*(tw + 12); self.rule(px + tw/2, y + 62, px + tw/2, y + 74, "muted", 1.5); self.box(px, y + 74, tw, 44, "accent"); self.icon(ic, px + 10, y + 85, 22, "FFFFFF", "accent"); self.text(px + 40, y + 74, tw - 46, 44, [(role, dict(bold=True, size=11)), (who, dict(size=9))], color="FFFFFF", anchor="m")
            self.box(px, y + 118, tw, h - 118, "soft"); m = (h - 126)/len(dut)
            for k, t in enumerate(dut):
                self.box(px + 11, y + 122 + k*m + m/2 - 2, 4.5, 4.5, "accent", shape=S.OVAL); self.text(px + 23, y + 122 + k*m, tw - 31, m, t, 9.5, anchor="m")

    def scorecard(self, rect, rows):
        """Status at a glance. rows: [(measure, actual, target, status "good"/"watch"/"bad", trend "up"/"down"/"flat", comment)]."""
        self.forms.append("scorecard"); x, y, w, h = rect; X = [0, .24, .35, .46, .56, .65]; rh = (h - 20)/len(rows)
        for t, a in zip(("Measure", "Actual", "Target", "Status", "Trend", "What it means"), X):
            self.text(x + w*a + 8, y, w*.2, 14, t, 9, "accent", True)
        for i, (nm, a, t, st, tr, s) in enumerate(rows):
            yy = y + 20 + i*rh; m = yy + (rh - 3)/2; self.box(x, yy, w, rh - 3, "soft"); self.text(x + 8, yy, w*.24 - 10, rh - 3, nm, 10.5, bold=True, anchor="m"); self.text(x + w*.24 + 8, yy, w*.11 - 8, rh - 3, a, 12, "accent" if st == "bad" else "ink", True, anchor="m"); self.text(x + w*.35 + 8, yy, w*.11 - 8, rh - 3, t, 10.5, "grey", anchor="m")
            self.icon({"good": "check", "watch": "warning", "bad": "cross"}[st], x + w*.46 + 12, m - 9, 18, {"good": "muted", "watch": "gold", "bad": "accent"}[st], "soft"); self.icon({"up": "up", "down": "down", "flat": "arrow"}[tr], x + w*.56 + 12, m - 7, 14, "ink", "soft"); self.text(x + w*.65 + 8, yy, w*.35 - 14, rh - 3, s, 9.5, anchor="m")

    def issues(self, rect, question, branches):
        """Breaks a question into parts that can be tested. branches: 2-4 of (part, [(test, answer, "yes"/"no"/"open")])."""
        self.forms.append("issues"); self.boxes.append(rect); x, y, w, h = rect; n = len(branches); qw, bw = w*.18, w*.24; bx = x + w*.23; tx = x + w*.51; bh = (h - 10*(n - 1))/n; self.box(x, y + h/2 - 50, qw, 100, "dark"); self.text(x + 8, y + h/2 - 50, qw - 16, 100, question, 11.5, "FFFFFF", True, "c", "m"); sx = x + w*.205; self.rule(x + qw, y + h/2, sx, y + h/2, "muted", 1.5); self.rule(sx, y + bh/2, sx, y + h - bh/2, "muted", 1.5)
        for i, (nm, ts) in enumerate(branches):
            yy = y + i*(bh + 10); self.rule(sx, yy + bh/2, bx, yy + bh/2, "muted", 1.5); self.box(bx, yy + bh/2 - 24, bw, 48, "panel"); self.text(bx + 8, yy + bh/2 - 24, bw - 16, 48, nm, 11, bold=True, anchor="m"); m = bh/len(ts); vx = x + w*.49; self.rule(bx + bw, yy + bh/2, vx, yy + bh/2, "muted", 1); self.rule(vx, yy + m/2, vx, yy + bh - m/2, "muted", 1)
            for k, (t, a, st) in enumerate(ts):
                ty = yy + k*m; self.rule(vx, ty + m/2, tx - 2, ty + m/2, "muted", 1); self.box(tx, ty + 1.5, x + w - tx, m - 3, "soft"); self.icon({"yes": "check", "no": "cross", "open": "search"}[st], tx + 8, ty + m/2 - 8, 16, {"yes": "accent", "no": "muted", "open": "gold"}[st], "soft")
                self.text(tx + 32, ty, w*.2 - 6, m, t, 9.5, bold=True, anchor="m"); self.text(tx + 34 + w*.2, ty, x + w - tx - w*.2 - 40, m, a, 9.5, anchor="m")
