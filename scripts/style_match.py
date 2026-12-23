"""Reads the look of a reference deck, so that new slides belong to the same file.
Usage: python style_match.py reference.pptx     prints the look and the way the team writes.
Deck(template="reference.pptx") uses the same reading to build inside a copy of that file."""
import io
import re
import sys
import zipfile
from collections import Counter, defaultdict
from statistics import median
from pptx import Presentation

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
EMU = 12700


def open_deck(path):
    """Opens .pptx, and also .potx templates."""
    data = open(path, "rb").read(); src = zipfile.ZipFile(io.BytesIO(data)); ct = src.read("[Content_Types].xml")
    if b"presentationml.template.main" in ct:
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for n in src.namelist():
                z.writestr(n, ct.replace(b"presentationml.template.main", b"presentationml.presentation.main") if n == "[Content_Types].xml" else src.read(n))
        data = out.getvalue()
    return Presentation(io.BytesIO(data))


def _lum(c):
    v = [int(c[i:i+2], 16)/255 for i in (0, 2, 4)]
    v = [k/12.92 if k <= .03928 else ((k + .055)/1.055)**2.4 for k in v]
    return .2126*v[0] + .7152*v[1] + .0722*v[2]


def _sat(c):
    v = [int(c[i:i+2], 16) for i in (0, 2, 4)]
    return (max(v) - min(v))/255


def _mix(c, k, o="FFFFFF"):
    return "".join(f"{round(int(c[i:i+2], 16)*k + int(o[i:i+2], 16)*(1 - k)):02X}" for i in (0, 2, 4))


def _theme(master):
    from lxml import etree
    root = etree.fromstring(next(r.target_part.blob for r in master.part.rels.values() if r.reltype.endswith("/theme")))
    cols = {}
    for e in root.find(f".//{A}clrScheme"):
        k = e[0]; cols[e.tag.replace(A, "")] = (k.get("lastClr") or k.get("val")).upper()
    cm = master._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}clrMap")
    for a, b in cm.attrib.items():
        cols[a] = cols.get(b, "000000")
    f = lambda n: root.find(f".//{A}{n}/{A}latin").get("typeface")
    return cols, f("majorFont"), f("minorFont")


def _color(el, theme):
    """el: an element that directly holds solidFill."""
    s = el.find(A + "solidFill") if el is not None else None
    if s is None or not len(s):
        return None
    k = s[0]
    c = k.get("val", "").upper() if k.tag == A + "srgbClr" else theme.get(k.get("val"), None) if k.tag == A + "schemeClr" else None
    if c:
        m, o = k.find(A + "lumMod"), k.find(A + "lumOff")
        if m is not None:
            m = int(m.get("val"))/1e5; c = _mix(c, m, "000000") if o is None else _mix(c, m)
    return c


def _walk(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from _walk(s.shapes)
        else:
            yield s


def read_style(path, prs=None):
    prs = prs or open_deck(path); W, H = prs.slide_width, prs.slide_height; k = W/EMU/960; u = lambda v: v/EMU/k
    slides = list(prs.slides); body = slides[1:] if len(slides) > 2 else slides
    body = [s for s in body if len(list(_walk(s.shapes))) > 3] or body
    master = body[0].slide_layout.slide_master if body else prs.slide_masters[0]
    theme, major, minor = _theme(master); T = theme.get("tx1", "000000")
    fills, texts, fonts, sizes = Counter(), Counter(), Counter(), Counter(); rects = rounded = heads = caps = ruled = 0
    titles, kickers, sources, tops, seen = [], [], [], [], defaultdict(list); layouts = Counter(); by = {}; numbers = []; words = []; head_samples = []
    for n, sl in enumerate(body):
        layouts[sl.slide_layout.part.partname] += 1; by[sl.slide_layout.part.partname] = sl.slide_layout; items = []; lines = []; wc = 0
        for s in _walk(sl.shapes):
            if None in (s.left, s.top, s.width, s.height):
                continue
            g = tuple(u(v) for v in (s.left, s.top, s.width, s.height)); sp = getattr(s._element, "spPr", None)
            if sp is not None and s.shape_type in (1, 5, 17, 14):
                c = _color(sp, theme)
                if c and g[2]*g[3] > 60:
                    fills[c] += g[2]*g[3]
                ge = sp.find(A + "prstGeom")
                if c and ge is not None and g[2] > 60 and g[3] > 24 and ge.get("prst") in ("rect", "roundRect"):
                    rects += 1; rounded += ge.get("prst") == "roundRect"
                if g[3] < 3 and g[2] > 60:
                    lines.append(g)
            t = s.text_frame.text.strip() if s.has_text_frame else ""; f = {}
            if t:
                wc += len(t.split())
                for r in (r for p in s.text_frame.paragraphs for r in p.runs if r.text.strip()):
                    rp = r._r.find(A + "rPr"); c = _color(rp, theme); la = rp.find(A + "latin") if rp is not None else None
                    one = dict(size=r.font.size.pt/k if r.font.size else None, bold=r.font.bold, color=c, font=la.get("typeface") if la is not None and not la.get("typeface").startswith("+") else None)
                    f = f or one; texts[c or T] += len(r.text)
                    if one["font"]:
                        fonts[one["font"]] += len(r.text)
                    if one["size"]:
                        sizes[round(one["size"], 1)] += len(r.text)
            if getattr(s, "has_table", False) and s.has_table:
                for tc in s._element.iter(A + "tc"):
                    c = _color(tc.find(A + "tcPr"), theme)
                    if c:
                        fills[c] += g[2]*g[3]/max(1, len(list(s._element.iter(A + "tc"))))
                    wc += len(" ".join(x.text or "" for x in tc.iter(A + "t")).split())
            pt = s.placeholder_format.type if s.is_placeholder else None
            items.append((s, g, t, f, pt))
            if s in list(sl.shapes) or any(s._element is x._element for x in sl.shapes):
                num = bool(re.fullmatch(r"\D{0,6}\d{1,3}(\s*(/|of)\s*\d+)?", t)) if t else False
                if not s.is_placeholder and s.shape_type in (1, 5, 13, 17, 9):
                    seen[(s.shape_type, *[round(v/3) for v in g], "" if num else t)].append((n, s, num))
        words.append(wc)
        ti = next((i for i in items if i[4] in (1, 3) and i[2]), None)
        if ti is None:
            top = [i for i in items if i[2] and i[1][1] < 540*.22 and (i[3].get("size") or 0) >= 15]
            ti = max(top, key=lambda i: i[3]["size"]*1000 + len(i[2]), default=None)
        if ti:
            titles.append(ti); above = [i for i in items if i[2] and i is not ti and i[1][1] < ti[1][1] and i[1][3] < 34 and i[1][1] < 60 and i[1][0] < ti[1][0] + 60]
            if above:
                kickers.append(above[0])
        for i in items:
            if re.match(r"(?i)(source|note)s?\b", i[2]) and i[1][1] > 380:
                sources.append(i)
            if i[4] == 13:
                numbers.append(i)
            z = i[3].get("size") or 0
            if i[2] and i[3].get("bold") and 9 <= z <= 15 and len(i[2]) < 60 and i[1][2] > 120 and i is not ti and (not ti or i[1][1] > ti[1][1] + 20) and i[1][1] < 430:
                near = any(-2 <= l[1] - (i[1][1] + i[1][3]) < 8 and abs(l[0] - i[1][0]) < 8 for l in lines)
                if near or (i[2].upper() == i[2] and re.search("[A-Z]{3}", i[2])):
                    heads += 1; caps += i[2].upper() == i[2]; ruled += near; head_samples.append(i[2])
    med = lambda L: tuple(median(v[1][j] for v in L) for j in range(4)) if L else None
    top = lambda L, key: Counter(i[3].get(key) for i in L).most_common(1)[0][0] if L else None
    need = max(2, len(body)*.6); copy = [v[0] for v in seen.values() if len({a for a, _, _ in v}) >= need] if len(body) > 1 else []
    copy = [c for c in copy if not (titles and any(c[1]._element is t[0]._element for t in titles)) and not (kickers and any(c[1]._element is t[0]._element for t in kickers))]
    copy = [c for c in copy if u(c[1].top) < 95 or u(c[1].top) > H/EMU/k - 75 or u(c[1].width) < 14]
    # colours by role
    tot = sum(fills.values()) or 1; chrom = Counter()
    for c, v in fills.items():
        if _sat(c) > .12:
            chrom[c] += v
    for c, v in texts.items():
        if _sat(c) > .2:
            chrom[c] += v*25
    for a in ("accent1", "accent2", "dk2"):
        if _sat(theme.get(a, "000000")) > .12:
            chrom[theme[a]] += 1
    strong = [c for c, _ in chrom.most_common() if 1.05/(_lum(c) + .05) >= 4]
    accent = next((c for c in strong if _lum(c) > .02), strong[0] if strong else "1F5FA8")
    dark = min([c for c in strong[:4]] + [_mix(accent, .65, "000000")], key=_lum) if strong else _mix(accent, .6, "000000")
    if abs(_lum(dark) - _lum(accent)) < .012:
        big = sorted(strong[:3], key=_lum); dark = big[0]; accent = big[-1] if big[-1] != dark else accent
    bright = [c for c, _ in chrom.most_common() if _sat(c) > .35 and 1.05/(_lum(c) + .05) < 4 and _lum(c) < .75]
    light = sorted([(v, c) for c, v in fills.items() if .72 < _lum(c) < .985 and c != "FFFFFF"], reverse=True)[:3]
    tints = sorted((c for _, c in light), key=_lum)
    greys = [c for c, _ in (fills + texts).most_common() if _sat(c) < .2 and .1 < _lum(c) < .3]
    pal = dict(dark=dark, accent=accent, muted=greys[0] if greys else _mix(dark, .5, "9A9A9A"), panel=tints[0] if tints else _mix(accent, .15),
               soft=tints[-1] if len(tints) > 1 else _mix(tints[0], .5) if tints else _mix(accent, .06), gold=bright[0] if bright else _mix(accent, .4))
    tx = [c for c, _ in texts.most_common() if _lum(c) < .06]; pal["ink"] = tx[0] if tx else "1A1A1A"
    font = fonts.most_common(1)[0][0] if fonts else minor
    lay = by[layouts.most_common(1)[0][0]] if layouts else next((l for l in prs.slide_layouts if any(p.placeholder_format.type in (1, 3) for p in l.placeholders)), prs.slide_layouts[0])
    if titles and layouts:
        cnt = Counter(t[0].part.slide.slide_layout.part.partname for t in titles if t[4] in (1, 3)); lay = by[cnt.most_common(1)[0][0]] if cnt else lay
    lt = next((p for p in lay.placeholders if p.placeholder_format.type in (1, 3)), None)
    title = med(titles) or (tuple(u(v) for v in (lt.left, lt.top, lt.width, lt.height)) if lt is not None else (28, 33, 904, 52))
    bg = None
    for o in [*(body[:1]), lay, master]:
        e = o._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}bgPr"); bg = bg or (_color(e, theme) if e is not None else None)
    return dict(k=k, h=H/EMU/k, palette=pal, font=font, theme_font=not fonts, layout=lay, title=title, title_fmt={q: top(titles, q) for q in ("size", "bold", "color", "font")},
                title_is_placeholder=bool(titles) and titles[0][4] in (1, 3), kicker=med(kickers), kicker_fmt={q: top(kickers, q) for q in ("size", "bold", "color", "font")},
                title_el=titles[0][0]._element if titles else None, kicker_el=kickers[0][0]._element if kickers else None, source=med(sources), source_size=top(sources, "size"), number=numbers[0][0] if numbers else None, copy=copy,
                rounded=rects > 4 and rounded/rects > .5, caps=heads > 2 and caps/heads > .5, ruled=heads > 2 and ruled/heads > .5, dark_background=bool(bg) and _lum(bg) < .2,
                samples=dict(titles=[t[2] for t in titles], kickers=[t[2] for t in kickers][:6], headings=list(dict.fromkeys(head_samples))[:10], sources=[t[2] for t in sources][:4], words=median(words) if words else 0))


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    s = read_style(sys.argv[1]); q = s["samples"]
    print("LOOK\nColours:", s["palette"], "\nFont:", s["font"], "| title size:", s["title_fmt"]["size"], "| layout used:", s["layout"].name)
    print("Rounded boxes:", s["rounded"], "| headings in capitals:", s["caps"], "| line under headings:", s["ruled"], "| repeated elements copied:", len(s["copy"]))
    if s["dark_background"]:
        print("WARNING: dark background. The library draws for light backgrounds; tell the user.")
    print(f"Typical slide: {q['words']:.0f} words\n\nHOW THEY WRITE\nTitles:")
    print("\n".join(" - " + t.replace("\n", " ") for t in q["titles"][:15]))
    for n in ("kickers", "headings", "sources"):
        print(n.capitalize() + ":", " || ".join(t.replace("\n", " ")[:90] for t in q[n]))
