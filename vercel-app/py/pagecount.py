"""Estimates how many pages Word will make of a formatted paper, without Word.

The papers come out of ijarcce_format.py in a very regular layout (one column, Times New Roman, a few
paragraph styles), so the page count can be worked out by laying the document out the way Word does:
real character widths -> lines -> paragraph heights -> pages, with the keep-with-next and widow/orphan
rules.  It reads only the .docx (XML) and a table of Times New Roman character widths, so it runs anywhere
Python runs, including the browser.

    estimate(docx_bytes) -> {"pages": n, "unsure": [...], "paragraphs": [(text, page, y), ...]}
"""
import io
import json
import math
import re
import zipfile
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

TW = 1 / 20.0                    # twips -> points
EMU = 1 / 12700.0                # EMU -> points

_METRICS = None


def metrics():
    global _METRICS
    if _METRICS is None:
        p = Path(__file__).with_name("tnr_metrics.json")
        if not p.exists():
            p = Path(__file__).resolve().parent.parent / "vercel-app" / "py" / "tnr_metrics.json"
        _METRICS = json.loads(p.read_text(encoding="utf-8"))
    return _METRICS


def q(tag, ns=W):
    return "{%s}%s" % (ns, tag)


def val(el, default=None):
    return el.get(q("val")) if el is not None else default


def on(el):
    """A true/false property element: present and not switched off."""
    if el is None:
        return False
    return val(el, "true") not in ("0", "false", "off")


# --------------------------------------------------------------------------------------- tuning
LINE_FACTOR = 1.15               # Times New Roman: one line of single spacing = 1.15 x the font size
SMALLCAPS_SCALE = 0.8
JUSTIFY_SLACK = 0.0159           # a justified line may run over by this fraction of its width: Word squeezes it in (measured in Word)
INLINE_PICTURE_EXTRA = 0.0       # points added below an inline picture (calibrated)
TABLE_BORDER = 0.5               # points per horizontal cell border
TABLE_ROW_EXTRA = 0.0            # calibrated
BOTTOM_EXTRA = 54.3              # the footer pushes the bottom of the text up (measured in Word); see BOTTOM_BY_JOURNAL
# Each journal's footer is a different height, so the lowest line that fits differs.  Measured against Word.
BOTTOM_BY_JOURNAL = {"IJARCCE": 54.3, "IARJSET": 54.3, "IJIREEICE": 51.0, "IMRJR": 35.32}
HEADER_PUSH_WITH_DOI = {"IJARCCE": 52.57, "IARJSET": 53.44, "IJIREEICE": 50.85, "IMRJR": 35.32}   # how far the header pushes the text down when it has a DOI line


def Layout_border(el):
    """Width in points of a border element, 0 when there is none."""
    if el is None or el.get(q("val")) in (None, "none", "nil"):
        return 0.0
    sz = el.get(q("sz"))
    return (int(sz) / 8.0) if sz else 0.5


class Style:
    def __init__(self):
        self.p = {}              # paragraph properties (spacing, ind, jc, keepNext ...)
        self.r = {}              # run properties (sz, b, i, caps, smallCaps)


def _read_ppr(ppr, into):
    if ppr is None:
        return
    for key in ("keepNext", "keepLines", "pageBreakBefore", "widowControl"):
        e = ppr.find(q(key))
        if e is not None:
            into[key] = on(e)
    sp = ppr.find(q("spacing"))
    if sp is not None:
        for a in ("before", "after", "line", "lineRule", "beforeAutospacing", "afterAutospacing"):
            if sp.get(q(a)) is not None:
                into["sp_" + a] = sp.get(q(a))
    ind = ppr.find(q("ind"))
    if ind is not None:
        for a in ("left", "right", "firstLine", "hanging", "start", "end"):
            if ind.get(q(a)) is not None:
                into["ind_" + a] = int(float(ind.get(q(a))))
    jc = ppr.find(q("jc"))
    if jc is not None:
        into["jc"] = val(jc)
    npr = ppr.find(q("numPr"))
    if npr is not None:
        nid, nl = npr.find(q("numId")), npr.find(q("ilvl"))
        if nid is not None:
            into["numId"] = nid.get(q("val"))
        if nl is not None:
            into["ilvl"] = nl.get(q("val"))
    tabs = ppr.find(q("tabs"))
    if tabs is not None:
        into["tabs"] = [(val(t) if False else t.get(q("val")), int(t.get(q("pos")))) for t in tabs.findall(q("tab"))]


def _read_rpr(rpr, into):
    if rpr is None:
        return
    sz = rpr.find(q("sz"))
    if sz is not None:
        into["sz"] = int(sz.get(q("val"))) / 2.0
    for key, tag in (("b", "b"), ("i", "i"), ("caps", "caps"), ("smallCaps", "smallCaps"), ("vanish", "vanish")):
        e = rpr.find(q(tag))
        if e is not None:
            into[key] = on(e)
    va = rpr.find(q("vertAlign"))
    if va is not None:
        into["vertAlign"] = val(va)
    col = rpr.find(q("color"))
    if col is not None and col.get(q("val")):
        into["color"] = col.get(q("val"))
    ul = rpr.find(q("u"))
    if ul is not None:
        into["u"] = val(ul, "single") not in ("none",)
    wsc = rpr.find(q("w"))
    if wsc is not None and wsc.get(q("val")):
        into["scale"] = float(wsc.get(q("val"))) / 100.0            # character width scaling, percent
    csp = rpr.find(q("spacing"))
    if csp is not None and csp.get(q("val")):
        into["cspace"] = float(csp.get(q("val"))) * TW              # extra space after every character, points


def _roman(n):
    out = ""
    for v, r in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= v:
            out += r
            n -= v
    return out


def _count_text(n, fmt):
    if fmt in ("lowerLetter", "upperLetter"):
        t = chr(97 + (n - 1) % 26) * (1 + (n - 1) // 26)
        return t.upper() if fmt == "upperLetter" else t
    if fmt in ("lowerRoman", "upperRoman"):
        return _roman(n).lower() if fmt == "lowerRoman" else _roman(n)
    if fmt == "decimalZero":
        return "%02d" % n
    return str(n)


class Numbering:
    """The lists of the document: which marker (bullet or number) every list paragraph gets, and the indent that goes with it."""

    def __init__(self, xml):
        root = etree.fromstring(xml)
        self.abstract, self.num = {}, {}
        for an in root.findall(q("abstractNum")):
            lv = {}
            for l_ in an.findall(q("lvl")):
                pp = {}
                _read_ppr(l_.find(q("pPr")), pp)
                st, nf, lt, sf = l_.find(q("start")), l_.find(q("numFmt")), l_.find(q("lvlText")), l_.find(q("suff"))
                lv[int(l_.get(q("ilvl"), "0"))] = {
                    "start": int(st.get(q("val"))) if st is not None else 1,
                    "fmt": nf.get(q("val")) if nf is not None else "decimal",
                    "text": (lt.get(q("val")) or "") if lt is not None else "",
                    "suff": sf.get(q("val")) if sf is not None else "tab",
                    "ind_left": pp.get("ind_left", pp.get("ind_start")), "ind_hanging": pp.get("ind_hanging"), "ind_firstLine": pp.get("ind_firstLine"),
                }
            self.abstract[an.get(q("abstractNumId"))] = lv
        for n in root.findall(q("num")):
            aid = n.find(q("abstractNumId"))
            over = {}
            for o in n.findall(q("lvlOverride")):
                so = o.find(q("startOverride"))
                over[int(o.get(q("ilvl"), "0"))] = int(so.get(q("val"))) if so is not None else None
            self.num[n.get(q("numId"))] = (aid.get(q("val")) if aid is not None else None, over)

    def markers(self, body, styles):
        """{paragraph element: (marker text, level)} for every list paragraph, numbered in document order."""
        out, counters = {}, {}
        for p in body.iter(q("p")):
            ppr = p.find(q("pPr"))
            pp = dict(styles.resolve(val(p.find(q("pPr") + "/" + q("pStyle")))).p)
            _read_ppr(ppr, pp)
            nid = pp.get("numId")
            if not nid or nid == "0" or nid not in self.num:
                continue
            aid, over = self.num[nid]
            ilvl = int(pp.get("ilvl", "0") or 0)
            lv = self.abstract.get(aid, {}).get(ilvl)
            if lv is None:
                continue
            for k in [k for k in counters if k[0] == nid and k[1] > ilvl]:
                del counters[k]
            key = (nid, ilvl)
            counters[key] = counters[key] + 1 if key in counters else (over[ilvl] if over.get(ilvl) is not None else lv["start"])
            if lv["fmt"] == "none":
                text = ""
            elif lv["fmt"] == "bullet":
                t = lv["text"]
                text = "\u2022" if (not t or 0xE000 <= ord(t[0]) <= 0xF8FF) else t
            else:
                text = lv["text"]
                for k in range(1, 10):
                    if "%%%d" % k in text:
                        lk = self.abstract.get(aid, {}).get(k - 1, lv)
                        text = text.replace("%%%d" % k, _count_text(counters.get((nid, k - 1), lk["start"]), lk["fmt"]))
            out[p] = (text, lv)
        return out


class Styles:
    def __init__(self, xml):
        root = etree.fromstring(xml)
        self.by_id = {}
        self.default_para = None
        dd = root.find(q("docDefaults"))
        self.dp, self.dr = {}, {}
        if dd is not None:
            _read_ppr(dd.find(q("pPrDefault") + "/" + q("pPr")), self.dp)
            _read_rpr(dd.find(q("rPrDefault") + "/" + q("rPr")), self.dr)
        for s in root.findall(q("style")):
            sid = s.get(q("styleId"))
            node = {"based": val(s.find(q("basedOn"))), "p": {}, "r": {}, "type": s.get(q("type")), "tb": None}
            tb = s.find(q("tblPr") + "/" + q("tblBorders"))
            if tb is not None:
                node["tb"] = {k: Layout_border(tb.find(q(k))) for k in ("top", "bottom", "insideH")}
                node["tball"] = {k: (Layout_border(tb.find(q(k))), (tb.find(q(k)).get(q("color")) if tb.find(q(k)) is not None else None))
                                 for k in ("top", "bottom", "left", "right", "insideH", "insideV")}
            _read_ppr(s.find(q("pPr")), node["p"])
            _read_rpr(s.find(q("rPr")), node["r"])
            self.by_id[sid] = node
            if s.get(q("default")) == "1" and s.get(q("type")) == "paragraph":
                self.default_para = sid
        self._cache = {}

    def table_border_set(self, sid):
        """{side: (width pt, colour)} of a table style (following basedOn); empty when the style has none."""
        seen = set()
        while sid and sid in self.by_id and sid not in seen:
            seen.add(sid)
            tb = self.by_id[sid].get("tball")
            if tb:
                return tb
            sid = self.by_id[sid]["based"]
        return {}

    def table_borders(self, sid):
        """(bottom, insideH) border widths in points of a table style (following basedOn)."""
        seen = set()
        while sid and sid in self.by_id and sid not in seen:
            seen.add(sid)
            tb = self.by_id[sid].get("tb")
            if tb:
                return tb.get("bottom", 0.0), tb.get("insideH", 0.0)
            sid = self.by_id[sid]["based"]
        return 0.0, 0.0

    def resolve(self, sid):
        sid = sid or self.default_para
        if sid in self._cache:
            return self._cache[sid]
        chain, cur, seen = [], sid, set()
        while cur and cur in self.by_id and cur not in seen:
            seen.add(cur)
            chain.append(self.by_id[cur])
            cur = self.by_id[cur]["based"]
        st = Style()
        st.p = dict(self.dp)
        st.r = dict(self.dr)
        for node in reversed(chain):
            st.p.update(node["p"])
            st.r.update(node["r"])
        self._cache[sid] = st
        return st


# --------------------------------------------------------------------------------------- measuring
def char_w(ch, bold, italic, size, small_caps_lower=False):
    m = metrics()["bi" if bold and italic else "b" if bold else "i" if italic else "r"]
    c = ch.upper() if small_caps_lower else ch
    w = m.get(c)
    if w is None:
        w = m["_"] if ord(ch) < 0x2E80 else 1000.0           # East Asian characters are full width
    return w * size / 1000.0 * (SMALLCAPS_SCALE if small_caps_lower else 1.0)


def line_height(size):
    return size * LINE_FACTOR


class Atom:
    """One breakable piece of a line: a word (with its trailing space) or a picture."""
    __slots__ = ("w", "space", "h", "size", "pic", "tab", "pieces", "rid", "math")

    def __init__(self, w, space, size, h=0.0, pic=False, tab=False, pieces=None, rid=None, math=None):
        self.w, self.space, self.size, self.h, self.pic, self.tab = w, space, size, h, pic, tab
        self.pieces = pieces or []        # [text, bold, italic, size, raise, colour, underline, small caps]
        self.rid = rid                    # picture: the relationship id of its image
        self.math = math                  # a formula: its text


class Para:
    def __init__(self, el, style, runs_atoms, text):
        self.el, self.style, self.atoms, self.text = el, style, runs_atoms, text
        self.lines = []          # heights of each line, in points
        self.before = self.after = 0.0


def _math_chars(text):
    """Word writes variables as 'mathematical italic' characters: turn them back into ordinary letters + italic."""
    out = []
    for ch in text:
        c = ord(ch)
        if 0x1D434 <= c <= 0x1D467:
            k = c - 0x1D434
            out.append((chr(65 + k) if k < 26 else chr(97 + k - 26), True, False))
        elif ch == "\u210e":
            out.append(("h", True, False))
        elif 0x1D400 <= c <= 0x1D433:
            k = c - 0x1D400
            out.append((chr(65 + k) if k < 26 else chr(97 + k - 26), False, True))
        elif 0x1D7CE <= c <= 0x1D7FF:
            out.append((str((c - 0x1D7CE) % 10), False, c < 0x1D7D8 and False))
        else:
            out.append((ch, ch.isalpha() and ord(ch) < 0x3000, False))
    return out


def omml_box(node, size):
    """Layout of an equation: {"w", "asc", "desc", "items": [(dx, dy, text, italic, bold, size)], "bars": [(x1, y1, x2, y2)]}
    with dy measured down from the baseline."""
    items, bars = [], []
    x = 0.0
    asc, desc = 0.78 * size, 0.22 * size

    def child_box(el, sz):
        return omml_box(el, sz)

    def place(box, dx, dy):
        for (ix, iy, t, it, bd, sz) in box["items"]:
            items.append((ix + dx, iy + dy, t, it, bd, sz))
        for bar in box["bars"]:
            bars.append((bar[0] + dx, bar[1] + dy, bar[2] + dx, bar[3] + dy) + tuple(bar[4:]))

    def text_box(text, sz, force_italic=None):
        pos, ww = [], 0.0
        for (ch, it, bd) in _math_chars(text):
            it = it if force_italic is None else force_italic
            cw = char_w(ch, bd, it, sz)
            pos.append((ww, ch, it, bd))
            ww += cw
        return pos, ww

    tag_of = lambda e: etree.QName(e).localname if isinstance(e.tag, str) else ""  # noqa: E731
    for el in node:
        t = tag_of(el)
        if t == "r":
            sty = el.find(q("rPr", M) + "/" + q("sty", M))
            plain = sty is not None and sty.get(q("val", M)) == "p"
            txt = "".join(x_.text or "" for x_ in el.iter(q("t", M)))
            pos, ww = text_box(txt, size, False if plain else None)
            for (px, ch, it, bd) in pos:
                items.append((x + px, 0.0, ch, it, bd, size))
            x += ww
        elif t == "f":
            n = el.find(q("num", M))
            d = el.find(q("den", M))
            sz = size * 0.92
            bn = child_box(n, sz) if n is not None else {"w": 0, "asc": 0, "desc": 0, "items": [], "bars": []}
            bd = child_box(d, sz) if d is not None else {"w": 0, "asc": 0, "desc": 0, "items": [], "bars": []}
            fw = max(bn["w"], bd["w"]) + 3.0
            axis = 0.26 * size
            place(bn, x + (fw - bn["w"]) / 2, -(axis + 1.2 + bn["desc"]))
            place(bd, x + (fw - bd["w"]) / 2, -axis + 1.2 + bd["asc"])
            bars.append((x + 0.5, -axis, x + fw - 0.5, -axis, 0.5))
            asc = max(asc, axis + 1.2 + bn["desc"] + bn["asc"])
            desc = max(desc, -axis + 1.2 + bd["asc"] + bd["desc"])
            x += fw
        elif t in ("sSup", "sSub", "sSubSup"):
            base = el.find(q("e", M))
            bb = child_box(base, size) if base is not None else {"w": 0, "asc": 0, "desc": 0, "items": [], "bars": []}
            place(bb, x, 0.0)
            sz = size * 0.7
            w2 = 0.0
            sup = el.find(q("sup", M))
            sub = el.find(q("sub", M))
            if sup is not None:
                bs = child_box(sup, sz)
                place(bs, x + bb["w"], -0.42 * size)
                asc = max(asc, 0.42 * size + bs["asc"])
                w2 = max(w2, bs["w"])
            if sub is not None:
                bs = child_box(sub, sz)
                place(bs, x + bb["w"], 0.2 * size)
                desc = max(desc, 0.2 * size + bs["desc"])
                w2 = max(w2, bs["w"])
            asc, desc = max(asc, bb["asc"]), max(desc, bb["desc"])
            x += bb["w"] + w2
        elif t == "d":
            pr = el.find(q("dPr", M))
            beg, end = "(", ")"
            if pr is not None:
                b_ = pr.find(q("begChr", M))
                e_ = pr.find(q("endChr", M))
                beg = b_.get(q("val", M)) if b_ is not None and b_.get(q("val", M)) is not None else beg
                end = e_.get(q("val", M)) if e_ is not None and e_.get(q("val", M)) is not None else end
            inner = [child_box(e_, size) for e_ in el.findall(q("e", M))]
            items.append((x, 0.0, beg, False, False, size))
            x += char_w(beg, False, False, size) if beg else 0.0
            for k, bx in enumerate(inner):
                place(bx, x, 0.0)
                x += bx["w"] + (char_w(",", False, False, size) if k < len(inner) - 1 else 0.0)
                asc, desc = max(asc, bx["asc"]), max(desc, bx["desc"])
                if k < len(inner) - 1:
                    items.append((x - char_w(",", False, False, size), 0.0, ",", False, False, size))
            items.append((x, 0.0, end, False, False, size))
            x += char_w(end, False, False, size) if end else 0.0
        elif t == "rad":
            e_ = el.find(q("e", M))
            bx = child_box(e_, size) if e_ is not None else {"w": 0, "asc": 0, "desc": 0, "items": [], "bars": []}
            items.append((x, 0.0, "\u221a", False, False, size))
            x += char_w("\u221a", False, False, size)
            place(bx, x, 0.0)
            bars.append((x, -bx["asc"] - 1.0, x + bx["w"], -bx["asc"] - 1.0, 0.5))
            x += bx["w"]
            asc, desc = max(asc, bx["asc"] + 2.0), max(desc, bx["desc"])
        elif t == "nary":
            pr = el.find(q("naryPr", M))
            chr_ = pr.find(q("chr", M)) if pr is not None else None
            ch = chr_.get(q("val", M)) if chr_ is not None and chr_.get(q("val", M)) else "\u222b"
            big = size * 1.4
            items.append((x, 0.1 * size, ch, False, False, big))
            cw = char_w(ch, False, False, big)
            sup = el.find(q("sup", M))
            sub = el.find(q("sub", M))
            w2 = 0.0
            if sup is not None:
                bs = child_box(sup, size * 0.7)
                place(bs, x + cw, -0.7 * size)
                asc = max(asc, 0.7 * size + bs["asc"])
                w2 = max(w2, bs["w"])
            if sub is not None:
                bs = child_box(sub, size * 0.7)
                place(bs, x + cw, 0.5 * size)
                desc = max(desc, 0.5 * size + bs["desc"])
                w2 = max(w2, bs["w"])
            x += cw + w2
            e_ = el.find(q("e", M))
            if e_ is not None:
                bx = child_box(e_, size)
                place(bx, x, 0.0)
                x += bx["w"]
        elif t in ("e", "num", "den", "sub", "sup", "oMath", "oMathPara", "lim", "fName", "func", "box", "borderBox", "groupChr", "bar", "acc", "eqArr", "m", "limLow", "limUpp"):
            bx = child_box(el, size)
            place(bx, x, 0.0)
            x += bx["w"]
            asc, desc = max(asc, bx["asc"]), max(desc, bx["desc"])
        # property elements (…Pr) and anything else add nothing
    return {"w": x, "asc": asc, "desc": desc, "items": items, "bars": bars}


def split_atom(a, width):
    """A word wider than a whole line is broken where the line ends: (what fits, the rest)."""
    head, tail, used, cut = [], [], 0.0, False
    for pc in a.pieces:
        text, bold, ital, size, rse, colour, ul, sc = pc
        k = 0
        if not cut:
            for ch in text:
                cw = char_w(ch, bold, ital, size, small_caps_lower=sc)
                if used + cw > width and (head or k):
                    break
                used += cw
                k += 1
            if k < len(text):
                cut = True
        if k:
            head.append([text[:k]] + list(pc[1:]))
        if k < len(text) or cut:
            tail.append([text[k:]] + list(pc[1:]))
    if not tail:
        return a, Atom(0.0, a.space, a.size)
    hw = sum(char_w(c, p[1], p[2], p[3], small_caps_lower=p[7]) for p in head for c in p[0])
    tw = sum(char_w(c, p[1], p[2], p[3], small_caps_lower=p[7]) for p in tail for c in p[0])
    return Atom(hw, 0.0, a.size, pieces=head), Atom(tw, a.space, a.size, pieces=tail)


class Layout:
    def __init__(self, docx_bytes):
        z = zipfile.ZipFile(io.BytesIO(docx_bytes))
        self.doc = etree.fromstring(z.read("word/document.xml"))
        self.styles = Styles(z.read("word/styles.xml"))
        self.body = self.doc.find(q("body"))
        self.markers = {}
        try:
            self.markers = Numbering(z.read("word/numbering.xml")).markers(self.body, self.styles)
        except (KeyError, ValueError):
            pass
        self.rels = {}
        try:
            for rel in etree.fromstring(z.read("word/_rels/document.xml.rels")):
                self.rels[rel.get("Id")] = rel.get("Target")
        except KeyError:
            pass
        self.place = []                      # where every line and table row ended up (for drawing)
        self.unsure = []
        self.line_info = []        # (text, number of lines, height of one line), top-level paragraphs only (for tests)
        sect = self.body.find(q("sectPr"))
        pg = sect.find(q("pgSz"))
        mar = sect.find(q("pgMar"))
        self.page_w = int(pg.get(q("w"))) * TW
        self.page_h = int(pg.get(q("h"))) * TW
        self.m_top = int(mar.get(q("top"))) * TW
        self.m_bottom = int(mar.get(q("bottom"))) * TW
        self.m_left = int(mar.get(q("left"))) * TW
        self.m_right = int(mar.get(q("right"))) * TW
        cols = sect.find(q("cols"))
        self.cols = int(cols.get(q("num"), "1")) if cols is not None else 1
        if self.cols > 1:
            self.unsure.append("The document has %d columns; the page count is a rough guess." % self.cols)
        self.text_w = self.page_w - self.m_left - self.m_right
        extra = BOTTOM_EXTRA
        jname = self.journal_of(z)
        if jname in BOTTOM_BY_JOURNAL:
            extra = BOTTOM_BY_JOURNAL[jname]
        else:
            self.unsure.append("The header and footer do not match a known journal; the bottom of the page is a guess.")
        self.journal = jname
        # things that float on the page push text around in ways this estimate cannot follow
        n_anchor = len(self.doc.findall(".//" + q("anchor", WP)))
        n_box = len(self.doc.findall(".//" + q("txbxContent")))
        n_pict = len(self.doc.findall(".//" + q("pict"))) + len(self.doc.findall(".//" + q("object")))
        n_frame = len(self.doc.findall(".//" + q("framePr")))
        if n_anchor or n_box or n_pict or n_frame:
            self.unsure.append("The paper has floating pictures, text boxes or frames (%d); text may wrap around them, so the page count may be off." % (n_anchor + n_box + n_pict + n_frame))
        self.top_shift = self.header_push(z, int(mar.get(q("header"), "720")) * TW)
        # The text ends at a fixed height above the footer, whether or not the header is shorter ("Without DOI" has no DOI line):
        # BOTTOM_BY_JOURNAL was measured with the DOI line, so the room is counted from where the text would start then.
        ref = HEADER_PUSH_WITH_DOI.get(jname, self.top_shift)
        self.page_text_h = self.page_h - self.m_bottom - extra + ref - self.m_top - self.top_shift

    def header_push(self, z, header_dist):
        """How far below the top margin the text really starts: the header (its distance from the page edge plus its
        height) is taller than the margin.  Measured from the header's own paragraphs."""
        name = next((n for n in z.namelist() if re.match(r"word/(ijarcce_header|header\d*)\.xml$", n)), None)
        if not name:
            return 0.0
        try:
            root = etree.fromstring(z.read(name))
            h = 0.0
            for el in root:
                if el.tag == q("p"):
                    para = self.lay_para(el, self.text_w)
                    h += para.before + sum(para.lines) + para.after
                elif el.tag == q("tbl"):
                    h += sum(r["h"] for r in self.lay_table(el)["rows"])
            return max(0.0, header_dist + h - self.m_top)
        except Exception:
            return 0.0

    @staticmethod
    def journal_of(z):
        """Which journal's header/footer the paper carries (read from the header text)."""
        for name in z.namelist():
            if re.match(r"word/(header|footer)\d*\.xml$|word/ijarcce_(header|footer)\.xml$", name):
                txt = re.sub(r"<[^>]+>", "", z.read(name).decode("utf8", "ignore")).upper()
                for j in ("IJIREEICE", "IARJSET", "IMRJR", "IJARCCE"):
                    if j in txt:
                        return j
        return None

    # ---- a paragraph's atoms (words, pictures) with their widths
    def para_atoms(self, p, style):
        atoms = []
        text_parts = []
        base_r = style.r

        def run_props(r):
            rp = dict(base_r)
            rst = r.find(q("rPr") + "/" + q("rStyle"))
            if rst is not None and val(rst) in self.styles.by_id:
                rp.update(self.styles.by_id[val(rst)]["r"])
            _read_rpr(r.find(q("rPr")), rp)
            return rp

        cur = {"w": 0.0, "n": 0, "size": 0.0, "pieces": []}
        style_now = {"v": None}

        def add_piece(text, key):
            pcs = cur["pieces"]
            if pcs and pcs[-1][1:] == list(key):
                pcs[-1][0] += text
            else:
                pcs.append([text] + list(key))

        def flush(space_w, size):
            if cur["n"]:
                atoms.append(Atom(cur["w"], space_w, cur["size"] or size, tab=False, pieces=cur["pieces"]))
            cur["w"], cur["n"], cur["size"], cur["pieces"] = 0.0, 0, 0.0, []

        for r in p.iter(q("r"), q("oMath", M)):
            if r.tag == q("oMath", M):                       # a formula sits where it is written, between the runs around it
                if self._in_textbox(r, p):
                    continue
                flush(0.0, 10.0)
                box = omml_box(r, 10.0)
                nfrac = len(r.findall(".//" + q("f", M)))
                nbig = nfrac + len(r.findall(".//" + q("nary", M)))
                nss = len(r.findall(".//" + q("sSubSup", M)))
                box["flat"] = nbig == 0                      # no fractions or sums: 14.2 pt tall, the baseline 11.9 pt down (measured in Word)
                if nbig == 0 and nss:                        # a letter with both a sub- and a superscript: 24.5 pt tall, baseline 16.3 pt down
                    box["base"] = 16.3
                eh = (24.5 if nss else 14.2) if nbig == 0 else min(16.0 + 3.0 * nfrac + (3.0 if nfrac == 0 else 0.0), 40.0)   # taller with every fraction
                atoms.append(Atom(box["w"], 0.0, 10.0, h=eh, pic=True, math=box))
                continue
            if self._in_textbox(r, p):
                continue
            rp = run_props(r)
            if rp.get("vanish"):
                continue
            size = rp.get("sz", 12.0)
            if rp.get("vertAlign") in ("superscript", "subscript"):
                size = size * 0.65
            bold, ital = rp.get("b", False), rp.get("i", False)
            caps, sc = rp.get("caps", False), rp.get("smallCaps", False)
            scale, cspace = rp.get("scale", 1.0), rp.get("cspace", 0.0)
            raise_ = size * 0.35 if rp.get("vertAlign") == "superscript" else (-size * 0.14 if rp.get("vertAlign") == "subscript" else 0.0)
            colour, underline = rp.get("color"), bool(rp.get("u"))
            for ch_el in r:
                tag = etree.QName(ch_el).localname
                if tag == "t" or tag == "delText":
                    s = ch_el.text or ""
                    text_parts.append(s)
                    for ch in s:
                        if ch in (" ", " ") and tag == "t":
                            if ch == " ":
                                cur["w"] += char_w(ch, bold, ital, size) * scale + cspace
                                cur["n"] += 1
                                cur["size"] = max(cur["size"], size)
                                add_piece(" ", (bold, ital, size, raise_, colour, underline, False))
                            else:
                                sp_w = char_w(" ", bold, ital, size) * scale + cspace
                                at_start = cur["n"] == 0 and (not atoms or atoms[-1].tab or atoms[-1].h == -1.0)
                                if at_start or (cur["n"] > 0 and not atoms and False):
                                    cur["w"] += sp_w                 # leading spaces belong to the first word
                                    cur["n"] += 1
                                    cur["size"] = max(cur["size"], size)
                                    add_piece(" ", (bold, ital, size, raise_, colour, underline, False))
                                elif cur["n"] == 0 and atoms and not atoms[-1].tab and atoms[-1].h != -1.0:
                                    atoms[-1].space += sp_w          # a second space widens the gap; a space that starts a run closes the word the last run ended with
                                else:
                                    flush(sp_w, size)
                        else:
                            lower = sc and ch.islower() and not caps
                            cur["w"] += char_w(ch.upper() if caps else ch, bold, ital, size, small_caps_lower=lower) * scale + cspace
                            cur["n"] += 1
                            cur["size"] = max(cur["size"], size)
                            add_piece(ch.upper() if (caps or lower) else ch, (bold, ital, size, raise_, colour, underline, bool(lower)))
                            if ch in "-–—/" and cur["n"] > 1:
                                flush(0.0, size)             # Word may break after a hyphen
                elif tag == "tab":
                    flush(0.0, size)
                    atoms.append(Atom(0.0, 0.0, size, tab=True))
                    text_parts.append("\t")
                elif tag == "br":
                    flush(0.0, size)
                    atoms.append(Atom(0.0, 0.0, size, h=-1.0))       # a line break
                elif tag == "drawing":
                    flush(0.0, size)
                    blip = ch_el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
                    rid = blip.get("{%s}embed" % REL) if blip is not None else None
                    inline = ch_el.find(q("inline", WP))
                    if inline is not None:
                        ext = inline.find(q("extent", WP))
                        atoms.append(Atom(int(ext.get("cx")) * EMU, 0.0, size, h=int(ext.get("cy")) * EMU, pic=True, rid=rid))
                    else:
                        anc = ch_el.find(q("anchor", WP))
                        if anc is not None and anc.find(q("wrapTopAndBottom", WP)) is not None:
                            ext = anc.find(q("extent", WP))
                            atoms.append(Atom(int(ext.get("cx")) * EMU, 0.0, size, h=int(ext.get("cy")) * EMU, pic=True, rid=rid))
                            self.unsure.append("A floating picture was counted as if it sat in the text.")
                elif tag == "pict" or tag == "object":
                    flush(0.0, size)
                    self.unsure.append("An older-style picture or object (%s) could not be measured." % tag)
            flush(0.0, size)
        return atoms, "".join(text_parts)

    def _in_textbox(self, el, p):
        a = el.getparent()
        while a is not None and a is not p:
            if a.tag == q("txbxContent"):
                return True
            a = a.getparent()
        return False

    # ---- lay out one paragraph into lines for a given available width
    def lay_para(self, p, avail_w, in_cell=False):
        sid = val(p.find(q("pPr") + "/" + q("pStyle")))
        st = self.styles.resolve(sid)
        pp = dict(st.p)
        direct = {}
        _read_ppr(p.find(q("pPr")), direct)
        mk = self.markers.get(p)
        if mk:                                               # the list's own indent sits between the style's and the paragraph's
            lv = mk[1]
            if lv.get("ind_left") is not None and "ind_left" not in direct:
                pp["ind_left"] = lv["ind_left"]
            if (lv.get("ind_hanging") is not None or lv.get("ind_firstLine") is not None) and "ind_hanging" not in direct and "ind_firstLine" not in direct:
                pp.pop("ind_firstLine", None)
                pp.pop("ind_hanging", None)
                if lv.get("ind_hanging") is not None:
                    pp["ind_hanging"] = lv["ind_hanging"]
                if lv.get("ind_firstLine") is not None:
                    pp["ind_firstLine"] = lv["ind_firstLine"]
        pp.update(direct)
        atoms, text = self.para_atoms(p, st)
        left = pp.get("ind_left", pp.get("ind_start", 0)) * TW
        right = pp.get("ind_right", pp.get("ind_end", 0)) * TW
        first = pp.get("ind_firstLine", 0) * TW - pp.get("ind_hanging", 0) * TW
        marker = None
        if mk and mk[0]:
            msize = atoms[0].size if atoms else st.r.get("sz", 12.0)
            mw = sum(char_w(c, False, False, msize) if c != "\u2022" else 0.35 * msize for c in mk[0])
            mx = left + first
            suff = mk[1].get("suff", "tab")
            if suff == "nothing":
                tx = mx + mw
            elif suff == "space":
                tx = mx + mw + char_w(" ", False, False, msize)
            else:                                            # a tab: to the hanging indent, or the next stop of 36 pt
                tx = left if (first < 0 and mx + mw <= left + 0.01) else (math.floor((mx + mw) / 36.0) + 1) * 36.0
            marker = (mk[0], mx, msize)
            first = tx - left
        width = avail_w - left - right
        lw0 = width - first if first >= 0 else width - first      # (a hanging indent starts further left)
        lw0 = width - (left + first - left) if False else width - first
        # the paragraph mark's own size sets the height of an empty line
        mark = st.r.get("sz", 12.0)
        rpr_mark = p.find(q("pPr") + "/" + q("rPr"))
        if rpr_mark is not None:
            mrp = {}
            _read_rpr(rpr_mark, mrp)
            mark = mrp.get("sz", mark)
        line_rule = pp.get("sp_lineRule", "auto")
        line_val = float(pp.get("sp_line", 240))

        def height_of(size, pic_h):
            single = line_height(size)
            if line_rule == "exact":
                return line_val * TW
            if line_rule == "atLeast":
                return max(single, line_val * TW, pic_h)
            h = single * line_val / 240.0
            if pic_h:
                h = max(h, pic_h + INLINE_PICTURE_EXTRA) if line_val <= 240 else pic_h + INLINE_PICTURE_EXTRA + (h - single)
            return h

        lines = []
        lines_data = []                                      # for drawing: what sits on each line
        cur_atoms = []
        cur_w, cur_size, cur_pic, started = 0.0, 0.0, 0.0, False
        limit = lw0
        pending_space = 0.0
        cur_sp = 0.0                                         # width of the spaces inside the current line
        slack = JUSTIFY_SLACK * width if pp.get("jc") == "both" else 0.0

        def close(size_default):
            nonlocal cur_w, cur_size, cur_pic, started, limit, pending_space, cur_sp, cur_atoms
            hh = height_of(cur_size or size_default, cur_pic)
            lines.append(hh)
            lines_data.append({"atoms": cur_atoms, "x": left + (first if not lines_data else 0.0), "width": limit,
                               "h": hh, "size": cur_size or size_default})
            cur_atoms = []
            cur_w, cur_size, cur_pic, started, pending_space, cur_sp = 0.0, 0.0, 0.0, False, 0.0, 0.0
            limit = width

        for ai, a in enumerate(atoms):
            if a.h == -1.0:                                  # explicit line break
                close(a.size)
                continue
            if a.tab:
                cand = sorted((pos * TW, kind) for (kind, pos) in pp.get("tabs", []) if pos * TW > cur_w + left + 0.01)
                wnext, tail = 0.0, 0.0                       # what follows the tab, up to the next tab or line break
                for b in atoms[ai + 1:]:
                    if b.tab or b.h == -1.0:
                        break
                    wnext += tail + b.w
                    tail = b.space
                if cand:
                    pos_abs, kind = cand[0]
                    nxt = pos_abs - left - (wnext / 2 if kind == "center" else wnext if kind in ("right", "end") else 0.0)
                else:
                    nxt = (math.floor((cur_w + left) / 36.0) + 1) * 36.0 - left
                cur_w = min(max(nxt, cur_w), limit)
                started = True
                cur_size = max(cur_size, a.size)
                cur_atoms.append(a)
                continue
            if a.pic:
                if started and cur_w + pending_space + a.w > limit + 0.01:
                    close(a.size)
                cur_atoms.append(a)
                cur_w += pending_space + a.w
                pending_space = 0.0
                cur_pic = max(cur_pic, a.h)
                cur_size = max(cur_size, a.size)
                started = True
                continue
            need = cur_w + pending_space + a.w
            if started and need > limit + slack + 0.01:
                close(a.size)
                need = a.w
            # a word longer than a whole line is broken wherever it falls
            while a.w > limit + 0.01 and not started:
                head, tail = split_atom(a, limit)
                hh = height_of(a.size, 0)
                lines.append(hh)
                lines_data.append({"atoms": [head], "x": left + (first if not lines_data else 0.0), "width": limit, "h": hh, "size": a.size})
                a = tail
                limit = width
                if a.w <= limit:
                    break
            if started:
                cur_sp += pending_space
                cur_w = need
            else:
                cur_w = a.w
            started = True
            cur_atoms.append(a)
            cur_size = max(cur_size, a.size)
            pending_space = a.space
        if started or not lines:
            hh = height_of(cur_size or mark, cur_pic)
            lines.append(hh)
            lines_data.append({"atoms": cur_atoms, "x": left + (first if not lines_data else 0.0), "width": limit, "h": hh, "size": cur_size or mark})
        if lines_data:
            lines_data[-1]["last"] = True
            if marker:
                lines_data[0]["marker"] = marker
        before = float(pp.get("sp_before", 0)) * TW
        after = float(pp.get("sp_after", 0)) * TW
        para = Para(p, pp, atoms, text)
        para.lines, para.before, para.after = lines, before, after
        para.keep_next = pp.get("keepNext", False)
        para.keep_lines = pp.get("keepLines", False)
        para.page_break_before = pp.get("pageBreakBefore", False)
        para.widow = pp.get("widowControl", True)
        para.lines_data, para.pp, para.avail = lines_data, pp, width
        return para

    # ---- tables
    def fit_columns(self, tbl, grid):
        """Widen columns that are narrower than their longest unbreakable word, taking the room from wider columns."""
        mins = [0.0] * len(grid)
        for tr in tbl.findall(q("tr")):
            ci = 0
            for tc in tr.findall(q("tc")):
                tcpr = tc.find(q("tcPr"))
                gs = tcpr.find(q("gridSpan")) if tcpr is not None else None
                span = int(val(gs, "1")) if gs is not None else 1
                if span == 1 and ci < len(grid):
                    for el in tc:
                        if el.tag == q("p"):
                            atoms, _ = self.para_atoms(el, self.styles.resolve(val(el.find(q("pPr") + "/" + q("pStyle")))))
                            for a in atoms:
                                if not a.tab and a.h != -1.0:
                                    mins[ci] = max(mins[ci], a.w + 10.8)
                ci += span
        deficit = sum(max(0.0, m - g) for m, g in zip(mins, grid))
        slack = sum(max(0.0, g - m) for m, g in zip(mins, grid))
        if deficit <= 0 or slack <= 0:
            return grid
        f = min(1.0, deficit / slack)
        return [m if g < m else g - (g - m) * f for m, g in zip(mins, grid)]

    @staticmethod
    def _border_pt(el):
        """Width in points of a border element, 0 when there is none."""
        if el is None or el.get(q("val")) in (None, "none", "nil"):
            return 0.0
        sz = el.get(q("sz"))
        return (int(sz) / 8.0) if sz else 0.5

    def lay_table(self, tbl):
        grid = [int(g.get(q("w"))) * TW for g in tbl.findall(q("tblGrid") + "/" + q("gridCol"))]
        tpr = tbl.find(q("tblPr"))
        # a table set to "100% of the page width" is stretched or squeezed to the text area, column by column
        scale = 1.0
        auto_grid = False
        tw_el = tpr.find(q("tblW")) if tpr is not None else None
        if tw_el is not None and tw_el.get(q("type")) == "pct" and grid and sum(grid) > 0:
            scale = (int(tw_el.get(q("w"))) / 5000.0 * self.text_w) / sum(grid)
            grid = [g * scale for g in grid]
            grid = self.fit_columns(tbl, grid)             # no column narrower than its longest word, as Word's autofit does
            auto_grid = True
        dmar = {"left": 5.4, "right": 5.4, "top": 0.0, "bottom": 0.0}
        bottom_tbl = inside_h = 0.0
        if tpr is not None:
            cm = tpr.find(q("tblCellMar"))
            if cm is not None:
                for side in dmar:
                    e = cm.find(q(side))
                    if e is not None and e.get(q("w")) is not None:
                        dmar[side] = int(e.get(q("w"))) * TW
            tb = tpr.find(q("tblBorders"))
            if tb is not None:
                bottom_tbl = self._border_pt(tb.find(q("bottom")))
                inside_h = self._border_pt(tb.find(q("insideH")))
            else:                                            # borders come from the table's style ("Table Grid")
                ts = tpr.find(q("tblStyle"))
                if ts is not None:
                    bottom_tbl, inside_h = self.styles.table_borders(val(ts))
        trs = tbl.findall(q("tr"))
        rows = []
        # table-level borders (own, or from the table style) with their colours, for drawing
        tb_set = {}
        if tpr is not None:
            tbe = tpr.find(q("tblBorders"))
            if tbe is not None:
                for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
                    e = tbe.find(q(side))
                    tb_set[side] = (self._border_pt(e), e.get(q("color")) if e is not None else None)
            else:
                ts_ = tpr.find(q("tblStyle"))
                if ts_ is not None:
                    tb_set = dict(self.styles.table_border_set(val(ts_)))
        ncols = len(grid) or 1
        for ri, tr in enumerate(trs):
            ci, cells_h, texts = 0, [], []
            cells_rec = []
            xcur = 0.0
            trh = tr.find(q("trPr") + "/" + q("trHeight"))
            tr_h = int(trh.get(q("val"))) * TW if trh is not None and trh.get(q("val")) else 0.0
            ncells = len(tr.findall(q("tc")))
            for tc in tr.findall(q("tc")):
                tcpr = tc.find(q("tcPr"))
                span, w, vmerge_cont = 1, None, False
                mar = dict(dmar)
                if tcpr is not None:
                    gs = tcpr.find(q("gridSpan"))
                    span = int(val(gs, "1")) if gs is not None else 1
                    tcw = tcpr.find(q("tcW"))
                    if tcw is not None and tcw.get(q("type")) == "dxa" and not auto_grid:
                        w = int(tcw.get(q("w"))) * TW * scale
                    vm = tcpr.find(q("vMerge"))
                    if vm is not None and val(vm, "continue") == "continue":
                        vmerge_cont = True
                    cm = tcpr.find(q("tcMar"))
                    if cm is not None:
                        for side in mar:
                            e = cm.find(q(side))
                            if e is not None and e.get(q("w")) is not None:
                                mar[side] = int(e.get(q("w"))) * TW
                if w is None:
                    w = sum(grid[ci:ci + span]) if grid else self.text_w / max(1, ncells)
                x_off = sum(grid[:ci]) if grid else xcur
                xcur = x_off + w
                c_first, c_last = ci == 0, ci + span >= ncols
                ci += span
                # borders of this cell: its own, else the table's
                def cell_border(side):
                    own = tcpr.find(q("tcBorders") + "/" + q(side)) if tcpr is not None else None
                    if own is not None:
                        return (self._border_pt(own), own.get(q("color")))
                    if side == "top":
                        return tb_set.get("top" if ri == 0 else "insideH", (0.0, None))
                    if side == "bottom":
                        return tb_set.get("bottom" if ri == len(trs) - 1 else "insideH", (0.0, None))
                    if side == "left":
                        return tb_set.get("left" if c_first else "insideV", (0.0, None))
                    return tb_set.get("right" if c_last else "insideV", (0.0, None))
                shd = tcpr.find(q("shd")) if tcpr is not None else None
                fill = shd.get(q("fill")) if shd is not None and shd.get(q("fill")) not in (None, "auto") else None
                va = tcpr.find(q("vAlign")) if tcpr is not None else None
                rec = {"x": x_off, "w": w, "mar": dict(mar), "paras": [], "fill": fill, "valign": val(va, "top") if va is not None else "top",
                       "borders": {sd: cell_border(sd) for sd in ("top", "bottom", "left", "right")}, "cont": bool(vmerge_cont), "ch": 0.0}
                cells_rec.append(rec)
                if vmerge_cont:
                    continue
                inner = w - mar["left"] - mar["right"]
                h = mar["top"] + mar["bottom"]
                for el in tc:
                    if el.tag == q("p"):
                        para = self.lay_para(el, inner, in_cell=True)
                        h += para.before + sum(para.lines) + para.after
                        texts.append(para.text)
                        rec["paras"].append(para)
                    elif el.tag == q("tbl"):
                        h += sum(r["h"] for r in self.lay_table(el)["rows"])
                        self.unsure.append("A table inside a table was found.")
                cells_h.append(h)
                rec["ch"] = h
            rh = max(max(cells_h) if cells_h else 0.0, tr_h) + TABLE_ROW_EXTRA
            trp = tr.find(q("trPr"))
            rows.append({"h": rh, "cant_split": trp is not None and trp.find(q("cantSplit")) is not None,
                         "header": trp is not None and trp.find(q("tblHeader")) is not None,
                         "text": next((t for t in texts if t.strip()), ""), "cells": cells_rec})
            # Word adds the thickness of the row's bottom border to the row (a cell's own border wins over
            # the table's; the next row's top border counts when it is heavier)
            bots, tops_next = [], []
            for tc in tr.findall(q("tc")):
                tcb = tc.find(q("tcPr") + "/" + q("tcBorders"))
                bot = tcb.find(q("bottom")) if tcb is not None else None
                bots.append(self._border_pt(bot) if bot is not None else (bottom_tbl if ri == len(trs) - 1 else inside_h))
            if ri + 1 < len(trs):
                for tc in trs[ri + 1].findall(q("tc")):
                    tcb = tc.find(q("tcPr") + "/" + q("tcBorders"))
                    top = tcb.find(q("top")) if tcb is not None else None
                    if top is not None:
                        tops_next.append(self._border_pt(top))
            rows[-1]["h"] += max(bots + tops_next + [0.0])
        tw = sum(grid) if grid else (rows[0]["cells"][-1]["x"] + rows[0]["cells"][-1]["w"] if rows and rows[0]["cells"] else 0.0)
        jc = tpr.find(q("jc")) if tpr is not None else None
        jcv = val(jc) if jc is not None else "left"
        ind = tpr.find(q("tblInd")) if tpr is not None else None
        x0 = (int(ind.get(q("w"))) * TW) if ind is not None and ind.get(q("w")) else 0.0
        if jcv == "center":
            x0 = (self.text_w - tw) / 2
        elif jcv in ("right", "end"):
            x0 = self.text_w - tw
        return {"rows": rows, "x0": x0, "width": tw}

    # ---- the whole document
    def run(self):
        blocks = []
        for el in self.body:
            if el.tag == q("p"):
                para = self.lay_para(el, self.text_w)
                self.line_info.append((para.text, len(para.lines), para.lines[0] if para.lines else 0.0))
                blocks.append(("p", para))
            elif el.tag == q("tbl"):
                blocks.append(("t", self.lay_table(el)))
        return self.paginate(blocks)

    def paginate(self, blocks):
        H = self.page_text_h
        page, y = 1, 0.0
        marks = []                 # (text, page, y of its first line)
        i = 0
        EPS = 0.05

        def first_need(b):
            kind, obj = b
            if kind == "t":
                return obj["rows"][0]["h"] if obj["rows"] else 0.0
            n = len(obj.lines)
            take = 1 if n < 2 or not obj.widow else min(2, n)
            if obj.keep_lines or n <= 3 and obj.widow:
                take = n
            return obj.before + sum(obj.lines[:take])

        while i < len(blocks):
            kind, obj = blocks[i]
            # a chain of keep-with-next paragraphs must sit on one page together with the start of what follows
            if kind == "p" and obj.keep_next:
                j, need = i, 0.0
                while j < len(blocks) and blocks[j][0] == "p" and blocks[j][1].keep_next:
                    pj = blocks[j][1]
                    need += pj.before + sum(pj.lines) + pj.after
                    j += 1
                if j < len(blocks):
                    need += first_need(blocks[j])
                if y > 0 and y + need > H + EPS:
                    page, y = page + 1, 0.0
            if kind == "p":
                if obj.page_break_before and y > 0:
                    page, y = page + 1, 0.0
                before = obj.before if y > 0 else 0.0
                lines = obj.lines
                n = len(lines)
                total = before + sum(lines)
                if y + total <= H + EPS:
                    marks.append((obj.text, page, y + before))
                    self.place.append(("p", page, y + before, obj, 0, n))
                    y += total + obj.after
                else:
                    # split across pages, honouring keep-lines and widow/orphan control
                    placed, k = y + before, 0
                    first_page_mark = None
                    fits = 0
                    acc = placed
                    for h in lines:
                        if acc + h <= H + EPS:
                            acc += h
                            fits += 1
                        else:
                            break
                    if obj.keep_lines or fits == 0:
                        fits_ok = 0
                    else:
                        fits_ok = fits
                        if obj.widow and n >= 4:
                            if fits_ok < 2:
                                fits_ok = 0
                            elif n - fits_ok < 2:
                                fits_ok = n - 2
                        elif obj.widow and n < 4:
                            fits_ok = 0
                    start = 0
                    if fits_ok == 0:
                        page, y = page + 1, 0.0
                        marks.append((obj.text, page, y))
                        rest = list(lines)
                    else:
                        marks.append((obj.text, page, y + before))
                        self.place.append(("p", page, y + before, obj, 0, fits_ok))
                        rest = lines[fits_ok:]
                        start = fits_ok
                        page, y = page + 1, 0.0
                        # spill the remainder (it may itself need several pages)
                    while True:
                        acc = 0.0
                        fit = 0
                        for h in rest:
                            if acc + h <= H + EPS:
                                acc += h
                                fit += 1
                            else:
                                break
                        if fit == len(rest):
                            self.place.append(("p", page, 0.0, obj, start, start + fit))
                            y = acc + obj.after
                            break
                        if fit == 0:
                            fit = 1
                            acc = rest[0]
                        self.place.append(("p", page, 0.0, obj, start, start + fit))
                        start += fit
                        rest = rest[fit:]
                        page, y = page + 1, 0.0
                i += 1
            else:
                rows = obj["rows"]
                headers = []
                for r in rows:
                    if r["header"]:
                        headers.append(r)
                    else:
                        break
                first = True
                for ri, r in enumerate(rows):
                    if y + r["h"] > H + EPS and y > 0:
                        page, y = page + 1, 0.0
                        if not r["header"]:
                            for hi, h_ in enumerate(headers):                      # header rows repeat on the new page
                                self.place.append(("row", page, y, obj, hi))
                                y += h_["h"]
                    if first:
                        marks.append((r["text"], page, y))
                        first = False
                    self.place.append(("row", page, y, obj, ri))
                    y += r["h"]
                i += 1

        return page, marks


BASELINE_FRAC = 0.9335        # baseline of Times New Roman below the top of a single line, as a fraction of the size
GREY = "808080"


def _piece_width(pc):
    text, bold, ital, size, rse, colour, ul, sc = pc
    return sum(char_w(ch, bold, ital, size, small_caps_lower=sc) for ch in text)


def render(docx_bytes):
    """Everything a PDF needs: {"pages": n, "w", "h", "journal", "ops": [...], "media": {rid: path}}.
    Ops (page numbers from 1, y from the top of the page): ["t", page, x, baseline, text, bold, italic, size, colour, underline],
    ["r", page, x, y, w, h, fill], ["l", page, x1, y1, x2, y2, width, colour], ["i", page, rid, x, y, w, h]."""
    lay = Layout(docx_bytes)
    pages, _ = lay.run()
    ops = []
    media = {}

    def draw_line(page, ox, tab_origin, top, ld, pp, is_last):
        atoms = ld["atoms"]
        h, size = ld["h"], ld["size"]
        single = line_height(size)
        has_pic = any(a.pic and a.rid for a in atoms)
        base = top + BASELINE_FRAC * size if not has_pic else top + h - 0.216 * size
        x = ox + ld["x"]
        avail = ld["width"]
        jc = pp.get("jc")
        if ld.get("marker"):
            mt, mx_, msz = ld["marker"]
            ops.append(["t", page, round(ox + mx_, 2), round(base, 2), mt, False, False, round(msz, 2), None, False])

        def width_of(a):
            return a.w

        # split the line at tabs
        segs, cur = [], []
        for a in atoms:
            if a.tab:
                segs.append(cur)
                cur = []
                segs.append(a)
            else:
                cur.append(a)
        segs.append(cur)

        def seg_width(seg):
            if not seg:
                return 0.0
            return sum(width_of(a) + a.space for a in seg[:-1]) + width_of(seg[-1])

        has_tab = any(not isinstance(sg, list) for sg in segs)
        extra = 0.0
        shift = 0.0
        if not has_tab:
            nat = seg_width(segs[0])
            if jc == "both" and not is_last and len(atoms) > 1:
                gaps = sum(1 for a in atoms[:-1] if a.space > 0)
                if gaps:
                    extra = (avail - nat) / gaps
            elif jc == "center":
                shift = (avail - nat) / 2
            elif jc in ("right", "end"):
                shift = avail - nat
        cursor = x + shift

        def draw_seg(seg, cx, ex=None):
            ex = extra if ex is None else ex
            for k, a in enumerate(seg):
                if a.pic:
                    if a.rid:
                        ops.append(["i", page, a.rid, round(cx, 2), round(top + h - a.h, 2), round(a.w, 2), round(a.h, 2)])
                        media[a.rid] = lay.rels.get(a.rid)
                    elif a.math:
                        mb = a.math
                        mbase = top + mb.get("base", 11.9) if mb.get("flat") else top + h - max(mb["desc"], 0.22 * 10.0) - 1.0
                        for (ix, iy, tx, it, bd, sz) in mb["items"]:
                            ops.append(["t", page, round(cx + ix, 2), round(mbase + iy, 2), tx, bd, it, round(sz, 2), None, False])
                        for bar in mb["bars"]:
                            ops.append(["l", page, round(cx + bar[0], 2), round(mbase + bar[1], 2), round(cx + bar[2], 2), round(mbase + bar[3], 2),
                                        bar[4] if len(bar) > 4 else 0.5, "000000"])
                    cx += width_of(a) + a.space
                    continue
                px = cx
                for pc in a.pieces:
                    text, bold, ital, psize, rse, colour, ul, sc = pc
                    dsz = psize * (SMALLCAPS_SCALE if sc else 1.0)
                    pw = _piece_width(pc)
                    if text.strip() or ul:
                        ops.append(["t", page, round(px, 2), round(base - rse, 2), text, bold, ital, round(dsz, 2), colour, ul])
                    px += pw
                cx += a.w + (a.space + (ex if (k < len(seg) - 1 and a.space > 0) else 0.0))
            return cx

        if not has_tab:
            draw_seg(segs[0], cursor)
            return
        stops = sorted((pos * TW, kind) for (kind, pos) in pp.get("tabs", []))
        i = 0
        cx = x
        while i < len(segs):
            sg = segs[i]
            if isinstance(sg, list):
                ex = 0.0
                if jc == "both" and not is_last and i == len(segs) - 1 and len(sg) > 1:
                    # Word justifies the text after the last tab ("[1].<tab>Author, Title ..."): spread it to the margin
                    gaps = sum(1 for a in sg[:-1] if a.space > 0)
                    room = x + avail - cx - seg_width(sg)
                    if gaps and room > 0:
                        ex = room / gaps
                cx = draw_seg(sg, cx, ex)
            else:                                            # a tab: the next piece goes to the next tab stop
                rel = cx - tab_origin
                stop = next(((p_, k_) for (p_, k_) in stops if p_ > rel + 0.01), None)
                nxt = segs[i + 1] if i + 1 < len(segs) and isinstance(segs[i + 1], list) else []
                wseg = seg_width(nxt)
                if stop is None:
                    cx = tab_origin + (math.floor(rel / 36.0) + 1) * 36.0
                else:
                    pos, kind = stop
                    if kind == "center":
                        cx = tab_origin + pos - wseg / 2
                    elif kind in ("right", "end"):
                        cx = tab_origin + pos - wseg
                    else:
                        cx = tab_origin + pos
            i += 1

    def draw_para(page, ox, tab_origin, top, para, a, b, with_before=False):
        y = top
        for k in range(a, b):
            ld = para.lines_data[k]
            draw_line(page, ox, tab_origin, y, ld, para.pp, ld.get("last", False))
            y += ld["h"]
        return y

    def draw_row(page, ytop, tbl, ri):
        row = tbl["rows"][ri]
        x0 = lay.m_left + tbl["x0"]
        top = lay.m_top + lay.top_shift + ytop
        rh = row["h"]
        for c in row["cells"]:
            cx = x0 + c["x"]
            if c["fill"]:
                ops.append(["r", page, round(cx, 2), round(top, 2), round(c["w"], 2), round(rh, 2), c["fill"]])
        for c in row["cells"]:
            if c["cont"]:
                continue
            cx = x0 + c["x"]
            mar = c["mar"]
            inner_x = cx + mar["left"]
            y = top + mar["top"]
            if c["valign"] in ("center", "bottom"):
                free = rh - c["ch"]
                y += free / 2 if c["valign"] == "center" else free
            for para in c["paras"]:
                y += para.before
                y = draw_para(page, inner_x, inner_x, y, para, 0, len(para.lines))
                y += para.after
        for c in row["cells"]:                               # borders last, on top
            cx = x0 + c["x"]
            for side, (bw, col) in c["borders"].items():
                if bw <= 0:
                    continue
                colour = (col if col and col != "auto" else "000000")
                if side == "top":
                    ops.append(["l", page, round(cx, 2), round(top, 2), round(cx + c["w"], 2), round(top, 2), bw, colour])
                elif side == "bottom":
                    yy = top + rh - bw / 2
                    ops.append(["l", page, round(cx, 2), round(yy, 2), round(cx + c["w"], 2), round(yy, 2), bw, colour])
                elif side == "left":
                    ops.append(["l", page, round(cx, 2), round(top, 2), round(cx, 2), round(top + rh, 2), bw, colour])
                else:
                    ops.append(["l", page, round(cx + c["w"], 2), round(top, 2), round(cx + c["w"], 2), round(top + rh, 2), bw, colour])

    for pl in lay.place:
        if pl[0] == "p":
            _, page, y, para, a, b = pl
            draw_para(page, lay.m_left, lay.m_left, lay.m_top + lay.top_shift + y, para, a, b)
        else:
            _, page, y, tbl, ri = pl
            draw_row(page, y, tbl, ri)
    return {"pages": pages, "w": lay.page_w, "h": lay.page_h, "journal": lay.journal, "ops": ops,
            "media": {k: v for k, v in media.items() if v}, "unsure": sorted(set(lay.unsure))}


def estimate(docx_bytes):
    lay = Layout(docx_bytes)
    pages, marks = lay.run()
    marks = [(t, pg, y + lay.m_top) for (t, pg, y) in marks]      # y from the top edge of the page, as Word reports it
    return {"pages": pages, "unsure": sorted(set(lay.unsure)), "paragraphs": marks}
