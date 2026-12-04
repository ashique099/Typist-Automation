"""Class PPT: the team's "Crash Course" class deck design (user, 2026-11-29).

Learned from "10th Chemistry Chapter 1 Crash Course 1st Class.pptx" made from the notes
"Chemistry -1 Content.docx":

  * 40 x 22.5 in, black, Utsaah 120, text box ~1.3 in from the left and ~2.2 in from the top
  * every content slide has the top band  CLASS 10th | CRASH COURSE | SUBJECT
  * chapter line and main topics that hold sub-topics -> card slide: Disha logo on top and a
    red rounded bar with the name in bold white (no band)
  * other topics -> new slide, green bold "▪ topic :-"; "(क) sub-topic" -> new slide, green bold + " :-"
  * a plain line that introduces sub-topics -> red bold on yellow highlight, centred at the top
  * "label: text" (उदाहरण:, शर्त:, सामान्य रूप: ...) -> label magenta, the rest white
  * Word lists -> i. ii. iii.; lists of practice equations -> ✓
  * formulas H2O -> H₂O; "Q." questions green bold, "उत्तर -" magenta
  * content is never dropped or reworded: only layout, colour and spacing change
Pictures in the class decks are added by hand; space is not reserved for them.
"""
from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from . import plainppt as pp
from .plainppt import PlainDeck, atoms, render_plain_deck, wrap_lines, _lh
from .reader import W, _bold, _color, _in_textbox, _m, _omml

GREEN, WHITE, MAGENTA, RED, YELLOW = "00FF00", "FFFFFF", "FF00FF", "FF0000", "FFFF00"
LOGO = Path(__file__).with_name("assets") / "disha-logo.png"
BAND_H = Inches(1.56)
HEADER = {"class": "CLASS 10th", "course": "CRASH COURSE", "subject": ""}
BAND_FONT = "Impact"
CARD_SCALE = 1.6        # card text 192 pt


def header(h=None):
    out = dict(HEADER)
    for k, v in (h or {}).items():
        if k in out and isinstance(v, str):
            out[k] = v.strip()[:40]
    return out


# ----------------------------------------------------------------- deck ---
class ClassDeck(PlainDeck):
    MX, MY, MT, MB = Inches(1.3), Inches(2.3), Inches(2.3), Inches(0.8)
    BOX_W = Emu(pp.W - Inches(1.3) - Inches(1.0))

    def __init__(self, head=None):
        super().__init__({"question": GREEN, "topic": GREEN, "subtopic": GREEN, "marker": MAGENTA,
                          "example": MAGENTA, "answer": WHITE, "option": WHITE, "text": WHITE})
        self.head = header(head)
        self._card = False

    # -- slides
    def _new(self):
        s = super()._new()
        if not self._card:
            self._band(s)
        return s

    def _grad(self, shape, c1, c2, angle=90):
        shape.fill.gradient()
        shape.fill.gradient_angle = angle
        st = shape.fill.gradient_stops
        st[0].color.rgb, st[0].position = RGBColor.from_string(c1), 0
        st[1].color.rgb, st[1].position = RGBColor.from_string(c2), 1.0
        shape.line.fill.background()
        shape.shadow.inherit = False

    def _label(self, shape, text, color, size=78):
        tf = shape.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, m, Emu(0))
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        m = re.match(r"^(.*?\d)(st|nd|rd|th)\b(.*)$", text)   # 10th -> 10ᵗʰ
        pieces = [(m.group(1), 0), (m.group(2), 30000), (m.group(3), 0)] if m else [(text, 0)]
        for t, base in pieces:
            if not t:
                continue
            r = p.add_run()
            r.text = t
            r.font.size, r.font.bold, r.font.name = Pt(size), False, BAND_FONT
            r.font.color.rgb = RGBColor.from_string(color)
            if base:
                r._r.get_or_add_rPr().set("baseline", str(base))

    def _band(self, s):
        """CLASS 10th | CRASH COURSE | SUBJECT strip across the top, drawn as shapes (editable)."""
        W, sh = pp.W, s.shapes
        bar = sh.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, BAND_H)
        self._grad(bar, "5A5A5A", "1C1C1C")
        left = sh.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(7.5), BAND_H)
        self._grad(left, "FF2A2A", "B00000")
        if LOGO.exists():
            sh.add_picture(str(LOGO), Inches(0.25), Inches(0.13), BAND_H - Inches(0.26), BAND_H - Inches(0.26))
        self._label(left, "      " + self.head["class"], WHITE)
        mid = sh.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(15.9), Inches(0.06), Inches(8.5), BAND_H - Inches(0.06))
        mid.adjustments[0] = 0.2
        self._grad(mid, "FFFFFF", "A8A8A8")
        self._label(mid, self.head["course"], "000000")
        if self.head["subject"]:
            right = sh.add_shape(MSO_SHAPE.RECTANGLE, Inches(32.4), 0, W - Inches(32.4), BAND_H)
            self._grad(right, "FF2A2A", "B00000")
            self._label(right, self.head["subject"], WHITE)

    def card_slide(self, text):
        """Chapter / main topic: logo on top, red rounded bar with bold white text (no band)."""
        self._card = True
        try:
            self._new()
        finally:
            self._card = False
        W, H = pp.W, pp.H
        if LOGO.exists():
            d = Inches(8.3)
            self.slide.shapes.add_picture(str(LOGO), int((W - d) / 2), Inches(1.9), d, d)
        ats = atoms(text, WHITE, True)
        pp.SCALE = CARD_SCALE   # the class decks write the card name big, filling the bar
        try:
            self._card_bar(ats, W)
        finally:
            pp.SCALE = 1.0
        self.body = None

    def _card_bar(self, ats, W):
        one = sum(pp._wlen(w) for w in pp._words(ats))
        bw = min(Inches(37.5), Inches(max(26.0, one + 3)))
        n = len(wrap_lines(ats, Emu(bw).inches - 2))
        bh = Inches(min(9.5, max(6.8, n * _lh() + 1.6)))
        x, y = int((W - bw) / 2), Inches(10.9)
        shadow = self.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y + Inches(0.5), bw, bh)
        bar = self.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, bw, bh)
        for shp, col in ((shadow, "9A0000"), (bar, RED)):
            shp.adjustments[0] = 0.3
            shp.fill.solid()
            shp.fill.fore_color.rgb = RGBColor.from_string(col)
            shp.line.fill.background()
            shp.shadow.inherit = False
        tf = bar.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        self._fill(p, ats, bar)

    # the old white-card title / section slides become the red card in this design
    def title_slide(self, text):
        self.card_slide(text)

    def section_slide(self, text):
        self.card_slide(text)

    def banner_slide(self, text):
        """Red bold text on a yellow highlight, centred at the top of a new slide."""
        self._new()
        ats = atoms(text, RED, True)
        n = len(wrap_lines(ats, self.BOX_W.inches))
        h = Inches(n * _lh() + 0.15)
        tb = self._box(self.MY, h)
        p = tb.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        self._fill(p, ats, tb)
        for r in p._p.iter(qn("a:rPr")):
            hl = etree.SubElement(r, qn("a:highlight"))
            etree.SubElement(hl, qn("a:srgbClr")).set("val", YELLOW)
            # a:highlight must follow the fill / come before the fonts
            fonts = [c for c in r if c.tag in (qn("a:latin"), qn("a:ea"), qn("a:cs"))]
            if fonts:
                fonts[0].addprevious(hl)
        self._open_body(self.MY + h + Inches(0.35))


# ------------------------------------------------------------ the docx ----
def _is_red(c):
    c = (c or "").upper()
    if len(c) != 6:
        return False
    r, g, b = int(c[:2], 16), int(c[2:4], 16), int(c[4:], 16)
    return r >= 0xB0 and g < 0x50 and b < 0x50


def _doc_lines(path):
    """[(segments, num_id)] one per visual line; segments = [(text, red, bold)]."""
    doc = Document(path)
    style_num = {}   # list styles ("List Number") carry their numbering in styles.xml
    for st in doc.styles.element.iter(f"{{{W}}}style"):
        n = st.find(f"{{{W}}}pPr/{{{W}}}numPr/{{{W}}}numId")
        if n is not None:
            style_num[st.get(qn("w:styleId"))] = "s" + (n.get(qn("w:val")) or "")
    out = []
    for p in doc.element.body.iter(f"{{{W}}}p"):
        if _in_textbox(p):
            continue
        num = p.find(f"{{{W}}}pPr/{{{W}}}numPr/{{{W}}}numId")
        num = num.get(qn("w:val")) if num is not None else None
        if num is None:
            ps = p.find(f"{{{W}}}pPr/{{{W}}}pStyle")
            num = style_num.get(ps.get(qn("w:val"))) if ps is not None else None
        if num == "0":
            num = None
        cur, lines = [], []
        for el in p.iter():
            if el.tag == f"{{{W}}}r" and el.getparent().tag != _m("r"):
                red, bold = _is_red(_color(el)), _bold(el)
                for x in el:
                    if x.tag == f"{{{W}}}t":
                        cur.append((x.text or "", red, bold))
                    elif x.tag == f"{{{W}}}tab":
                        cur.append(("\t", red, bold))
                    elif x.tag == f"{{{W}}}br" and x.get(qn("w:type")) in (None, "textWrapping"):
                        lines.append(cur)
                        cur = []
            elif el.tag == _m("oMath") and not any(a.tag == _m("oMath") for a in el.iterancestors()):
                cur.append(("$" + _omml(el) + "$", False, False))
        lines.append(cur)
        for ln in lines:
            if "".join(t for t, _, _ in ln).strip():
                out.append((ln, num))
            elif lines is not None and len(lines) == 1:
                out.append(([], None))   # empty paragraph: a visual gap in the notes
    counts = {}
    for _, n in out:
        if n:
            counts[n] = counts.get(n, 0) + 1
    return [(ln, n, counts.get(n, 0)) for ln, n in out]


_CHEM = re.compile(r"(?<![A-Z0-9])\d*[A-Z(][A-Za-z0-9()]*")
_SUBTOPIC = re.compile(r"^\s*\(\s*(?:[क-ह]|[a-zA-Z]|\d{1,2}|[ivx]+)\s*\)")
_LABEL = re.compile(r"^([^:：।?\n]{1,32}?)\s*([:：]|\s[-–]\s|\s[-–]$)\s*(.*)$")
_EXAMPLE_N = re.compile(r"^\s*उदाहरण\s*([2-9]|\d{2,})")


def chem(s):
    """H2O -> H₂O, Al2(SO4)3 -> Al₂(SO₄)₃; leading coefficients (2H2) stay big."""
    def fix(m):
        t = m.group(0)
        return re.sub(r"(?<=[A-Za-z)])(\d+)", lambda d: d.group(1).translate(pp.SUB), t)
    return _CHEM.sub(fix, s)


def _text(ln):
    return "".join(t for t, _, _ in ln).strip()


def _all_red(ln):
    segs = [(t, r) for t, r, _ in ln if t.strip()]
    return bool(segs) and all(r for _, r in segs)


def _red_lead(ln):
    """'विद्युत अपघटन: definition' with only the label red -> (label, rest)."""
    segs = [(t, r) for t, r, _ in ln if t]
    if not segs or not segs[0][1] or _all_red(ln):
        return None
    lead = ""
    for t, r in segs:
        if not r:
            break
        lead += t
    rest = _text(ln)[len(lead.strip()):] if _text(ln).startswith(lead.strip()) else ""
    m = re.match(r"^\s*[:：]?\s*[-–]?\s*", rest)
    return lead.strip().rstrip(":： -–"), rest[m.end():].strip()


def _heading_text(t):
    return re.sub(r"\s*[:：]\s*[-–]?\s*$", "", t.strip()) + " :-"


def _is_eq(t):
    return "→" in t or "⟶" in t or "=" in t and bool(re.search(r"[A-Z][a-z]?\d", t))


def render_class_deck(parts, out_path, title=None, head=None):
    d = ClassDeck(head)
    for part in parts:
        src = part.get("src")
        blocks = part.get("blocks") or []
        if not src or not str(src).lower().endswith(".docx") or any(
                isinstance(b, dict) and b.get("type") in ("mcq", "sq", "section") for b in blocks):
            # question banks keep their own layout (one MCQ per slide), only in the class design
            render_plain_deck([part], None, title, deck=d, save=False)
            continue
        _render_notes(d, _doc_lines(src), title or part.get("chapter_title"))
    if not len(d.prs.slides):
        d.card_slide(title or " ")
    d.save(out_path)
    return out_path


def _render_notes(d, lines, title):
    c = d.c
    i, first, fresh, last_card = 0, True, False, False
    prev_label = ""
    W = lambda t, col=WHITE, b=False: atoms(chem(t), col, b)
    nxt = lambda k: next((x for x in lines[k + 1:] if x[0]), (None, None, 0))
    while i < len(lines):
        ln, num, count = lines[i]
        i += 1
        if not ln:
            continue
        t = _text(ln)
        after_card, last_card = last_card, False
        nl = nxt(i - 1)
        next_t = _text(nl[0]) if nl[0] else ""
        next_sub = bool(nl[0]) and bool(_SUBTOPIC.match(next_t)) and (_all_red(nl[0]) or len(next_t) < 60)
        is_list = bool(num) and count > 1
        heading = (_all_red(ln) or (num and count == 1)) and len(t) < 80 and not t.endswith(("।", "?"))
        if _SUBTOPIC.match(t) and len(t) < 60 and not t.endswith(("।", "?")) and not is_list:
            heading = True                   # "(घ) अवक्षेप बनना" even when not red
        if first and (heading or t.startswith("अध्याय")):
            d.card_slide(chem(t))
            first, fresh, last_card = False, False, True
            continue
        first = False
        lead = _red_lead(ln)
        if heading and _SUBTOPIC.match(t):
            if not fresh:
                d._cont()
            d.add(W(_heading_text(t), GREEN, True), keep_with_next=1)
            fresh, prev_label = False, ""
        elif heading and next_sub:
            d.card_slide(chem(t))
            fresh, last_card = False, True
        elif heading:
            if t.rstrip().endswith((":", "：")) and not is_list:   # "अपघटन के तीन प्रमुख प्रकार हैं:"
                d._cont()
                d.add(W("▪ " + _heading_text(t), GREEN, True), keep_with_next=1)
            else:
                d._cont()
                d.add(W("▪ " + _heading_text(t), GREEN, True), keep_with_next=1)
            fresh, prev_label = False, ""
        elif lead and lead[0] and len(lead[0]) < 40:
            d._cont()
            d.add(W("▪ " + _heading_text(lead[0]), GREEN, True), keep_with_next=1)
            if lead[1]:
                d.add(W(lead[1]))
            fresh, prev_label = False, ""
        elif next_sub and not num and len(t) < 60 and not t.endswith(("।", ":")):
            if after_card:
                d.card_slide(chem(t))        # second line of the chapter: a topic card
            else:
                d.banner_slide(chem(t))      # "रासायनिक अभिक्रिया होने के संकेत"
                fresh = True
        elif is_list:
            # a run of list items: i. ii. iii. (practice equations under a level name: ✓)
            items = [t]
            while i < len(lines) and lines[i][1] == num and lines[i][0] and not _all_red(lines[i][0]):
                items.append(_text(lines[i][0]))
                i += 1
            ticks = all(_is_eq(x) for x in items) and "उदाहरण" not in prev_label
            for k, it in enumerate(items):
                mk = "✓" if ticks else pp_roman(k + 1) + "."
                d.add([(mk, WHITE, False, ""), (" ", WHITE, False, "")] + W(it), hang=True)
            fresh = False
        elif re.match(r"^\s*Q\s*[.:)]", t):
            if d.body is not None and d.used > 0:
                d._cont()
            d.add(W(t, GREEN, True), keep_with_next=1)
        else:
            m = _LABEL.match(t)
            if m and not _is_eq(m.group(1)) and not re.search(r"[A-Za-z]{2,}\d", m.group(1)) \
                    and not re.search(r"(है|हैं|था|थे|थी)$", m.group(1).strip()):
                lab, sep, rest = m.group(1), m.group(2).strip(), m.group(3)
                if _EXAMPLE_N.match(lab) and d.body is not None and d.used > d.avail * 0.55:
                    d._cont()                # "उदाहरण 2" goes to the next slide when this one is half full
                ats = [(f"{lab}{'' if sep in ':：' else ' '}{sep} ", MAGENTA, False, "")] + (W(rest) if rest else [])
                d.add(ats, keep_with_next=0 if rest else 2)
                prev_label = lab
            elif not num and len(t) < 30 and nl[0] and nl[1] and nl[2] > 1 and not _is_eq(t):
                d.add(W(t, MAGENTA), keep_with_next=2)   # "सरल स्तर" before its list
                prev_label = t
            else:
                d.add(W(t))
            fresh = False
    d.body = None


def pp_roman(n):
    vals = [(10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    out = ""
    for v, s in vals:
        while n >= v:
            out, n = out + s, n - v
    return out
