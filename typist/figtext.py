"""Text labels in a figure for Image to Vector: found and read offline, then written back as real text.

The labels (A, B, C, N, S, B1, R2, (b) ...) are found and read with RapidOCR (ONNX models that
ship inside the pip package, no API, no download). Their ink is wiped from the picture before it
is traced, and each label comes back as real, editable text in the same place, size and colour,
with subscripts / superscripts (B1 -> B with a lowered 1).

Only text the reader is sure of is taken: Latin letters, digits and simple signs. Anything else
(Hindi words, unclear marks) is left in the picture and traced as shapes, as before.
If the reader cannot be loaded on a PC (missing package, DLL blocked) the figure is simply traced
without this step.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from PIL import Image

MIN_SCORE = 0.80
LABEL_SCORE = 0.60          # short figure labels (A, R1, B2, (b)) are taken with less certainty
LABEL = re.compile(r"^(?:[A-Za-z]{1,2}\d{0,2}|\(?[a-z0-9]{1,2}\)|\d{1,3})$")
SCALES = (1.0, 1.35)        # read at two sizes: small letters near lines show up in one or the other
OK_TEXT = re.compile(r"^[A-Za-z0-9()\[\].,:;+\-=/°'′″ ]{1,24}$")
FONT = "Times New Roman"    # the team's figures are typed in Times New Roman

# Times New Roman metrics, in em: how far a character reaches above / below the baseline
_TOP = {**dict.fromkeys("ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789", 0.662),
        **dict.fromkeys("bdfhklt", 0.683), **dict.fromkeys("i j", 0.683),
        **dict.fromkeys("()[]/", 0.694), **dict.fromkeys("'′″°", 0.676)}
_BOTTOM = {**dict.fromkeys("gjpqy", 0.218), **dict.fromkeys("()[]", 0.177), **dict.fromkeys("/", 0.014),
           **dict.fromkeys(",;", 0.141)}
X_HEIGHT = 0.448


@dataclass
class Label:
    text: str                 # what is written
    x: float                  # left edge of the ink, pixels of the traced image
    baseline: float           # baseline, pixels
    size: float               # font size, pixels (em)
    width: float              # ink width, pixels
    color: str = "000000"
    bold: bool = False
    runs: list = field(default_factory=list)   # [(text, "" | "sub" | "sup")]
    stroke: float = 0.0       # mean stroke thickness, em (for bold)


_ENGINE = None


def _engine():
    global _ENGINE
    if _ENGINE is None:
        try:
            from rapidocr_onnxruntime import RapidOCR
            _ENGINE = RapidOCR()
        except Exception:      # not installed, or a DLL blocked on this PC: trace without it
            _ENGINE = False
    return _ENGINE


def available() -> bool:
    return bool(_engine())


def _ink_mask(np, rgb, bg):
    """True where a pixel is clearly not paper."""
    d = np.abs(rgb.astype(np.int16) - np.array(bg, dtype=np.int16)).max(axis=2)
    return d > 60


def _fix_text(t: str) -> str:
    t = t.strip().replace("（", "(").replace("）", ")")
    if re.fullmatch(r"\(q\)", t):      # bold "(b)" figure captions come back as (q) from the reader
        t = "(b)"
    return t


def find(im: Image.Image, bg):
    """im: RGB figure, bg: paper colour -> (labels, image with their ink wiped to the paper colour)."""
    eng = _engine()
    if not eng:
        return [], im
    import cv2
    import numpy as np

    rgb = np.array(im.convert("RGB"))
    res = _read(eng, cv2, rgb)
    if res is None:
        return [], im
    ink = _ink_mask(np, rgb, bg)
    out = rgb.copy()
    labels = []
    for box, text, score in res or []:
        text = _fix_text(text)
        need = LABEL_SCORE if LABEL.match(text) else MIN_SCORE
        if float(score) < need or not OK_TEXT.match(text) or not text.strip():
            continue
        xs = [p[0] for p in box]; ys = [p[1] for p in box]
        x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
        h = y1 - y0
        pad = max(2, round(h * 0.12))
        X0, Y0 = max(0, int(x0) - pad), max(0, int(y0) - pad)
        X1, Y1 = min(rgb.shape[1], int(x1) + pad + 1), min(rgb.shape[0], int(y1) + pad + 1)
        crop = ink[Y0:Y1, X0:X1].astype(np.uint8)
        n, lab, stats, _ = cv2.connectedComponentsWithStats(crop, connectivity=8)
        keep = []
        for k in range(1, n):
            cx, cy, cw, ch, area = stats[k]
            touches = cx == 0 or cy == 0 or cx + cw >= crop.shape[1] or cy + ch >= crop.shape[0]
            if touches or area < 3:      # a line running through the box, or noise: not part of the text
                continue
            keep.append(k)
        if not keep:
            continue
        sel = np.isin(lab, keep)
        ys_, xs_ = np.nonzero(sel)
        ix0, ix1, iy0, iy1 = xs_.min(), xs_.max() + 1, ys_.min(), ys_.max() + 1
        lab_h = iy1 - iy0
        if lab_h < 6:
            continue
        comps = sorted((stats[k] for k in keep), key=lambda s: s[0])
        runs = _scripts(text, comps, iy0, iy1)
        main = "".join(t for t, kind in runs if not kind) or text
        top = max((_TOP.get(c, X_HEIGHT) for c in main if c != " "), default=0.662)
        bottom = max((_BOTTOM.get(c, 0.0) for c in main), default=0.0)
        # height of the main text only (a subscript hangs below the baseline)
        mi0, mi1 = _main_extent(runs, comps, iy0, iy1)
        size = (mi1 - mi0) / (top + bottom)
        baseline = Y0 + mi1 - bottom * size
        # colour: the darkest half of the text pixels (edges are blended with the paper)
        px = rgb[Y0:Y1, X0:X1][sel].astype(int)
        lum = px @ np.array([299, 587, 114])
        dark = px[lum <= np.median(lum)]
        col = "".join(f"{int(v):02X}" for v in np.median(dark, axis=0))
        # stroke thickness against the font size tells bold from regular
        cs, _ = cv2.findContours(sel.astype(np.uint8), cv2.RETR_LIST, cv2.CHAIN_APPROX_NONE)
        per = sum(cv2.arcLength(q, True) for q in cs) or 1
        stroke = 2 * float(sel.sum()) / per / size      # mean stroke thickness, em
        out[Y0:Y1, X0:X1][sel] = bg
        # blur ring of anti-aliased pixels around the text: wipe it too
        ring = cv2.dilate(sel.astype(np.uint8), np.ones((3, 3), np.uint8)).astype(bool) & ~sel
        soft = ring & (np.abs(rgb[Y0:Y1, X0:X1].astype(np.int16) - np.array(bg, dtype=np.int16)).max(axis=2) > 0)
        out[Y0:Y1, X0:X1][soft] = bg
        labels.append(Label(text=text, x=X0 + ix0, baseline=float(baseline), size=float(size),
                            width=float(ix1 - ix0), color=col, runs=runs, stroke=stroke))
    _mark_bold(labels)
    return labels, Image.fromarray(out)


def _mark_bold(labels):
    """Bold = strokes clearly thicker than the figure's other labels (scans blur every stroke a bit,
    so a fixed limit fails; Times New Roman bold strokes are about 1.5x the regular ones)."""
    if not labels:
        return
    import statistics
    usual = statistics.median(lb.stroke for lb in labels)
    for lb in labels:
        lb.bold = lb.stroke > max(0.11, usual * 1.2) if len(labels) > 2 else lb.stroke > 0.15


def _read(eng, cv2, rgb):
    """Reader results at each scale, boxes in the image's own pixels; overlapping finds keep the surest."""
    found = []
    for k in SCALES:
        img = rgb if k == 1 else cv2.resize(rgb, None, fx=k, fy=k, interpolation=cv2.INTER_CUBIC)
        try:
            res, _ = eng(img[:, :, ::-1], text_score=0.5)    # the reader wants BGR
        except Exception:
            return None
        for box, text, score in res or []:
            found.append(([(p[0] / k, p[1] / k) for p in box], text, float(score)))
    found.sort(key=lambda r: -r[2])
    kept = []
    for r in found:
        if all(_iou(r[0], q[0]) < 0.3 for q in kept):
            kept.append(r)
    return kept


def _iou(a, b):
    ax0, ax1 = min(p[0] for p in a), max(p[0] for p in a); ay0, ay1 = min(p[1] for p in a), max(p[1] for p in a)
    bx0, bx1 = min(p[0] for p in b), max(p[0] for p in b); by0, by1 = min(p[1] for p in b), max(p[1] for p in b)
    iw, ih = max(0, min(ax1, bx1) - max(ax0, bx0)), max(0, min(ay1, by1) - max(ay0, by0))
    inter = iw * ih
    union = (ax1 - ax0) * (ay1 - ay0) + (bx1 - bx0) * (by1 - by0) - inter
    return inter / union if union > 0 else 0


def _scripts(text, comps, iy0, iy1):
    """Trailing digits that sit lower (subscript) or higher (superscript) and smaller than the letters."""
    m = re.fullmatch(r"(.*?[A-Za-z)\]])(\d{1,2}|[+-])", text)
    if not m or len(comps) < 2:
        return [(text, "")]
    tail = len(m.group(2))
    lead_comps, tail_comps = comps[:-tail], comps[-tail:]
    if not lead_comps:
        return [(text, "")]
    lt = min(c[1] for c in lead_comps); lb = max(c[1] + c[3] for c in lead_comps)
    tt = min(c[1] for c in tail_comps); tb = max(c[1] + c[3] for c in tail_comps)
    lh, th = lb - lt, tb - tt
    if th > 0.85 * lh:
        return [(text, "")]
    if tb > lb + 0.12 * lh:
        return [(m.group(1), ""), (m.group(2), "sub")]
    if tt < lt - 0.12 * lh:
        return [(m.group(1), ""), (m.group(2), "sup")]
    return [(text, "")]


def _main_extent(runs, comps, iy0, iy1):
    if len(runs) == 2 and runs[1][1]:
        lead = comps[:-len(runs[1][0])]
        return min(c[1] for c in lead), max(c[1] + c[3] for c in lead)
    return iy0, iy1


# ------------------------------------------------------------------- writing it --
def _esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def svg_text(labels) -> str:
    """<text> elements for the labels (same pixel space as the traced SVG)."""
    out = []
    for lb in labels:
        w = ' font-weight="bold"' if lb.bold else ""
        spans = []
        for t, kind in lb.runs:
            if kind == "sub":
                spans.append(f'<tspan font-size="{lb.size * 0.62:.1f}" dy="{lb.size * 0.22:.1f}">{_esc(t)}</tspan>')
            elif kind == "sup":
                spans.append(f'<tspan font-size="{lb.size * 0.62:.1f}" dy="{-lb.size * 0.36:.1f}">{_esc(t)}</tspan>')
            else:
                spans.append(_esc(t))
        out.append(f'<text x="{lb.x:.1f}" y="{lb.baseline:.1f}" font-family="{FONT}, Times, serif" '
                   f'font-size="{lb.size:.1f}"{w} fill="#{lb.color}" textLength="{lb.width:.1f}" '
                   f'lengthAdjust="spacingAndGlyphs">{"".join(spans)}</text>')
    return "".join(out)


def add_to_svg(svg: str, labels) -> str:
    if not labels:
        return svg
    return svg.replace("</svg>", svg_text(labels) + "</svg>", 1)


def parse_svg_text(svg: str):
    """Labels back from an SVG written by add_to_svg (used by the PPT builder)."""
    labels = []
    for m in re.finditer(r"<text\b([^>]*)>(.*?)</text>", svg, re.S):
        a = m.group(1)

        def g(name, d=None):
            r = re.search(rf'\b{name}="([^"]*)"', a)
            return r.group(1) if r else d
        runs = []
        for sm in re.finditer(r"<tspan\b([^>]*)>(.*?)</tspan>|([^<]+)", m.group(2)):
            if sm.group(3):
                runs.append((_unesc(sm.group(3)), ""))
            else:
                dy = re.search(r'dy="([-\d.]+)"', sm.group(1))
                runs.append((_unesc(sm.group(2)), "sup" if dy and float(dy.group(1)) < 0 else "sub"))
        labels.append(Label(text="".join(t for t, _ in runs), x=float(g("x", 0)), baseline=float(g("y", 0)),
                            size=float(g("font-size", 12)), width=float(g("textLength", 0) or 0),
                            color=(g("fill", "#000000") or "#000000").lstrip("#").upper(),
                            bold=g("font-weight") == "bold", runs=runs))
    return labels


def _unesc(s):
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&amp;", "&")
