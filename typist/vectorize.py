"""Image to Vector: trace PNG / JPG figures into vector shapes, fully offline (no API).

Tracing is done by VTracer (pip package ``vtracer``, prebuilt wheels for Windows/Linux).
Outputs:
  * SVG                       - one per image
  * PPTX                      - one slide per image, the figure as native PowerPoint shapes
                                (editable, sharp at any size, copy-paste into Word works too)
  * DOCX                      - every figure as an SVG picture (Word 2016 / 365) with a PNG fallback
Text labels in the figure (A, B, N, S, B1 ...) are not traced: they are read offline and written
back as real text (SVG <text>, editable PPT text boxes). See typist/figtext.py.

style: "color"  - keeps the colours (a small clean palette, JPG noise removed)
       "bw"     - black line drawing (best for pen / pencil diagrams)
background: "remove" - the paper / board colour becomes transparent, so the figure sits on any slide
            "keep"   - keep it
"""
from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from PIL import Image, ImageChops, ImageFilter, ImageOps

from typist import figtext

MAX_SIDE = 2400      # bigger photos are scaled down (tracing time grows fast)
MIN_SIDE = 1000      # small screenshots are scaled up first: smoother curves
COLORS = 16          # palette size in colour mode


# ------------------------------------------------------------------ image prep --
def _load(path) -> Image.Image:
    im = Image.open(path)
    im = ImageOps.exif_transpose(im)
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
        im = Image.alpha_composite(bg, im)
    im = im.convert("RGB")
    side = max(im.size)
    if side > MAX_SIDE:
        k = MAX_SIDE / side
    elif side < MIN_SIDE:
        k = min(MIN_SIDE / side, 3)
    else:
        k = 1
    if k != 1:
        im = im.resize((max(1, round(im.width * k)), max(1, round(im.height * k))), Image.LANCZOS)
    return im


def _border_colour(im: Image.Image):
    """Most common colour along the image edges = paper / board colour."""
    w, h = im.size
    px = im.load()
    seen = {}
    step = max(1, (w + h) // 400)
    for x in range(0, w, step):
        for y in (0, h - 1):
            seen[px[x, y]] = seen.get(px[x, y], 0) + 1
    for y in range(0, h, step):
        for x in (0, w - 1):
            seen[px[x, y]] = seen.get(px[x, y], 0) + 1
    return max(seen, key=seen.get)


def _otsu(gray: Image.Image) -> int:
    hist = gray.histogram()
    total = sum(hist)
    s_all = sum(i * c for i, c in enumerate(hist))
    s_b = w_b = 0
    best, thr = -1.0, 128
    for t in range(256):
        w_b += hist[t]
        if not w_b:
            continue
        w_f = total - w_b
        if not w_f:
            break
        s_b += t * hist[t]
        m_b, m_f = s_b / w_b, (s_all - s_b) / w_f
        between = w_b * w_f * (m_b - m_f) ** 2
        if between > best:
            best, thr = between, t
    return thr


def prepare(path, style="color", background="remove"):
    """-> (RGBA image ready for tracing, flat preview image used as the Word fallback)."""
    return prepare_image(_load(path), style, background)


def prepare_image(im: Image.Image, style="color", background="remove"):
    if style == "bw":
        g = ImageOps.autocontrast(im.convert("L").filter(ImageFilter.MedianFilter(3)), cutoff=1)
        t = _otsu(g)
        mask = g.point(lambda v: 255 if v <= t else 0)          # dark ink
        if _border_colour(mask.convert("RGB"))[0] == 255:         # light lines on a dark board
            mask = ImageOps.invert(mask)
        out = Image.new("RGB", im.size, (255, 255, 255))        # binary tracing needs plain black on white
        out.paste((0, 0, 0), mask=mask)
        fallback = Image.new("RGBA", im.size, (0, 0, 0, 0) if background == "remove" else (255, 255, 255, 255))
        fallback.paste((0, 0, 0, 255), mask=mask)
        return out, fallback
    flat = im.filter(ImageFilter.MedianFilter(3))
    flat = flat.quantize(COLORS, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE).convert("RGB")
    flat = flat.filter(ImageFilter.ModeFilter(3))                # clean the speckles left by JPG noise
    out = flat.convert("RGBA")
    if background == "remove":
        diff = ImageChops.difference(flat, Image.new("RGB", flat.size, _border_colour(flat)))
        r, g, b = diff.split()
        far = ImageChops.lighter(ImageChops.lighter(r, g), b)       # biggest channel gap to the paper colour
        out.putalpha(far.point(lambda v: 255 if v > 40 else 0))
    return out, out


# ---------------------------------------------------------------------- tracing --
def _vtracer():
    try:
        import vtracer
    except ImportError as e:  # pragma: no cover
        raise RuntimeError("Image to Vector is not set up on this computer yet. Please contact Ashique Sir.") from e
    return vtracer


def trace(img: Image.Image, style="color") -> str:
    """RGBA image -> SVG text."""
    vt = _vtracer()
    buf = io.BytesIO()
    img.save(buf, "PNG")
    data = buf.getvalue()
    common = dict(hierarchical="cutout",   # real holes, so a removed background stays see-through
                  mode="spline", filter_speckle=4, corner_threshold=60,
                  length_threshold=4.0, max_iterations=10, splice_threshold=45, path_precision=2)
    if hasattr(vt, "Config"):           # vtracer 1.x
        cfg = vt.Config(clustering="binary" if style == "bw" else "color-cluster",
                        color_precision=6, layer_difference=16, **common)
        return vt.convert_bytes(data, cfg, "png")
    return vt.convert_raw_image_to_svg(  # vtracer 0.6
        data, img_format="png", colormode="binary" if style == "bw" else "color",
        color_precision=6, layer_difference=16, **common)


# ------------------------------------------------------------------ SVG parsing --
_NUM = re.compile(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")
_TOK = re.compile(r"[MmLlHhVvCcSsQqTtZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def _parse_d(d: str, dx=0.0, dy=0.0):
    """SVG path data -> list of subpaths; each = list of ('M',(x,y)) / ('L',(x,y)) / ('C',p1,p2,p3) / ('Z',)."""
    toks = _TOK.findall(d)
    i, cmd = 0, None
    x = y = sx = sy = 0.0
    lastc = None
    subs, cur = [], []

    def num():
        nonlocal i
        v = float(toks[i]); i += 1
        return v

    while i < len(toks):
        t = toks[i]
        if t.isalpha():
            cmd = t; i += 1
            if cmd in "Zz":
                if cur:
                    cur.append(("Z",)); subs.append(cur); cur = []
                x, y = sx, sy
                lastc = None
                continue
        elif cmd is None:
            i += 1; continue
        rel = cmd.islower()
        c = cmd.upper()
        ox, oy = (x, y) if rel else (0.0, 0.0)
        if c == "M":
            if cur:
                subs.append(cur)
            x, y = ox + num(), oy + num()
            sx, sy = x, y
            cur = [("M", (x, y))]
            cmd = "l" if rel else "L"     # extra pairs after M are line-to
            lastc = None
        elif c == "L":
            x, y = ox + num(), oy + num(); cur.append(("L", (x, y))); lastc = None
        elif c == "H":
            x = ox + num(); cur.append(("L", (x, y))); lastc = None
        elif c == "V":
            y = oy + num(); cur.append(("L", (x, y))); lastc = None
        elif c == "C":
            p1 = (ox + num(), oy + num()); p2 = (ox + num(), oy + num()); p3 = (ox + num(), oy + num())
            cur.append(("C", p1, p2, p3)); x, y = p3; lastc = p2
        elif c == "S":
            p1 = (2 * x - lastc[0], 2 * y - lastc[1]) if lastc else (x, y)
            p2 = (ox + num(), oy + num()); p3 = (ox + num(), oy + num())
            cur.append(("C", p1, p2, p3)); x, y = p3; lastc = p2
        elif c == "Q":
            q = (ox + num(), oy + num()); p3 = (ox + num(), oy + num())
            p1 = (x + 2 / 3 * (q[0] - x), y + 2 / 3 * (q[1] - y))
            p2 = (p3[0] + 2 / 3 * (q[0] - p3[0]), p3[1] + 2 / 3 * (q[1] - p3[1]))
            cur.append(("C", p1, p2, p3)); x, y = p3; lastc = None
        else:   # T or anything unexpected: treat as a line to its last pair
            x, y = ox + num(), oy + num(); cur.append(("L", (x, y))); lastc = None
    if cur:
        subs.append(cur)
    if dx or dy:
        subs = [[(s[0],) + tuple((p[0] + dx, p[1] + dy) for p in s[1:]) for s in sub] for sub in subs]
    return subs


def parse_svg(svg: str):
    """-> (width, height, [(hex colour, subpaths), ...]) in paint order."""
    m = re.search(r"<svg[^>]*\bwidth=\"([\d.]+)[^\"]*\"[^>]*\bheight=\"([\d.]+)", svg)
    w, h = (float(m.group(1)), float(m.group(2))) if m else (1000.0, 1000.0)
    shapes = []
    for tag in re.findall(r"<path\b[^>]*>", svg):
        d = re.search(r'\bd="([^"]*)"', tag)
        if not d:
            continue
        fill = re.search(r'\bfill="#?([0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})"', tag)
        col = (fill.group(1) if fill else "000000").upper()
        if len(col) == 3:
            col = "".join(ch * 2 for ch in col)
        tr = re.search(r'translate\(\s*([-\d.eE+]+)[ ,]+([-\d.eE+]+)\s*\)', tag)
        dx, dy = (float(tr.group(1)), float(tr.group(2))) if tr else (0.0, 0.0)
        subs = _parse_d(d.group(1), dx, dy)
        if subs:
            shapes.append((col, subs))
    return w, h, shapes


def svg_with_size(svg: str) -> str:
    """Add a viewBox so the SVG scales cleanly when resized in Word / PPT / browsers."""
    m = re.search(r"<svg\b([^>]*)>", svg)
    if m and "viewBox" not in m.group(1):
        w = re.search(r'width="([\d.]+)', m.group(1)); h = re.search(r'height="([\d.]+)', m.group(1))
        if w and h:
            svg = svg.replace(m.group(0), m.group(0)[:-1] + f' viewBox="0 0 {w.group(1)} {h.group(1)}">', 1)
    return svg


# ----------------------------------------------------------------- PowerPoint --
EMU_IN = 914400
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _shapes_xml(w, h, shapes, left, top, scale, first_id, name):
    """Group of native custom-geometry shapes (one per traced colour region)."""
    out, sid = [], first_id
    k = 100   # geometry units per pixel (keeps 2 decimal places of the trace)
    for col, subs in shapes:
        pts = [p for sub in subs for s in sub for p in s[1:]]
        if not pts:
            continue
        x0 = min(p[0] for p in pts); y0 = min(p[1] for p in pts)
        x1 = max(p[0] for p in pts); y1 = max(p[1] for p in pts)
        gw, gh = max(1, round((x1 - x0) * k)), max(1, round((y1 - y0) * k))

        def P(p):
            return f'<a:pt x="{round((p[0] - x0) * k)}" y="{round((p[1] - y0) * k)}"/>'
        body = []
        for sub in subs:
            for s in sub:
                if s[0] == "M":
                    body.append(f"<a:moveTo>{P(s[1])}</a:moveTo>")
                elif s[0] == "L":
                    body.append(f"<a:lnTo>{P(s[1])}</a:lnTo>")
                elif s[0] == "C":
                    body.append(f"<a:cubicBezTo>{P(s[1])}{P(s[2])}{P(s[3])}</a:cubicBezTo>")
                else:
                    body.append("<a:close/>")
        sid += 1
        out.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="Vector {sid - first_id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{left + round(x0 * scale)}" y="{top + round(y0 * scale)}"/>'
            f'<a:ext cx="{max(1, round((x1 - x0) * scale))}" cy="{max(1, round((y1 - y0) * scale))}"/></a:xfrm>'
            f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
            f'<a:pathLst><a:path w="{gw}" h="{gh}">{"".join(body)}</a:path></a:pathLst></a:custGeom>'
            f'<a:solidFill><a:srgbClr val="{col}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>')
    gw_emu, gh_emu = round(w * scale), round(h * scale)
    return (f'<p:grpSp xmlns:p="{NS_P}" xmlns:a="{NS_A}"><p:nvGrpSpPr><p:cNvPr id="{first_id}" name="{name}"/>'
            f'<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="{left}" y="{top}"/>'
            f'<a:ext cx="{gw_emu}" cy="{gh_emu}"/><a:chOff x="{left}" y="{top}"/><a:chExt cx="{gw_emu}" cy="{gh_emu}"/>'
            f'</a:xfrm></p:grpSpPr>{"".join(out)}</p:grpSp>'), sid


def _text_xml(lb, left, top, scale, sid):
    """Editable PowerPoint text box for one label, its baseline where the label was."""
    from xml.sax.saxutils import escape
    sz = max(100, round(lb.size * scale / 12700 * 100))          # hundredths of a point
    asc = 0.891 * lb.size                                         # Times New Roman ascent, em
    x = left + round(lb.x * scale)
    y = top + round((lb.baseline - asc) * scale)
    cx = round(max(lb.width, lb.size) * scale * 1.6)
    cy = round(lb.size * 1.25 * scale)
    b = ' b="1"' if lb.bold else ""
    runs = "".join(
        f'<a:r><a:rPr lang="en-US" sz="{sz}"{b} dirty="0"{" baseline=" + chr(34) + ("-25000" if k == "sub" else "30000") + chr(34) if k else ""}>'
        f'<a:solidFill><a:srgbClr val="{lb.color}"/></a:solidFill>'
        f'<a:latin typeface="{figtext.FONT}"/><a:cs typeface="{figtext.FONT}"/></a:rPr><a:t>{escape(t)}</a:t></a:r>'
        for t, k in lb.runs)
    return (f'<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}"><p:nvSpPr><p:cNvPr id="{sid}" name="Text {escape(lb.text)}"/>'
            f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
            f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr>'
            f'<a:lstStyle/><a:p><a:pPr><a:lnSpc><a:spcPct val="100000"/></a:lnSpc></a:pPr>{runs}</a:p></p:txBody></p:sp>')


def build_pptx(items, out, slide_w_in=13.333, slide_h_in=7.5):
    """items = [(title, svg text, dark slide?)] -> one slide per figure, figure centred, native shapes."""
    from lxml import etree
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Emu

    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(round(slide_w_in * EMU_IN)), Emu(round(slide_h_in * EMU_IN))
    blank = prs.slide_layouts[6]
    margin = round(0.3 * EMU_IN)
    for title, svg, dark in items:
        w, h, shapes = parse_svg(svg)
        slide = prs.slides.add_slide(blank)
        if dark:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = RGBColor(0, 0, 0)
        aw, ah = prs.slide_width - 2 * margin, prs.slide_height - 2 * margin
        scale = min(aw / w, ah / h)
        left = round((prs.slide_width - w * scale) / 2)
        top = round((prs.slide_height - h * scale) / 2)
        xml, last = _shapes_xml(w, h, shapes, left, top, scale, 2, (title or "Figure")[:60].replace('"', "'").replace("&", "and").replace("<", "").replace(">", ""))
        slide.shapes._spTree.append(etree.fromstring(xml))
        for n, lb in enumerate(figtext.parse_svg_text(svg), last + 1):
            slide.shapes._spTree.append(etree.fromstring(_text_xml(lb, left, top, scale, n)))
    prs.save(out)


# ----------------------------------------------------------------------- Word --
SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
NS_SVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"


def build_docx(items, out):
    """items = [(title, svg text, fallback PIL image)] -> A4 document, one figure after another."""
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from docx.oxml.ns import qn
    from docx.shared import Cm
    from lxml import etree

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(1.27)
    max_w, max_h = Cm(21 - 2.54), Cm(29.7 - 2.54 - 1.5)
    for n, (title, svg, fallback) in enumerate(items, 1):
        w, h, _ = parse_svg(svg)
        width = max_w
        if width * h / w > max_h:
            width = int(max_h * w / h)
        png = io.BytesIO()
        fb = Image.new("RGBA", fallback.size, (255, 255, 255, 255))
        fb.alpha_composite(fallback.convert("RGBA"))
        fb.convert("RGB").save(png, "PNG")
        png.seek(0)
        doc.add_picture(png, width=width)
        part = Part(PackURI(f"/word/media/vector{n}.svg"), "image/svg+xml", svg.encode("utf-8"), doc.part.package)
        rid = doc.part.relate_to(part, RT.IMAGE)
        blip = doc.paragraphs[-1]._p.findall(".//" + qn("a:blip"))[-1]
        ext = etree.SubElement(etree.SubElement(blip, qn("a:extLst")), qn("a:ext"))
        ext.set("uri", SVG_EXT)
        sb = etree.SubElement(ext, f"{{{NS_SVG}}}svgBlip", nsmap={"asvg": NS_SVG})
        sb.set(qn("r:embed"), rid)
    doc.save(out)


# -------------------------------------------------------------------- the task --
def convert(files, outdir, style="color", background="remove", progress=lambda t: None, read_text=True):
    """files = [(original name, path on disk)] -> dict of what was written in outdir."""
    outdir = Path(outdir)
    items = []
    for i, (name, path) in enumerate(files, 1):
        progress(f"Tracing image {i} of {len(files)}" if len(files) > 1 else "Tracing the image")
        try:
            im = _load(path)
        except OSError as e:
            raise ValueError(f"{name}: this image could not be opened. Please check the file and upload it again.") from e
        # text labels: read offline, wiped from the picture, written back as real text
        labels, clean = figtext.find(im, _border_colour(im)) if read_text else ([], im)
        img, _ = prepare_image(clean, style, background)
        _, fallback = prepare_image(im, style, background)     # Word's PNG fallback keeps the text
        svg = trace(img, style)
        if style == "bw" and background == "keep":
            svg = re.sub(r"(<svg\b[^>]*>)", r'\1<rect width="100%" height="100%" fill="#FFFFFF"/>', svg, count=1)
        svg = svg_with_size(figtext.add_to_svg(svg, labels))
        if "<path" not in svg and not labels:
            raise ValueError(f"{name}: nothing to trace was found in this image.")
        r, g, b = _border_colour(im.resize((200, 200)))
        dark = style == "color" and background == "remove" and 0.299 * r + 0.587 * g + 0.114 * b < 90
        items.append((Path(name).stem, svg, fallback, dark))   # dark = traced from a black board
    progress("Building the PPT and Word files")
    made = {}
    if len(items) == 1:
        (outdir / "vector.svg").write_text(items[0][1], encoding="utf-8")
        made["svg"] = True
    else:
        with zipfile.ZipFile(outdir / "vectors.zip", "w", zipfile.ZIP_DEFLATED) as z:
            used = set()
            for i, (stem, svg, *_) in enumerate(items, 1):
                fn = f"{stem or 'figure'}.svg"
                if fn.lower() in used:
                    fn = f"{stem or 'figure'} ({i}).svg"
                used.add(fn.lower())
                z.writestr(fn, svg)
        made["svgzip"] = True
    build_pptx([(t, s, dk) for t, s, _, dk in items], outdir / "vector.pptx")
    made["vppt"] = True
    build_docx([(t, s, fb) for t, s, fb, _ in items], outdir / "vector.docx")
    made["vdocx"] = True
    return made

