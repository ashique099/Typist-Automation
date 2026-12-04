"""Offline tests: no API key needed (the vision call is replaced by a fixture)."""
import io
import json
import time
import zipfile
from pathlib import Path

import pytest

HERE = Path(__file__).parent
PARTS = json.loads((HERE / "sample_parts.json").read_text(encoding="utf-8"))


def _doc_xml(path):
    return zipfile.ZipFile(path).read("word/document.xml").decode()


def test_render_house_style(tmp_path):
    from typist.convert import build_docx
    out = build_docx(PARTS, tmp_path / "n.docx")
    xml = _doc_xml(out)
    assert xml.count("ठोस अवस्था (Solid State)") == 1          # title once for same chapter
    assert "<m:oMath" in xml and "<wpg:wgp>" in xml              # equations + vector figure
    assert "<w:tbl>" not in xml                                  # no tables
    assert 'w:num="2"' in xml                                    # two columns
    assert "अज्ञात block" in xml                                 # unknown block kept as para


def test_pdf_pages(tmp_path):
    import pymupdf
    from typist.pages import pdf_pages
    doc = pymupdf.open()
    doc.new_page(width=960, height=540).insert_text((50, 50), "slide")
    doc.save(tmp_path / "a.pdf")
    imgs = pdf_pages(str(tmp_path / "a.pdf"))
    assert len(imgs) == 1 and imgs[0][:2] == b"\xff\xd8"


def test_pdf_pages_without_pymupdf(tmp_path, monkeypatch):
    from PIL import Image
    import typist.pages as pg
    imgs = [Image.new("RGB", (1920, 1080), c) for c in ("white", "black")]
    imgs[0].save(tmp_path / "s.pdf", save_all=True, append_images=imgs[1:])
    monkeypatch.setattr(pg, "pymupdf", None)
    out = pg.pdf_pages(str(tmp_path / "s.pdf"))
    assert len(out) == 2 and out[0][:2] == b"\xff\xd8"
    assert Image.open(io.BytesIO(out[0])).size == (1600, 900)
    assert len(pg.pdf_pages((tmp_path / "s.pdf").read_bytes())) == 2


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("DATA_DIR", str(tmp_path))
    monkeypatch.setenv("ANTHROPIC_API_KEY", "test-key")
    import importlib
    import typist.transcribe as tr
    calls = iter(PARTS)
    monkeypatch.setattr(tr, "transcribe_pdf_pages",
                        lambda images, ctx, progress=None, label="": (lambda p: (p["chapter_title"], p["blocks"]))(next(calls)))
    import typist.mcq as mq
    monkeypatch.setattr(mq, "generate_mcqs", lambda parts, n, **k: [
        {"q": f"प्रश्न {i} $H_2O$?", "options": ["a", "b", "c", "d"], "answer": 1 + i % 4, "solution": ""}
        for i in range(n)])
    import web.app as appmod
    importlib.reload(appmod)
    from fastapi.testclient import TestClient
    with TestClient(appmod.app) as c:
        yield c


def _pdf_bytes():
    import pymupdf
    doc = pymupdf.open()
    doc.new_page()
    return doc.tobytes()


def _wait(c, jid):
    for _ in range(150):
        m = c.get(f"/api/jobs/{jid}").json()
        if m["status"] in ("done", "failed"):
            return m
        time.sleep(0.1)
    return m


def test_web_flow(client, tmp_path):
    c = client
    # first visit -> create the admin
    assert c.get("/", follow_redirects=False).headers["location"] == "/setup"
    r = c.post("/setup", data={"name": "Ashique", "username": "admin", "password": "secret1", "password2": "secret1"},
               follow_redirects=False)
    assert r.status_code == 303 and "ta_admin" in r.cookies and r.headers["location"] == "/admin"
    assert c.get("/admin").status_code == 200
    # the typist site has its own login; the admin panel button is gone
    assert c.get("/", follow_redirects=False).headers["location"] == "/login"
    c.post("/login", data={"username": "admin", "password": "secret1"})
    assert "Panel PDF to Notes DOCX" in c.get("/").text and "Admin panel" not in c.get("/").text and "Disha Online Solution" in c.get("/").text
    assert c.get("/static/disha-logo.png").content[:4] == b"\x89PNG"
    assert c.get("/static/../app.py").status_code == 404
    assert c.get("/setup", follow_redirects=False).headers["location"] == "/login"
    # admin adds a typist
    assert c.post("/api/admin/users", data={"username": "rahul", "name": "Rahul", "password": "abc123"}).status_code == 200
    assert c.post("/api/admin/users", data={"username": "rahul", "name": "X", "password": "abc123"}).status_code == 400
    c.get("/logout"); c.get("/admin/logout")
    assert c.get("/admin", follow_redirects=False).headers["location"] == "/admin/login"
    assert c.post("/api/jobs", data={"task": "ppt"}, files=[("files", ("a.docx", b"PK"))]).status_code == 401
    assert "error" in c.post("/login", data={"username": "rahul", "password": "nope"},
                             follow_redirects=False).headers["location"]
    c.post("/login", data={"username": "Rahul", "password": "abc123"})
    me = c.get("/api/me").json()
    assert me["user"]["name"] == "Rahul" and me["user"]["role"] == "typist" and me["api_key"]
    assert c.get("/api/admin/users").status_code == 403
    assert c.get("/admin", follow_redirects=False).headers["location"] == "/admin/login"
    # typist passwords never open the admin panel
    assert "error" in c.post("/admin/login", data={"username": "rahul", "password": "abc123"},
                             follow_redirects=False).headers["location"]
    assert c.get("/api/admin/users").status_code == 403

    # 1. PDFs -> notes
    r = c.post("/api/jobs", data={"task": "notes"},
               files=[("files", ("Part-1.pdf", _pdf_bytes())), ("files", ("Part-2.pdf", _pdf_bytes()))])
    m = _wait(c, r.json()["id"])
    assert m["status"] == "done", m
    assert [d["kind"] for d in m["downloads"]] == ["notes"] and m["by_name"] == "Rahul" and m["pages"] == 2
    d = c.get(f"/api/jobs/{m['id']}/download?kind=notes")
    assert d.status_code == 200 and d.content[:2] == b"PK" and "Solid" in d.headers["content-disposition"]
    assert c.get(f"/api/jobs/{m['id']}/download?kind=ppt").status_code == 404
    notes = d.content
    assert c.post("/api/jobs", data={"task": "notes"}, files=[("files", ("x.pdf", b"not a pdf"))]).status_code == 400

    # 2. DOCX -> PPT (no API)
    r = c.post("/api/jobs", data={"task": "ppt"}, files=[("files", ("Notes.docx", notes))])
    m = _wait(c, r.json()["id"])
    assert m["status"] == "done", m
    p = c.get(f"/api/jobs/{m['id']}/download?kind=ppt")
    assert p.status_code == 200 and p.content[:2] == b"PK"
    assert c.post("/api/jobs", data={"task": "ppt"}, files=[("files", ("a.pdf", _pdf_bytes()))]).status_code == 400

    # 3. PPT / DOCX -> MCQ test
    r = c.post("/api/jobs", data={"task": "test", "mcq_count": "8"}, files=[("files", ("Deck.pptx", p.content))])
    m = _wait(c, r.json()["id"])
    assert m["status"] == "done" and m["mcqs"] == 8, m
    t = c.get(f"/api/jobs/{m['id']}/download?kind=test")
    assert t.status_code == 200 and "MCQ%20Test" in t.headers["content-disposition"]
    assert c.get(f"/api/jobs/{m['id']}/download?kind=objective").status_code == 200

    # history filters
    h = c.get("/api/jobs?task=ppt").json()
    assert h["total"] == 1 and h["jobs"][0]["task"] == "ppt"
    assert c.get("/api/jobs?q=Deck").json()["total"] == 1

    # admin sees everyone's work and the month's spend; budget blocks AI jobs
    c.get("/logout")
    c.post("/login", data={"username": "admin", "password": "secret1"})  # typist site: own jobs only
    assert c.get("/api/admin/users").status_code == 403
    assert c.get("/api/jobs?scope=all").json()["total"] == 0
    r = c.post("/admin/login", data={"username": "admin", "password": "secret1"}, follow_redirects=False)
    assert r.headers["location"] == "/admin"
    c.headers["X-Panel"] = "admin"
    assert c.get("/api/jobs?scope=all").json()["total"] == 3
    assert c.get("/api/jobs?scope=mine").json()["total"] == 0
    assert c.get("/api/admin/settings").json()["month"]["jobs"] == 3
    assert next(u for u in c.get("/api/admin/users").json() if u["username"] == "rahul")["jobs"] == 3
    # admin panel
    assert c.get("/admin").status_code == 200
    o = c.get("/api/admin/overview").json()
    assert o["month"]["jobs"] == 3 and o["today"]["jobs"] == 3 and len(o["series"]) == 30
    assert o["series"][-1]["jobs"] == 3 and {t["task"] for t in o["by_tool"]} == {"notes", "ppt", "test"}
    rid = next(u for u in o["users"] if u["username"] == "rahul")["id"]
    assert c.get(f"/api/jobs?scope=all&user={rid}").json()["total"] == 3
    import time as _t
    assert c.get(f"/api/jobs?scope=all&month={_t.strftime('%Y-%m')}").json()["total"] == 3
    assert c.get("/api/jobs?scope=all&month=2001-01").json()["total"] == 0
    csv = c.get("/api/admin/jobs.csv?task=notes")
    assert csv.status_code == 200 and csv.text.count("\n") == 2 and "Rahul" in csv.text
    c.post(f"/api/admin/users/{rid}", data={"name": "Rahul K"})
    assert any(u["name"] == "Rahul K" and u["all_jobs"] == 3 for u in c.get("/api/admin/users").json())
    me_id = c.get("/api/me").json()["user"]["id"]
    assert c.post(f"/api/admin/users/{me_id}", data={"active": "0"}).status_code == 400
    jid = h["jobs"][0]["id"]
    assert c.post(f"/api/admin/jobs/{jid}/retry").status_code == 400  # not failed
    assert c.post(f"/api/admin/jobs/{jid}/delete").status_code == 200
    assert c.get(f"/api/jobs/{jid}").json()["downloads"] == []
    c.post("/api/admin/settings", data={"monthly_budget_inr": "0"})
    r = c.post("/api/jobs", data={"task": "notes"}, files=[("files", ("a.pdf", _pdf_bytes()))])
    assert r.status_code == 400 and "Ashique Sir" in r.json()["detail"] and "budget" not in r.json()["detail"].lower()
    import web.app as appmod
    assert "Claude" not in appmod.typist_error("ANTHROPIC_API_KEY is not set") and "Ashique Sir" in appmod.typist_error("anthropic.RateLimitError 429")
    assert appmod.typist_error("PDF is password protected") == "PDF is password protected"
    # an empty Anthropic balance is not "this month's limit": typists get "unavailable", admin gets the real reason
    import anthropic, httpx2 as httpx
    req = httpx.Request("POST", "https://api.anthropic.com/v1/messages")
    low = anthropic.BadRequestError("Your credit balance is too low to access the Anthropic API. Please go to Plans & Billing to upgrade or purchase credits.",
                                    response=httpx.Response(400, request=req), body=None)
    admin_msg = appmod.api_problem(low)
    assert "no credits" in admin_msg and "console.anthropic.com" in admin_msg
    typist_msg = appmod.typist_error(admin_msg)
    assert "limit" not in typist_msg and "Ashique Sir" in typist_msg and "Claude" not in typist_msg
    bad = anthropic.AuthenticationError("invalid x-api-key", response=httpx.Response(401, request=req), body=None)
    assert "rejected" in appmod.api_problem(bad) and appmod.api_problem(ValueError("x")) is None
    r = c.post("/api/jobs", data={"task": "ppt"}, files=[("files", ("Notes.docx", notes))])
    assert r.status_code == 200  # PPT costs nothing, so it still runs
    # notices: admin writes, typists see only switched-on ones
    assert c.post("/api/admin/notices", data={"title": " "}).status_code == 400
    nid = c.post("/api/admin/notices", data={"title": "Office closed Monday", "body": "- **Holiday**", "color": "red"}).json()["id"]
    c.post("/api/admin/notices", data={"title": "Draft", "visible": "0"})
    del c.headers["X-Panel"]
    assert [n["title"] for n in c.get("/api/notices").json()] == ["Office closed Monday"]
    c.headers["X-Panel"] = "admin"
    c.post(f"/api/admin/notices/{nid}/toggle")
    assert c.get("/api/notices").json() == []
    assert len(c.get("/api/admin/notices").json()) == 2
    c.post(f"/api/admin/notices/{nid}/delete")
    assert len(c.get("/api/admin/notices").json()) == 1
    # API key from the admin panel: saved on the server, shown masked, removable
    assert c.post("/api/admin/apikey", data={"key": "hello"}).status_code == 400
    key = "sk-ant-api03-" + "x" * 30 + "ab12"
    r = c.post("/api/admin/apikey", data={"key": key}).json()
    assert r["api"]["set"] and r["api"]["source"] == "admin panel" and key not in str(r) and r["api"]["masked"].endswith("ab12")
    assert key not in c.get("/api/admin/settings").text
    c.post("/api/admin/apikey/delete")
    assert c.get("/api/admin/settings").json()["api"]["source"] != "admin panel"


def test_docx_round_trip(tmp_path):
    from typist.convert import build_docx
    from typist.reader import docx_blocks
    build_docx(PARTS, tmp_path / "n.docx")
    title, blocks = docx_blocks(tmp_path / "n.docx")
    assert title == "ठोस अवस्था (Solid State)"
    orig = [b for p in PARTS for b in p["blocks"] if b.get("type") == "figure"]
    figs = [b for b in blocks if b["type"] == "figure"]
    assert len(figs) == len(orig) and figs[0]["shapes"] == orig[0]["shapes"]
    assert any(b["type"] == "h1" for b in blocks) and any("$" in (b.get("text") or "") for b in blocks)


def test_ppt_deck(tmp_path):
    from pptx import Presentation
    from typist.pptkit import render_deck
    out = render_deck(PARTS, tmp_path / "d.pptx")
    prs = Presentation(out)
    assert len(prs.slides) >= 3
    text = " ".join(sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
    assert "ठोस अवस्था (Solid State)" in text and "उदाहरण" in text


def test_plain_ppt_rules(tmp_path):
    """Plain PPT: 40 x 22.504 in, black, Utsaah 120, MCQ question green, fractions as equations."""
    import zipfile
    from pptx import Presentation
    from typist.plainppt import render_plain_deck, unicode_math
    from typist.reader import pptx_blocks
    parts = [{"chapter_title": "Test", "blocks": [
        {"type": "h1", "text": "घनत्व"}, {"type": "para", "text": "सूत्र $d=\\frac{ZM}{a^3 N_A}$ और $SO_4^{2-}$ है।"},
        {"type": "item", "marker": "1.", "text": "प्रश्न का पाठ?"},
        {"type": "item", "marker": "(A)", "text": "4"}, {"type": "item", "marker": "(B)", "text": "6"},
        {"type": "para", "text": "लंबा पाठ " * 400}]}]
    out = render_plain_deck(parts, tmp_path / "p.pptx")
    prs = Presentation(out)
    assert (prs.slide_width, prs.slide_height) == (36576000, 20577175)
    assert len(prs.slides) >= 5  # long paragraph continued on more slides
    xml = "".join(zipfile.ZipFile(out).read(f).decode() for f in zipfile.ZipFile(out).namelist()
                  if f.startswith("ppt/slides/slide"))
    assert 'typeface="Utsaah"' in xml and 'sz="12000"' in xml and '<a:srgbClr val="000000"/>' in xml
    assert "a14:m" in xml and "<m:f>" in xml and "mc:Fallback" in xml      # native equation
    assert unicode_math("SO_4^{2-}") == "SO₄²⁻"
    assert 'baseline="-25000"' in xml and 'baseline="30000"' in xml   # scripts as raised / lowered runs
    q = xml[xml.index("प्रश्न का पाठ") - 400: xml.index("प्रश्न का पाठ")]
    assert "00FF00" in q                                                     # MCQ question green
    _, blocks = pptx_blocks(out)
    assert any("\\frac" in b["text"] for b in blocks)                       # reader sees the equation


def test_template_deck(tmp_path):
    from pptx import Presentation
    from typist.pptkit import render_template_deck
    tpl = tmp_path / "tpl.pptx"
    p = Presentation()
    p.slides.add_slide(p.slide_layouts[1])  # existing slides must be dropped
    p.save(tpl)
    out = render_template_deck(PARTS, tmp_path / "t.pptx", str(tpl))
    prs = Presentation(out)
    text = " ".join(sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
    assert "ठोस (Solid) :-" in text and "Hg" in text


def test_mcq_docx(tmp_path):
    from docx import Document
    from typist.mcq import balance_answers, write_mcq_docx
    qs = balance_answers([{"q": f"Q{i} $NaCl$", "options": ["w", "x", "y", "z"], "answer": 1} for i in range(8)])
    assert sorted(q["answer"] for q in qs) == [1, 1, 2, 2, 3, 3, 4, 4]
    assert all(q["options"][q["answer"] - 1] == "w" for q in qs)
    d = Document(write_mcq_docx(qs, tmp_path / "t.docx"))
    assert len(d.tables) == 8
    assert [r.cells[0].text for r in d.tables[0].rows] == [
        "Question", "Type", "Option", "Option", "Option", "Option", "Answer", "Solution", "Positive Marks",
        "Negative Marks"]
    assert d.tables[0].rows[1].cells[1].text == "Multiple Choice"


def test_docx_mcq_lines(tmp_path):
    """MCQ notes typed by hand: options split by line breaks or on one line, markers split
    across bold runs, and '(C) दोनों (A) तथा (B)' must stay one option."""
    from docx import Document
    from docx.shared import RGBColor
    from typist.reader import docx_blocks
    d = Document()
    r = d.add_paragraph().add_run("2. आवेश का विमा होता है [2020A]"); r.bold = True; r.font.color.rgb = RGBColor(0xC0, 0, 0)
    p = d.add_paragraph()
    for t in ["(", "A)", " ", "AT"]:
        p.add_run(t).bold = True
    p.add_run().add_break()
    p.add_run("(B) AT2(C) A")
    p = d.add_paragraph()
    for t in ["(", "D", ")", " दोनों (", "A", ") तथा (", "B", ")"]:
        p.add_run(t).bold = True
    d.save(tmp_path / "m.docx")
    _, blocks = docx_blocks(str(tmp_path / "m.docx"))
    assert blocks == [{"type": "mcq", "q": "2. आवेश का विमा होता है [2020A]", "letters": list("ABCD"),
                       "options": ["AT", "AT2", "A", "दोनों (A) तथा (B)"], "correct": [0, 3]}]


def test_plain_ppt_colours(tmp_path):
    """Colours chosen on the DOCX to PPT page: background, question, options and the bold (right) option."""
    from pptx import Presentation
    from typist.plainppt import render_plain_deck, theme
    assert theme({"question": "#ff0000", "topic": "bad", "nope": "00FF00"})["question"] == "FF0000"
    assert theme({"topic": "bad"})["topic"] == "FFFF00"
    parts = [{"chapter_title": "T", "blocks": [
        {"type": "mcq", "q": "1. प्रश्न?", "letters": list("ABCD"), "options": ["a", "b", "c", "d"], "correct": [1]}]}]
    out = render_plain_deck(parts, tmp_path / "c.pptx", colors={"background": "002060", "question": "FF0000",
                                                                "option": "C0C0C0", "answer": "00FF00"})
    s = Presentation(out).slides[1]
    assert str(s.background.fill.fore_color.rgb) == "002060"
    runs = [[str(r.font.color.rgb) for r in p.runs] for sh in s.shapes for p in sh.text_frame.paragraphs]
    assert runs[0][0] == "FF0000" and set(runs[1]) == {"C0C0C0"} and set(runs[2]) == {"00FF00"}


def test_sections_and_subjective(tmp_path):
    """Like the team's decks: a 'वस्तुनिष्ट प्रश्न' heading becomes a card slide, a numbered question
    without options gets its own slide, and 'उत्तर:-' is a label."""
    from docx import Document
    from docx.shared import RGBColor
    from typist.reader import docx_blocks
    from typist.plainppt import render_plain_deck
    from pptx import Presentation
    d = Document()
    for t in ["वस्तुनिष्ट प्रश्न: -", "4. विऔद्योगीकरण से क्या तात्पर्य है ? [2022AII]"]:
        r = d.add_paragraph().add_run(t); r.bold = True; r.font.color.rgb = RGBColor(0xC0, 0, 0)
    d.add_paragraph("उत्तर:- कुटीर उद्योग बंद हो गए।")
    d.save(tmp_path / "s.docx")
    _, blocks = docx_blocks(str(tmp_path / "s.docx"))
    assert [b["type"] for b in blocks] == ["section", "sq", "para"]
    prs = Presentation(render_plain_deck([{"chapter_title": "", "blocks": blocks}], tmp_path / "s.pptx"))
    assert len(prs.slides) == 2
    texts = [sh.text_frame.text for sh in prs.slides[1].shapes if sh.has_text_frame][0]
    assert texts.startswith("4. विऔद्योगीकरण") and "उत्तर:-" in texts


def test_plain_ppt_markup_and_shaping():
    from typist.plainppt import atoms, heal
    ats = atoms("**iii. वैश्य** – कुछ **गलत")
    assert all("**" not in a[0] for a in ats)
    healed = heal([("उत्तर क", "FFFFFF", True, ""), ("ुंजी", "FFFFFF", False, "")])
    assert not healed[1][0].startswith("ु")


def test_class_ppt(tmp_path):
    """Class PPT (Crash Course design): cards, band, green sub-topics, magenta labels, lists, H₂O."""
    import docx
    from docx.shared import RGBColor as DRGB
    from pptx import Presentation
    from typist.reader import read_parts
    from typist.classppt import render_class_deck, chem

    doc = docx.Document()
    def para(text, red=False):
        r = doc.add_paragraph().add_run(text)
        if red:
            r.font.color.rgb = DRGB(0xEE, 0, 0)
    para("अध्याय 1: रासायनिक अभिक्रियाएँ", True)
    para("भौतिक और रासायनिक परिवर्तन", True)
    para("(क) भौतिक परिवर्तन", True)
    para("ऐसा परिवर्तन जिसमें कोई नया पदार्थ नहीं बनता।")
    para("उदाहरण:")
    for t in ("बर्फ का पिघलना।", "जल का भाप बनना।"):
        doc.add_paragraph(t, style="List Number")
    para("रासायनिक समीकरण", True)
    para("उदाहरण 1:\n2Mg + O2 → 2MgO")
    src = tmp_path / "n.docx"
    doc.save(src)
    out = tmp_path / "c.pptx"
    render_class_deck(read_parts([("n.docx", str(src))]), str(out), head={"subject": "CHEMISTRY"})
    prs = Presentation(str(out))
    xml = "".join(s._element.xml for s in prs.slides)
    texts = [" ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame) for s in prs.slides]
    assert "अध्याय 1: रासायनिक अभिक्रियाएँ" in texts[0] and "CRASH COURSE" not in texts[0]   # card, no band
    assert "भौतिक और रासायनिक परिवर्तन" in texts[1]                                       # topic with sub-topics -> card
    assert "CRASH COURSE" in texts[2] and "CHEMISTRY" in texts[2] and "(क) भौतिक परिवर्तन :-" in texts[2]
    assert "i. बर्फ" in texts[2] and "ii. जल" in texts[2]
    assert "▪ रासायनिक समीकरण :-" in " ".join(texts) and "2MgO" in " ".join(texts) and 'baseline="-25000"' in xml
    assert 'val="FF00FF"' in xml and 'val="00FF00"' in xml
    assert chem("Al2(SO4)3 + 2H2O") == "Al₂(SO₄)₃ + 2H₂O"


def test_vector_text_labels(tmp_path):
    """Figure labels come back as real text (SVG <text>, PPT text boxes), not traced shapes."""
    pytest.importorskip("vtracer")
    from PIL import Image, ImageDraw, ImageFont
    from typist import figtext, vectorize
    if not figtext.available():
        pytest.skip("offline text reader not installed")
    im = Image.new("RGB", (900, 600), "white")
    d = ImageDraw.Draw(im)
    d.rectangle((200, 150, 700, 450), outline="black", width=6)
    font = ImageFont.load_default(size=72)
    d.text((110, 90), "A", fill="black", font=font)
    d.text((730, 90), "B", fill="black", font=font)
    src = tmp_path / "fig.png"
    im.save(src)
    vectorize.convert([("fig.png", src)], tmp_path)
    svg = (tmp_path / "vector.svg").read_text(encoding="utf-8")
    labels = figtext.parse_svg_text(svg)
    assert {lb.text for lb in labels} >= {"A", "B"}
    from pptx import Presentation
    texts = [sh.text_frame.text for sh in Presentation(tmp_path / "vector.pptx").slides[0].shapes if sh.has_text_frame]
    assert "A" in texts and "B" in texts


def test_vector_label_scripts():
    from typist import figtext
    comps = [(0, 0, 40, 60, 900), (44, 30, 20, 40, 300)]         # big B, smaller lower 1
    assert figtext._scripts("B1", comps, 0, 70) == [("B", ""), ("1", "sub")]
    svg = '<svg width="10" height="10">' + figtext.svg_text([figtext.Label(
        "R2", 1, 9, 8, 6, runs=[("R", ""), ("2", "sub")])]) + "</svg>"
    back = figtext.parse_svg_text(svg)[0]
    assert back.text == "R2" and back.runs == [("R", ""), ("2", "sub")]
