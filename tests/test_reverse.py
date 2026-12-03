# -*- coding: utf-8 -*-
"""Hangul -> Word: every synthetic .hwpx (and its .hwp copy, both saved by desktop Hangul) converts into a
valid .docx that keeps the text in order and carries tables, notes, page numbers, sections, pictures,
links and lists; what Word cannot hold is reported; Hangul files are never written."""
from __future__ import annotations

import io
import re
import shutil
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from docx2hwpx import convert
from docx2hwpx.core import direction_for

FIX = Path(__file__).parent / "fixtures"
HWPX = FIX / "hwpx"
HWP = FIX / "hwp"
STEMS = sorted(p.stem for p in HWPX.glob("*.hwpx"))
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SKIP_STORIES = {"header", "footer", "footNote", "endNote"}


def L(tag) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def hwpx_body_text(path: Path) -> str:
    """Body text of an .hwpx in document order (headers, footers and notes left out)."""
    z = zipfile.ZipFile(path)
    secs = sorted((n for n in z.namelist() if re.match(r"Contents/section\d+\.xml", n)),
                  key=lambda n: int(re.search(r"(\d+)", n).group(1)))
    out = []
    for n in secs:
        for t in etree.fromstring(z.read(n)).iter():
            if L(t.tag) != "t" or any(L(a.tag) in SKIP_STORIES for a in t.iterancestors()):
                continue
            out.append(t.text or "")
            out.extend(c.tail or "" for c in t)
    return _norm("".join(out))


def docx_body_text(z: zipfile.ZipFile) -> str:
    root = etree.fromstring(z.read("word/document.xml"))
    return _norm("".join(t.text or "" for t in root.iter(W + "t")))


def _norm(s: str) -> str:
    return re.sub(r"\s+", "", s)


def xml(z: zipfile.ZipFile, name: str):
    return etree.fromstring(z.read(name))


@pytest.fixture(scope="module")
def converted(tmp_path_factory):
    out = tmp_path_factory.mktemp("reverse")
    results = {}
    for stem in STEMS:
        for kind, folder, ext in (("hwpx", HWPX, ".hwpx"), ("hwp", HWP, ".hwp")):
            src = folder / (stem + ext)
            before = src.read_bytes()
            steps = []
            r = convert(src, out / f"{stem}-{kind}.docx", progress=lambda f, t: steps.append((f, t)))
            assert src.read_bytes() == before, "the source must never change"
            results[(stem, kind)] = (r, steps)
    return results


# ---------------------------------------------------------------------------- every fixture
@pytest.mark.parametrize("kind", ["hwpx", "hwp"])
@pytest.mark.parametrize("stem", STEMS)
def test_fixture_converts_to_valid_package(converted, stem, kind):
    r, steps = converted[(stem, kind)]
    assert r.ok, r.error
    assert r.output.suffix == ".docx" and r.output.exists()
    assert steps and steps[-1][0] == 1.0 and all(re.search(r"[가-힣]", t) for _, t in steps)
    z = zipfile.ZipFile(r.output)
    assert z.testzip() is None
    names = set(z.namelist())
    assert {"[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/_rels/document.xml.rels",
            "word/styles.xml", "word/settings.xml"} <= names
    for n in names:  # every XML part parses, and every relationship target exists
        if n.endswith((".xml", ".rels")):
            xml(z, n)
    ct = xml(z, "[Content_Types].xml")
    overrides = {o.get("PartName") for o in ct if L(o.tag) == "Override"}
    for n in names:
        if n.startswith("word/") and n.endswith(".xml"):
            assert "/" + n in overrides, n
    for rels in (n for n in names if n.endswith(".rels") and n.startswith("word/")):
        for rel in xml(z, rels):
            if rel.get("TargetMode") == "External":
                continue
            target = (rels.split("_rels/")[0] + rel.get("Target")).replace("word/../", "")
            assert target in names, (rels, target)
    body = xml(z, "word/document.xml").find(W + "body")
    assert body[-1].tag == W + "sectPr"
    for tc in body.iter(W + "tc"):  # Word needs a paragraph at the end of every cell
        assert tc[-1].tag == W + "p"
    kids = list(body)
    for a, b in zip(kids, kids[1:]):  # two tables in a row would merge in Word
        assert not (a.tag == W + "tbl" and b.tag == W + "tbl")


@pytest.mark.parametrize("kind", ["hwpx", "hwp"])
@pytest.mark.parametrize("stem", STEMS)
def test_text_is_kept_in_order(converted, stem, kind):
    r, _ = converted[(stem, kind)]
    z = zipfile.ZipFile(r.output)
    assert docx_body_text(z) == hwpx_body_text(HWPX / f"{stem}.hwpx")


@pytest.mark.parametrize("stem", STEMS)
def test_hwp_and_hwpx_give_the_same_document(converted, stem):
    a = zipfile.ZipFile(converted[(stem, "hwpx")][0].output)
    b = zipfile.ZipFile(converted[(stem, "hwp")][0].output)
    assert docx_body_text(a) == docx_body_text(b)
    shape = lambda z: [L(e.tag) for e in xml(z, "word/document.xml").iter() if L(e.tag) in  # noqa: E731
                       ("p", "tbl", "tr", "tc", "drawing", "footnoteReference", "hyperlink", "sectPr")]
    assert shape(a) == shape(b)


# ---------------------------------------------------------------------------- features
def test_s1_character_and_paragraph_formats(converted):
    z = zipfile.ZipFile(converted[("s1_text", "hwpx")][0].output)
    doc = xml(z, "word/document.xml")
    rprs = list(doc.iter(W + "rPr"))
    has = lambda tag: any(r.find(W + tag) is not None for r in rprs)  # noqa: E731
    for tag in ("b", "i", "u", "strike", "color", "sz", "rFonts", "vertAlign", "shd"):
        assert has(tag), tag
    jcs = {e.get(W + "val") for e in doc.iter(W + "jc")}
    assert {"center", "right"} <= jcs
    spacing = [e for e in doc.iter(W + "spacing") if e.get(W + "line")]
    assert spacing and all(e.get(W + "lineRule") in ("auto", "exact", "atLeast") for e in spacing)
    styles = xml(z, "word/styles.xml")
    assert styles.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rFonts") is not None
    assert styles.find(f"{W}style[@{W}styleId='Normal']") is not None


def test_s2_lists(converted):
    z = zipfile.ZipFile(converted[("s2_list", "hwpx")][0].output)
    doc = xml(z, "word/document.xml")
    num = xml(z, "word/numbering.xml")
    fmts = {lv.find(W + "numFmt").get(W + "val") for lv in num.iter(W + "lvl")}
    assert "bullet" in fmts and "decimal" in fmts
    used = [p for p in doc.iter(W + "p") if p.find(f"{W}pPr/{W}numPr") is not None]
    assert len(used) >= 8
    nums = {n.get(W + "numId") for n in num.iter(W + "num")}
    assert {p.find(f"{W}pPr/{W}numPr/{W}numId").get(W + "val") for p in used} <= nums
    hanging = [p for p in used if p.find(f"{W}pPr/{W}ind").get(W + "hanging")]
    assert hanging, "Hangul's negative indent becomes Word's hanging indent"


def test_s3_tables(converted):
    z = zipfile.ZipFile(converted[("s3_table", "hwpx")][0].output)
    body = xml(z, "word/document.xml").find(W + "body")
    top = body.findall(W + "tbl")
    assert len(top) == 3
    nested = [t for t in body.iter(W + "tbl") if t.getparent().tag == W + "tc"]
    assert len(nested) == 1
    first = top[0]
    grid = [int(g.get(W + "w")) for g in first.find(W + "tblGrid")]
    rows = first.findall(W + "tr")
    assert len(grid) == 4 and len(rows) == 5
    for tr in rows:  # every row fills the grid
        assert sum(int(tc.find(f"{W}tcPr/{W}gridSpan").get(W + "val")) if tc.find(f"{W}tcPr/{W}gridSpan") is not None
                   else 1 for tc in tr.findall(W + "tc")) == len(grid)
    spans = [tc for tc in first.iter(W + "tc") if tc.find(f"{W}tcPr/{W}gridSpan") is not None]
    vm = [tc.find(f"{W}tcPr/{W}vMerge") for tc in first.iter(W + "tc") if tc.find(f"{W}tcPr/{W}vMerge") is not None]
    assert spans and any(v.get(W + "val") == "restart" for v in vm) and any(v.get(W + "val") is None for v in vm)
    fills = [s for s in first.iter(W + "shd") if s.get(W + "fill") not in (None, "auto", "FFFFFF")]
    assert fills
    borders = list(body.iter(W + "tcBorders"))
    assert borders and any(b.get(W + "val") == "nil" for tb in borders for b in tb)  # a borderless table


def test_s4_page_features(converted):
    z = zipfile.ZipFile(converted[("s4_page", "hwpx")][0].output)
    doc = xml(z, "word/document.xml")
    sects = list(doc.iter(W + "sectPr"))
    assert len(sects) == 3
    assert sects[1].find(W + "pgSz").get(W + "orient") == "landscape"
    w_, h_ = (int(sects[1].find(W + "pgSz").get(W + a)) for a in ("w", "h"))
    assert w_ > h_
    assert sects[2].find(W + "cols").get(W + "num") == "2"
    m = sects[0].find(W + "pgMar")
    assert int(m.get(W + "top")) > int(m.get(W + "header")) > 0  # Hangul's top margin + header height
    rels = {r.get("Id"): r.get("Target") for r in xml(z, "word/_rels/document.xml.rels")}
    hdr = sects[0].find(W + "headerReference")
    ftr = sects[0].find(W + "footerReference")
    assert hdr is not None and ftr is not None
    footer = xml(z, "word/" + rels[ftr.get(f"{{{R_NS}}}id")])
    instr = [f.get(W + "instr") for f in footer.iter(W + "fldSimple")]
    assert any("PAGE" in i for i in instr)
    header = xml(z, "word/" + rels[hdr.get(f"{{{R_NS}}}id")])
    assert "".join(t.text or "" for t in header.iter(W + "t")).strip()
    notes = xml(z, "word/footnotes.xml")
    real = [n for n in notes.findall(W + "footnote") if n.get(W + "type") is None]
    assert len(real) == 2
    assert all(n.find(f".//{W}footnoteRef") is not None for n in real)
    assert len(list(doc.iter(W + "footnoteReference"))) == 2
    links = list(doc.iter(W + "hyperlink"))
    assert len(links) == 1
    assert rels[links[0].get(f"{{{R_NS}}}id")].startswith("https://example.com")
    assert len(list(doc.iter(W + "drawing"))) == 1
    assert any(n.startswith("word/media/") for n in z.namelist())


def test_s5_mixed(converted):
    z = zipfile.ZipFile(converted[("s5_mixed", "hwpx")][0].output)
    doc = xml(z, "word/document.xml")
    assert len(list(doc.iter(W + "tbl"))) == 1
    assert len(list(doc.iter(W + "drawing"))) == 1
    assert doc.find(f".//{W}footerReference") is not None
    assert "word/numbering.xml" in z.namelist()
    r, _ = converted[("s5_mixed", "hwpx")]
    assert [loss.feature for loss in r.losses] == ["hangul_breaks"]  # the notice that Hangul's breaks are kept


# ---------------------------------------------------------------------------- losses
def _patched_hwpx(tmp_path: Path, extra_runs: str) -> Path:
    """s1 with extra runs appended to its last paragraph."""
    src = HWPX / "s1_text.hwpx"
    dst = tmp_path / "patched.hwpx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "Contents/section0.xml":
                text = data.decode("utf-8")
                i = text.rindex("<hp:linesegarray>")
                text = text[:i] + extra_runs + text[i:]
                data = text.encode("utf-8")
            zout.writestr(info, data)
    return dst


def test_unsupported_hangul_features_are_reported_and_text_kept(tmp_path):
    extra = (
        '<hp:run charPrIDRef="0"><hp:equation id="9" textWrap="TOP_AND_BOTTOM" baseUnit="1000">'
        '<hp:sz width="1000" height="1000"/><hp:pos treatAsChar="1"/>'
        '<hp:script>{a+b} over {c+d}</hp:script></hp:equation></hp:run>'
        '<hp:run charPrIDRef="0"><hp:ellipse id="10"><hp:sz width="1000" height="1000"/>'
        '<hp:pos treatAsChar="0"/></hp:ellipse></hp:run>'
        '<hp:run charPrIDRef="0"><hp:rect id="11"><hp:sz width="9000" height="3000"/><hp:pos treatAsChar="0"/>'
        '<hp:drawText><hp:subList><hp:p paraPrIDRef="0"><hp:run charPrIDRef="0"><hp:t>글상자안글</hp:t></hp:run>'
        '</hp:p></hp:subList></hp:drawText></hp:rect></hp:run>'
        '<hp:run charPrIDRef="0"><hp:ctrl><hp:fieldBegin id="77" type="CLICK_HERE" name=""/></hp:ctrl>'
        '<hp:t>누름틀글</hp:t><hp:ctrl><hp:fieldEnd beginIDRef="77"/></hp:ctrl></hp:run>'
        '<hp:run charPrIDRef="0"><hp:ctrl><hp:fieldBegin id="78" type="MEMO" name="">'
        '<hp:parameters><hp:stringParam name="Author">가상작성자</hp:stringParam></hp:parameters>'
        '<hp:subList><hp:p paraPrIDRef="0"><hp:run charPrIDRef="0"><hp:t>메모내용</hp:t></hp:run></hp:p>'
        '</hp:subList></hp:fieldBegin></hp:ctrl>'
        '<hp:t>메모붙은글</hp:t><hp:ctrl><hp:fieldEnd beginIDRef="78"/></hp:ctrl></hp:run>'
        '<hp:run charPrIDRef="0"><hp:chart id="12"/></hp:run>'
        '<hp:run charPrIDRef="0"><hp:arc id="13"><hp:sz width="1000" height="1000"/><hp:pos treatAsChar="0"/></hp:arc></hp:run>'
    )
    src = _patched_hwpx(tmp_path, extra)
    r = convert(src, tmp_path / "u.docx")
    assert r.ok, r.error
    got = {loss.feature: loss for loss in r.losses}
    assert {"equation_omml", "shape", "click_here", "chart"} <= set(got) and "textbox" not in got
    assert "comment" not in got  # a Hangul memo becomes a Word comment
    assert got["shape"].kind == "dropped" and got["shape"].count == 1  # the arc; ellipse and text box are drawn
    assert all(re.search(r"[가-힣]", loss.label) for loss in r.losses)
    z = zipfile.ZipFile(r.output)
    doc = xml(z, "word/document.xml")
    text = docx_body_text(z)
    for s in ("글상자안글", "누름틀글", "메모붙은글"):
        assert s in text
    comments = xml(z, "word/comments.xml")
    c = comments.find(W + "comment")
    assert c.get(W + "author") == "가상작성자" and "메모내용" in "".join(t.text or "" for t in c.iter(W + "t"))
    assert doc.find(f".//{W}commentRangeStart") is not None and doc.find(f".//{W}commentReference") is not None
    vml = "urn:schemas-microsoft-com:vml"
    assert doc.find(f".//{{{vml}}}oval") is not None and doc.find(f".//{{{vml}}}rect/{{{vml}}}textbox") is not None
    m = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    assert doc.find(f".//{{{m}}}oMath/{{{m}}}f") is not None  # a real Word fraction


# ---------------------------------------------------------------------------- refusals
def _korean(msg: str | None) -> bool:
    return bool(msg) and "\n" not in msg and re.search(r"[가-힣]", msg) is not None


def test_direction_is_picked_from_the_source_suffix():
    assert direction_for("a.docx") == "to_hwpx"
    assert direction_for("a.HWPX") == "to_docx" and direction_for("a.hwp") == "to_docx"
    assert direction_for("a.txt") is None


@pytest.mark.parametrize("out_name", ["x.hwpx", "x.hwp", "x.HWP", "x.txt", "x"])
def test_refuses_hangul_or_mismatched_output(tmp_path, out_name):
    src = tmp_path / "in.hwpx"
    shutil.copy(HWPX / "s1_text.hwpx", src)
    r = convert(src, tmp_path / out_name)
    assert not r.ok and _korean(r.error)
    assert not (tmp_path / out_name).exists()


def test_refuses_existing_output_and_never_touches_source(tmp_path):
    src = tmp_path / "in.hwp"
    shutil.copy(HWP / "s1_text.hwp", src)
    before = src.read_bytes()
    dst = tmp_path / "in.docx"
    dst.write_bytes(b"keep me")
    r = convert(src, dst)
    assert not r.ok and _korean(r.error) and dst.read_bytes() == b"keep me"
    r = convert(src, dst, overwrite=True)
    assert r.ok and dst.read_bytes()[:2] == b"PK"
    r = convert(src, src, overwrite=True)
    assert not r.ok and _korean(r.error)
    assert src.read_bytes() == before
    assert sorted(p.name for p in tmp_path.iterdir()) == ["in.docx", "in.hwp"]


def _docx_bytes() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", "<w:document xmlns:w='%s'/>" % W_NS)
    return buf.getvalue()


@pytest.mark.parametrize("name,payload", [
    ("bad.hwpx", b"plain text, not a hangul file"),
    ("bad.hwpx", b"PK\x03\x04broken zip"),
    ("bad.hwp", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 2048),
    ("bad.hwp", b"HWP Document File" + b"\0" * 100),
    ("word.hwpx", _docx_bytes()),
    ("empty.hwpx", b""),
])
def test_bad_hangul_input_is_a_korean_error(tmp_path, name, payload):
    src = tmp_path / name
    src.write_bytes(payload)
    r = convert(src, tmp_path / "out.docx")
    assert not r.ok and _korean(r.error)
    assert not (tmp_path / "out.docx").exists()


def test_encrypted_hwpx_is_refused(tmp_path):
    src = tmp_path / "locked.hwpx"
    with zipfile.ZipFile(HWPX / "s1_text.hwpx") as zin, zipfile.ZipFile(src, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "META-INF/manifest.xml":
                data = b'<manifest><file-entry><encryption-data/></file-entry></manifest>'
            zout.writestr(info, data)
    r = convert(src, tmp_path / "locked.docx")
    assert not r.ok and "암호" in r.error


# ---------------------------------------------------------------------------- equations
@pytest.mark.parametrize("script,tag", [
    ("{a+b} over {c+d}", "f"), ("sqrt {x+1}", "rad"), ("root 3 of {x}", "rad"), ("sum _{i=1} ^{n} i", "nary"),
    ("int _0 ^1 f(x)dx", "nary"), ("LEFT ( x RIGHT )", "d"), ("x^2 + y^2 = r^2", "sSup"), ("a_n", "sSub"),
    ("matrix{a & b # c & d}", "m"), ("cases{x & x>0 # -x & x<0}", "m"), ("bar {AB}", "acc"),
    ("overline{x}", "bar"), ("lim _{x -> inf} {1 over x}", "func"), ("rm sin x", "func"),
])
def test_hangul_equation_becomes_word_math(script, tag):
    from hwpx.equation import eqedit_to_latex

    from docx2hwpx.omml import latex_to_omml

    m = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
    math = latex_to_omml(eqedit_to_latex(script), {"sz": 20})
    assert math.tag == m + "oMath" and math.find(f".//{m}{tag}") is not None


def test_unknown_latex_is_refused():
    from docx2hwpx.omml import latex_to_omml

    with pytest.raises(ValueError):
        latex_to_omml(r"\begin{tikzpicture}x\end{tikzpicture}")
    with pytest.raises(ValueError):
        latex_to_omml(r"\undefinedcommand{x}")
