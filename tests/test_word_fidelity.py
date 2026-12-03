"""Hangul -> Word choices measured in desktop Word: font fallbacks, row heights, cell last lines."""
from __future__ import annotations

import zipfile
from pathlib import Path

from lxml import etree

from docx2hwpx import convert
from docx2hwpx import model as M
from docx2hwpx.docx_writer import _word_row_height
from docx2hwpx.hwpx_reader import _cell_last_line, _cell_text_height
from docx2hwpx.word_fonts import fallback, is_hangul_only, repair_name

FIX = Path(__file__).parent / "fixtures" / "hwpx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _with_faces(tmp_path: Path, faces: dict[str, str]) -> Path:
    """s1 with some font face names replaced in its header."""
    dst = tmp_path / "faces.hwpx"
    with zipfile.ZipFile(FIX / "s1_text.hwpx") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "Contents/header.xml":
                text = data.decode("utf-8")
                for old, new in faces.items():
                    text = text.replace(f'face="{old}"', f'face="{new}"')
                data = text.encode("utf-8")
            zout.writestr(info.filename, data)
    return dst


def test_font_classes_and_name_repair():
    assert fallback("휴먼명조") == ("바탕체", "modern")  # half-size Latin and blanks: a monospaced face
    assert fallback("한양신명조") == ("바탕", "roman")
    assert fallback("한양견고딕") == ("맑은 고딕", "swiss")
    assert fallback("신명 견고딕")[0] == "맑은 고딕"
    assert fallback("바탕") == (None, None) and fallback("맑은 고딕") == (None, None)
    assert fallback("Some Latin Face") == (None, None)
    assert is_hangul_only("휴먼명조") and not is_hangul_only("함초롬바탕") and not is_hangul_only("굴림")
    assert repair_name("바탕".encode("utf-8").decode("cp949")) == "바탕"
    assert repair_name("*" + "한양신명조".encode("cp949").decode("cp932") + "-Identity-H") == "한양신명조"
    assert repair_name("함초롬바탕") == "함초롬바탕"


def test_hangul_only_fonts_get_a_word_fallback(tmp_path):
    src = _with_faces(tmp_path, {"맑은 고딕": "휴먼명조", "돋움": "한양중고딕",
                                 "바탕": "바탕".encode("utf-8").decode("cp949")})
    r = convert(src, tmp_path / "out.docx")
    assert r.ok, r.error
    z = zipfile.ZipFile(r.output)
    table = etree.fromstring(z.read("word/fontTable.xml"))
    fonts = {f.get(W + "name"): f for f in table.iter(W + "font")}
    assert fonts["휴먼명조"].find(W + "altName").get(W + "val") == "바탕체"
    assert fonts["한양중고딕"].find(W + "altName").get(W + "val") == "돋움체"
    assert fonts["한양중고딕"].find(W + "family").get(W + "val") == "modern"
    assert fonts["바탕"].find(W + "altName") is None  # repaired name, a font Word has
    doc = z.read("word/document.xml").decode("utf-8")
    assert 'w:eastAsia="휴먼명조"' in doc  # the run keeps its own font; Word falls back only when missing
    labels = [l.label for l in r.losses]
    assert "글꼴 대체: 휴먼명조 → 바탕체 (워드에 이 글꼴이 없을 때)" in labels
    assert any(l.feature == "font_name_repaired" for l in r.losses)


def test_row_height_leaves_room_for_word_margins_and_border():
    row = M.Row(cells=[M.Cell(blocks=[], borders={"top": ("single", 4, "000000")}),
                       M.Cell(blocks=[], borders={"top": ("single", 9, "000000")}, margins={"top": 50, "bottom": 50})],
                height=1000, height_rule="atLeast")
    # Word draws an "at least" row as trHeight + top/bottom cell margins + top border
    assert _word_row_height(row, {"top": 28, "bottom": 28}) == 1000 - 100 - 22
    row.height_rule = "exact"
    assert _word_row_height(row, {"top": 28, "bottom": 28}) == 1000


def test_one_line_last_paragraph_of_a_cell_takes_its_text_height():
    p = M.Paragraph(ppr={"line": 320, "line_rule": "exact", "line_pct": 160, "_hlines": 1, "_hlast": 200}, mark_rpr={}, items=[])
    _cell_last_line([M.Paragraph(ppr={"line": 320, "line_rule": "exact", "line_pct": 160}, mark_rpr={}, items=[]), p])
    assert p.ppr["line"] == 200
    two = M.Paragraph(ppr={"line": 320, "line_rule": "exact", "line_pct": 160, "_hlines": 2, "_hlast": 200}, mark_rpr={}, items=[])
    _cell_last_line([two])
    assert two.ppr["line"] == 320  # Word may break it elsewhere: keep the pitch


def _tc(segs: list[tuple[int, int]]):
    hp = "http://www.hancom.co.kr/hwpml/2011/paragraph"
    tc = etree.Element(f"{{{hp}}}tc")
    sub = etree.SubElement(tc, f"{{{hp}}}subList")
    p = etree.SubElement(sub, f"{{{hp}}}p")
    lsa = etree.SubElement(p, f"{{{hp}}}linesegarray")
    for pos, size in segs:
        etree.SubElement(lsa, f"{{{hp}}}lineseg", vertpos=str(pos), vertsize=str(size))
    return tc


def test_cell_text_height_from_hangul_lines():
    assert _cell_text_height(_tc([(0, 1000), (1600, 1000)]), {"top": 28, "bottom": 28}) == 2600 + 280
    assert _cell_text_height(_tc([(0, 1000), (30000, 1000), (0, 1000)]), {"top": 0, "bottom": 0}) > 10 ** 6


def test_picture_in_a_drawing_group_keeps_its_drawn_size(tmp_path):
    """A grouped picture has no size of its own: its original size times the group's scale chain."""
    dst = tmp_path / "group.hwpx"
    with zipfile.ZipFile(FIX / "s4_page.hwpx") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "Contents/section0.xml":
                text = data.decode("utf-8")
                i = text.index("<hp:pic ")
                j = text.index("</hp:pic>", i)
                pic = text[i:j]
                pic = pic.replace('<hp:sz width="22677" widthRelTo="ABSOLUTE" height="11338" heightRelTo="ABSOLUTE" protect="0"/>', "")
                pic = pic.replace("</hp:renderingInfo>",
                                  '<hc:scaMatrix e1="0.5" e2="0" e3="0" e4="0" e5="0.25" e6="0"/></hp:renderingInfo>', 1)
                data = (text[:i] + pic + text[j:]).encode("utf-8")
            zout.writestr(info.filename, data)
    r = convert(dst, tmp_path / "group.docx")
    assert r.ok, r.error
    doc = etree.fromstring(zipfile.ZipFile(r.output).read("word/document.xml"))
    ext = next(doc.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"))
    assert (int(ext.get("cx")), int(ext.get("cy"))) == (round(22677 * 0.5) * 127, round(11338 * 0.25) * 127)


def test_letter_spacing_follows_each_glyph_and_blanks_are_hangul_wide():
    from docx2hwpx.docx_writer import _glyph_spacing

    rpr = {"sz": 20, "spacing_pct": (-10, -10), "fonts": {"ascii": "함초롬바탕", "eastAsia": "함초롬바탕"}}
    pieces = _glyph_spacing("가나 ab", rpr)
    # Hangul syllable: 10 % of the 10 pt size; Latin: half of that; blank: half + Hangul's wider blank
    assert pieces == [("가나", -20), (" ", round(-10 + 0.201 * 0.7 * 200)), ("ab", -10)]
    assert _glyph_spacing("가나다", {"sz": 20, "fonts": {"ascii": "함초롬바탕"}}) is None
    assert _glyph_spacing("가 나", {"sz": 20, "fonts": {"ascii": "바탕체"}}) is None  # monospaced blank


def _patched(tmp_path: Path, extra_runs: str, name: str = "patched.hwpx") -> Path:
    """s1 with extra runs appended to its last paragraph."""
    dst = tmp_path / name
    with zipfile.ZipFile(FIX / "s1_text.hwpx") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "Contents/section0.xml":
                text = data.decode("utf-8")
                i = text.rindex("<hp:linesegarray>")
                data = (text[:i] + extra_runs + text[i:]).encode("utf-8")
            zout.writestr(info.filename, data)
    return dst


VML = "{urn:schemas-microsoft-com:vml}"
MCX = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def test_drawings_become_vml_shapes_and_floating_tables_keep_their_place(tmp_path):
    extra = (
        '<hp:run charPrIDRef="0"><hp:ellipse id="20" textWrap="IN_FRONT_OF_TEXT">'
        '<hp:lineShape color="#FF0000" width="50" style="SOLID"/>'
        '<hp:sz width="3000" height="2000"/>'
        '<hp:pos treatAsChar="0" vertRelTo="PAPER" horzRelTo="PAPER" vertAlign="TOP" horzAlign="LEFT" '
        'vertOffset="10000" horzOffset="4294966296"/></hp:ellipse></hp:run>'
        '<hp:run charPrIDRef="0"><hp:container id="21" textWrap="TOP_AND_BOTTOM"><hp:orgSz width="4000" height="2000"/>'
        '<hp:curSz width="2000" height="1000"/>'
        '<hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/>'
        '<hc:scaMatrix e1="0.5" e2="0" e3="0" e4="0" e5="0.5" e6="0"/></hp:renderingInfo>'
        '<hp:rect id="22"><hp:orgSz width="2000" height="2000"/>'
        '<hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="2000" e4="0" e5="1" e6="0"/>'
        '<hc:scaMatrix e1="0.5" e2="0" e3="-1000" e4="0" e5="0.5" e6="0"/></hp:renderingInfo>'
        '<hc:fillBrush><hc:winBrush faceColor="#00FF00" alpha="0"/></hc:fillBrush>'
        '<hp:drawText><hp:subList><hp:p paraPrIDRef="0"><hp:run charPrIDRef="0"><hp:t>묶음글</hp:t></hp:run></hp:p>'
        '</hp:subList><hp:textMargin left="100" right="100" top="100" bottom="100"/></hp:drawText></hp:rect>'
        '<hp:sz width="2000" height="1000"/><hp:pos treatAsChar="1"/></hp:container></hp:run>'
        '<hp:run charPrIDRef="0"><hp:checkBtn caption="선택" value="CHECKED"><hp:formCharPr charPrIDRef="0"/>'
        '<hp:sz width="5000" height="1500"/><hp:pos treatAsChar="1"/></hp:checkBtn></hp:run>'
        '<hp:run charPrIDRef="0"><hp:tbl id="23" textWrap="SQUARE" rowCnt="1" colCnt="1"><hp:sz width="9000" height="1000"/>'
        '<hp:pos treatAsChar="0" vertRelTo="PAPER" horzRelTo="PAPER" vertAlign="TOP" horzAlign="LEFT" '
        'vertOffset="20000" horzOffset="5000"/><hp:outMargin left="500" right="500" top="0" bottom="0"/>'
        '<hp:tr><hp:tc><hp:subList><hp:p paraPrIDRef="0"><hp:run charPrIDRef="0"><hp:t>뜬표</hp:t></hp:run></hp:p>'
        '</hp:subList><hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/>'
        '<hp:cellSz width="9000" height="1000"/></hp:tc></hp:tr></hp:tbl></hp:run>'
    )
    r = convert(_patched(tmp_path, extra), tmp_path / "d.docx")
    assert r.ok, r.error
    got = {l.feature for l in r.losses}
    assert "shape" not in got and "textbox" not in got and "floating_table" not in got
    doc = etree.fromstring(zipfile.ZipFile(r.output).read("word/document.xml"))
    oval = next(doc.iter(VML + "oval"))
    style = dict(kv.split(":", 1) for kv in oval.get("style").split(";"))
    assert style["mso-position-horizontal-relative"] == "page" and style["margin-top"] == "100pt"
    assert style["margin-left"] == "-10pt"  # Hangul's offsets are signed
    assert oval.get("strokecolor") == "#FF0000" and oval.get("strokeweight") == "0.50pt"
    group = next(doc.iter(VML + "group"))
    assert "position" not in group.get("style")  # in the line, like Hangul's treat-as-character group
    rect = group.find(VML + "rect")
    rs = dict(kv.split(":", 1) for kv in rect.get("style").split(";"))
    assert (rs["left"], rs["width"]) == ("1000", "1000")  # 1/100 pt inside the group: scaled and moved
    assert rect.get("fillcolor") == "#00FF00"
    assert "묶음글" in "".join(t.text or "" for t in rect.iter(W + "t"))
    boxes = [r_ for r_ in doc.iter(VML + "rect") if "☑ 선택" in "".join(t.text or "" for t in r_.iter(W + "t"))]
    assert boxes and "width:50.00pt" in boxes[0].get("style")
    tblp = next(doc.iter(W + "tblpPr"))
    assert (tblp.get(W + "vertAnchor"), tblp.get(W + "tblpY"), tblp.get(W + "tblpX")) == ("page", "4000", "1000")
    assert tblp.get(W + "leftFromText") == "100"


def test_word_only_values_sit_in_alternate_content():
    """Word reads mc:Choice (w14), Hangul's DOCX import the mc:Fallback (both measured)."""
    from docx2hwpx.docx_writer import DocxWriter
    from docx2hwpx.losses import LossLog

    cell = M.Cell(blocks=[M.Paragraph(ppr={"line": 200, "line_rule": "exact", "_line_fallback": 320}, mark_rpr={},
                                      items=[M.Text("가 나", {"sz": 20, "spacing": -10, "spacing_pct": (-10, -10),
                                                             "fonts": {"ascii": "함초롬바탕"}})])],
                  borders={"top": ("single", 4, "000000")})
    row = M.Row(cells=[cell], height=1000, height_rule="atLeast")
    sec = M.Section(blocks=[M.Table(grid=[4000], rows=[row], cell_margins={"top": 28, "bottom": 28})])
    data = DocxWriter(M.Document(sections=[sec]), LossLog()).write()
    import io
    doc = etree.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml"))
    tr = next(doc.iter(W + "trPr"))
    ac = tr.find(MCX + "AlternateContent")
    assert ac.find(f"{MCX}Choice/{W}trHeight").get(W + "val") == str(1000 - 56 - 10)
    assert ac.find(f"{MCX}Fallback/{W}trHeight").get(W + "val") == "1000"
    sp = next(doc.iter(W + "pPr")).find(MCX + "AlternateContent")
    assert sp.find(f"{MCX}Choice/{W}spacing").get(W + "line") == "200"
    assert sp.find(f"{MCX}Fallback/{W}spacing").get(W + "line") == "320"
    blank = [r for r in doc.iter(W + "r") if "".join(t.text or "" for t in r.iter(W + "t")) == " "][0]
    rac = blank.find(f"{W}rPr/{MCX}AlternateContent")
    assert int(rac.find(f"{MCX}Choice/{W}spacing").get(W + "val")) > 0
    assert rac.find(f"{MCX}Fallback/{W}spacing").get(W + "val") == "-10"


def test_small_table_in_a_line_of_text_becomes_an_inline_box(tmp_path):
    extra = (
        '<hp:run charPrIDRef="0"><hp:t>쪽 번호 상자 앞글</hp:t>'
        '<hp:tbl id="30" textWrap="TOP_AND_BOTTOM" rowCnt="1" colCnt="1"><hp:sz width="4000" height="2000"/>'
        '<hp:pos treatAsChar="1"/><hp:tr><hp:tc><hp:subList><hp:p paraPrIDRef="0"><hp:run charPrIDRef="0">'
        '<hp:t>상자글</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr colAddr="0" rowAddr="0"/>'
        '<hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="4000" height="2000"/></hp:tc></hp:tr></hp:tbl></hp:run>'
    )
    r = convert(_patched(tmp_path, extra), tmp_path / "b.docx")
    assert r.ok, r.error
    doc = etree.fromstring(zipfile.ZipFile(r.output).read("word/document.xml"))
    para = next(p for p in doc.iter(W + "p") if "쪽 번호 상자 앞글" in "".join(t.text or "" for t in p.iter(W + "t")))
    assert para.find(f".//{W}tbl") is None  # the one-cell table is the box itself
    box = next(para.iter(VML + "rect"))
    assert "width:40.00pt" in box.get("style") and "상자글" in "".join(t.text or "" for t in box.iter(W + "t"))


def test_page_number_restart_on_a_later_page_starts_a_word_section(tmp_path, monkeypatch):
    import docx2hwpx.hwpx_reader as hr

    monkeypatch.setattr(hr, "PAGE_RESTART_SPLIT", True)  # off by default (Hangul reopen), measured on
    dst = tmp_path / "newnum.hwpx"
    seg = '<hp:linesegarray><hp:lineseg textpos="0" vertpos="{}" vertsize="1000" textheight="1000" baseline="850" ' \
          'spacing="600" horzpos="0" horzsize="42520" flags="393216"/></hp:linesegarray>'
    extra = ('<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="1" columnBreak="0" merged="0">'
             '<hp:run charPrIDRef="0"><hp:t>새 쪽 첫 줄</hp:t></hp:run>' + seg.format(0) + '</hp:p>'
             '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
             '<hp:run charPrIDRef="0"><hp:ctrl><hp:newNum num="1" numType="PAGE"/></hp:ctrl><hp:t>번호 다시</hp:t></hp:run>'
             + seg.format(1600) + '</hp:p>')
    with zipfile.ZipFile(FIX / "s1_text.hwpx") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "Contents/section0.xml":
                text = data.decode("utf-8")
                i = text.rindex("</hs:sec>")
                data = (text[:i] + extra + text[i:]).encode("utf-8")
            zout.writestr(info.filename, data)
    r = convert(dst, tmp_path / "n.docx")
    assert r.ok, r.error
    doc = etree.fromstring(zipfile.ZipFile(r.output).read("word/document.xml"))
    sects = list(doc.iter(W + "sectPr"))
    assert len(sects) >= 2
    assert sects[-1].find(W + "pgNumType").get(W + "start") == "1"
    assert sects[-1].find(W + "type").get(W + "val") == "nextPage"
    first_new = next(p for p in doc.iter(W + "p") if "새 쪽 첫 줄" in "".join(t.text or "" for t in p.iter(W + "t")))
    assert first_new.find(f"{W}pPr/{W}pageBreakBefore") is None  # the section break starts the page
