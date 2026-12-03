"""Hangul -> Word with Hangul's own line and page breaks kept (the default): synthetic fixtures only."""
from __future__ import annotations

import zipfile
from pathlib import Path

from lxml import etree

from docx2hwpx import convert
from docx2hwpx import docx_writer as dw
from docx2hwpx import model as M
from docx2hwpx.hwpx_reader import LOCK_TAG, _mark_breaks, _trim_breaks, _unit_slots

FIX = Path(__file__).parent / "fixtures" / "hwpx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
HP_NS = "http://www.hancom.co.kr/hwpml/2011/paragraph"
HP = "{%s}" % HP_NS


def _p(inner: str):
    return etree.fromstring(f'<hp:p xmlns:hp="{HP_NS}">{inner}</hp:p>')


def _lock_kind(r) -> str | None:
    """The kind of a Word-only break run ("line", "page", "column"), else None."""
    ac = r.find(MC + "AlternateContent")
    if ac is None:
        return None
    br = ac.find(f"{MC}Choice/{W}br")
    if br is None:
        return None
    assert len(ac.find(MC + "Fallback")) == 0  # Hangul's DOCX import takes the empty fallback
    return br.get(W + "type") or "line"


def _word_lines(p) -> list[str]:
    """A Word paragraph's text cut at its Word-only line breaks."""
    lines = [""]
    for r in p.iter(W + "r"):
        if _lock_kind(r):
            lines.append("")
        for t in r.iter(W + "t"):
            lines[-1] += t.text or ""
    return lines


def _hangul_lines(p) -> list[str] | None:
    """A plain-text Hangul paragraph's lines from its own line layout (None: not plain text)."""
    text = ""
    for run in p.findall(HP + "run"):
        for ch in run:
            if ch.tag == HP + "t" and len(ch) == 0:
                text += ch.text or ""
            elif ch.tag != HP + "t":
                return None
    segs = p.findall(f"{HP}linesegarray/{HP}lineseg")
    starts = [int(s.get("textpos")) for s in segs]
    return [text[a:b] for a, b in zip(starts, starts[1:] + [len(text)])]


def test_text_positions_count_like_hangul():
    p = _p('<hp:run><hp:t>가나<hp:tab/>다\U0001F600라</hp:t><hp:ctrl><hp:a/><hp:b/></hp:ctrl><hp:t>마</hp:t></hp:run>')
    slots = _unit_slots(p)
    # a character is 1 (2 past the BMP), a tab 8, each control 8
    assert [pos for pos, _, _ in slots] == [0, 1, 2, 10, 11, 13, 14, 22, 30]
    assert _unit_slots(_p('<hp:run><hp:t>가<hp:markpenBegin/>나</hp:t></hp:run>')) is None


def test_marks_go_in_front_of_each_line_start():
    p = _p('<hp:run><hp:t>가나 다라 마바</hp:t></hp:run><hp:run><hp:pic/><hp:t>사</hp:t></hp:run>')
    assert _mark_breaks(p, {3: "line", 6: "page", 8: "line"})
    t = p.find(f"{HP}run/{HP}t")
    assert t.text == "가나 " and [m.get("kind") for m in t] == ["line", "page"]
    assert [m.tail for m in t] == ["다라 ", "마바"]
    pic = p.find(f"{HP}run/{HP}pic")
    assert pic.getprevious().tag == LOCK_TAG  # a line that starts with a picture


def test_line_starts_that_do_not_fit_the_text_are_left_alone():
    p = _p('<hp:run><hp:t>Word wrap</hp:t></hp:run>')
    before = etree.tostring(p)
    assert not _mark_breaks(p, {2: "line"})  # inside a Latin word: written for some other text
    assert not _mark_breaks(p, {40: "line"})  # past the end
    assert not _mark_breaks(p, {0: "line"})
    assert etree.tostring(p) == before
    assert _mark_breaks(p, {5: "line"})


def test_breaks_at_a_paragraph_edge_are_dropped():
    rpr: dict = {}
    items = [M.LockBreak("page", rpr), M.Text("a", rpr), M.LockBreak("line", rpr), M.LockBreak("page", rpr),
             M.Text("b", rpr), M.LockBreak("line", rpr), M.Bookmark("x")]
    assert _trim_breaks(items) == "page"
    assert [type(i).__name__ for i in items] == ["Text", "LockBreak", "Text", "Bookmark"]
    assert items[1].kind == "page"


def test_word_gets_hangul_lines_and_hangul_reads_none_of_them(tmp_path):
    r = convert(FIX / "s1_text.hwpx", tmp_path / "on.docx")
    assert r.ok, r.error
    assert "hangul_breaks" in [loss.feature for loss in r.losses]
    doc = etree.fromstring(zipfile.ZipFile(r.output).read("word/document.xml"))
    word = {"".join(lines): lines for lines in (_word_lines(p) for p in doc.iter(W + "p"))}
    sec = etree.fromstring(zipfile.ZipFile(FIX / "s1_text.hwpx").read("Contents/section0.xml"))
    checked = 0
    for p in sec.iter(HP + "p"):
        lines = _hangul_lines(p)
        if lines and len(lines) > 1 and "".join(lines) in word:
            assert word["".join(lines)] == lines
            checked += 1
    assert checked >= 5
    for run in doc.iter(W + "r"):
        if _lock_kind(run):  # the break run keeps the line's character size: no taller line
            assert run.find(f"{W}rPr/{W}sz") is not None


def test_page_starts_become_word_only_page_breaks(tmp_path, monkeypatch):
    monkeypatch.setattr(dw, "LOCK_PAGE_MODE", "hard")  # s5's page starts follow a table: hybrid leaves them
    r = convert(FIX / "s5_mixed.hwpx", tmp_path / "on.docx")
    doc = etree.fromstring(zipfile.ZipFile(r.output).read("word/document.xml"))
    before = [ac for ac in doc.iter(MC + "AlternateContent") if ac.find(f"{MC}Choice/{W}pageBreakBefore") is not None]
    breaks = [run for run in doc.iter(W + "r") if _lock_kind(run) in ("page", "column")]
    assert before or breaks
    for ac in before:
        assert len(ac.find(MC + "Fallback")) == 0 and ac.getparent().tag == W + "pPr"


def test_reflow_writes_no_breaks(tmp_path):
    r = convert(FIX / "s1_text.hwpx", tmp_path / "off.docx", keep_hangul_breaks=False)
    assert r.ok and "hangul_breaks" not in [loss.feature for loss in r.losses]
    doc = etree.fromstring(zipfile.ZipFile(r.output).read("word/document.xml"))
    assert not any(_lock_kind(run) for run in doc.iter(W + "r"))
    assert next(doc.iter(MC + "AlternateContent"), None) is None or all(
        ac.find(f"{MC}Choice/{W}pageBreakBefore") is None for ac in doc.iter(MC + "AlternateContent"))


def _para(text: str = "x", **ppr) -> M.Paragraph:
    return M.Paragraph(ppr=dict(ppr, _locked=True), mark_rpr={}, items=[M.Text(text, {})])


def test_page_breaks_only_after_a_page_of_text():
    after_text = _para(_page_lock="page")
    after_table = _para(_page_lock="page")
    pic = _para()
    pic.items.append(M.Image(data=b"", fmt="png", cx=1, cy=1, rpr={}))
    split = _para()
    split.items += [M.LockBreak("page", {}), M.Text("y", {})]
    blocks = [_para(), after_text, M.Table(grid=[100], rows=[]), after_table, pic, split]
    dw._demote_risky_pages(blocks)
    assert not after_text.ppr.get("_page_soft")  # a page of text: Word breaks where Hangul did
    assert after_table.ppr.get("_page_soft")  # a table may come out taller in Word: no forced break
    assert split.items[1].kind == "line"  # a page holding a picture: the line break stays, the page break goes


def test_soft_chains_keep_each_hangul_page_together():
    a, b, c = _para(), _para(), _para(_page_lock="page")
    dw._soft_keeps([a, b, c])
    assert a.ppr.get("_soft_next") and not b.ppr.get("_soft_next")  # b ends its Hangul page
    assert a.ppr.get("_soft_lines") and c.ppr.get("_soft_lines")


def test_kept_lines_are_a_little_narrower_and_the_page_a_little_longer_in_word_only():
    from docx2hwpx.losses import LossLog

    para = _para("가나 다라", _page_lock="page")
    para.items.insert(1, M.LockBreak("line", {}))
    doc_model = M.Document(sections=[M.Section(blocks=[_para(), para])])
    data = dw.DocxWriter(doc_model, LossLog(), keep_breaks=True).write()
    doc = etree.fromstring(zipfile.ZipFile(__import__("io").BytesIO(data)).read("word/document.xml"))
    runs = [r for r in doc.iter(W + "r") if r.find(f"{W}t") is not None]
    for r in runs:  # Word reads the narrower spacing, Hangul's DOCX import the original
        ac = r.find(f"{W}rPr/{MC}AlternateContent")
        assert int(ac.find(f"{MC}Choice/{W}spacing").get(W + "val")) == dw.LOCK_CHAR_SLACK
        assert int(ac.find(f"{MC}Fallback/{W}spacing").get(W + "val")) == 0
    mar = doc.find(f".//{W}sectPr/{MC}AlternateContent")
    word = int(mar.find(f"{MC}Choice/{W}pgMar").get(W + "bottom"))
    assert word == int(mar.find(f"{MC}Fallback/{W}pgMar").get(W + "bottom")) - dw.LOCK_BOTTOM_SLACK
    plain = dw.DocxWriter(M.Document(sections=[M.Section(blocks=[_para()])]), LossLog(), keep_breaks=False).write()
    assert b"AlternateContent" not in zipfile.ZipFile(__import__("io").BytesIO(plain)).read("word/document.xml")
