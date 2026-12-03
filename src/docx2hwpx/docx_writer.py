"""Write the intermediate model as a Word .docx (raw OOXML with lxml + zipfile, no python-docx).

The reader (hwpx_reader) leaves Word-ready values in the model; this module only lays them out as
WordprocessingML in schema order (Word refuses a part whose pPr/rPr/tblPr/sectPr children are out of
order). Mapping conventions follow what desktop Hangul writes when it saves a document as .docx
(line spacing percent -> w:line = percent * 2.4 "auto", margins = Hangul margin + header/footer
height, cell margins and borders per cell), so Hangul reopens our file the way it reopens its own.
"""
from __future__ import annotations

import io
import re
import unicodedata
import zipfile
from datetime import datetime, timezone

from lxml import etree

from . import model as M
from .losses import LossLog
from .word_fonts import HANGUL_TTF, fallback, is_hangul_only, space_extra

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
PR_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPS = "{%s}" % WPS_NS
INLINE_DRAWINGML = True
# Hangul's "no overlap" on a floating picture does not stop it lying over other drawings (its own layout
# shows them overlapping); in Word allowOverlap="0" makes Word move the other drawing's anchor line to the
# next page (measured: a page-size background pushed a whole page of text down). Word gets overlap allowed.
KEEP_NO_OVERLAP = False
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
W10_NS = "urn:schemas-microsoft-com:office:word"
NSMAP = {"w": W_NS, "r": R_NS, "wp": WP_NS, "a": A_NS, "pic": PIC_NS, "m": M_NS, "mc": MC_NS, "w14": W14_NS,
         "v": V_NS, "o": O_NS, "w10": W10_NS, "wps": WPS_NS}
MC = "{%s}" % MC_NS
V = "{%s}" % V_NS
O = "{%s}" % O_NS
W10 = "{%s}" % W10_NS
ROW_HEIGHT_MODE = "alt"  # "alt": Word's height as mc:Choice, Hangul's as mc:Fallback; "reduced"/"full" for measuring
W = "{%s}" % W_NS
R = "{%s}" % R_NS
WP = "{%s}" % WP_NS
A = "{%s}" % A_NS
PIC = "{%s}" % PIC_NS
MM = "{%s}" % M_NS

REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CT_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml."
MIME = {"png": "image/png", "jpg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp", "tif": "image/tiff",
        "emf": "image/x-emf", "wmf": "image/x-wmf"}
FIELD_FMT = {"DIGIT": "ARABIC", "ROMAN_CAPITAL": "ROMAN", "ROMAN_SMALL": "roman", "LATIN_CAPITAL": "ALPHABETIC",
             "LATIN_SMALL": "alphabetic", "CIRCLED_DIGIT": "CIRCLENUM"}
TINY = {"line": 20, "line_rule": "exact", "before": 0, "after": 0}


def w(tag: str, attrs: dict | None = None, parent=None):
    """A w: element (attribute names without prefix are w: attributes)."""
    name = tag if tag.startswith("{") else W + tag
    el = etree.SubElement(parent, name) if parent is not None else etree.Element(name, nsmap=NSMAP)
    for k, v in (attrs or {}).items():
        if v is None:
            continue
        el.set(k if k.startswith("{") else W + k, str(v))
    return el


def onoff(parent, tag: str, value: bool | None):
    if value is None:
        return
    el = w(tag, None, parent)
    if not value:
        el.set(W + "val", "0")


class Part:
    """One XML part with its relationships."""

    def __init__(self, name: str, root):
        self.name = name
        self.root = root
        self.rels: list[tuple[str, str, str, bool]] = []  # (rId, type, target, external)

    def rel(self, rtype: str, target: str, external: bool = False) -> str:
        for rid, t, tg, ext in self.rels:
            if t == rtype and tg == target and ext == external:
                return rid
        rid = "rId%d" % (len(self.rels) + 1)
        self.rels.append((rid, rtype, target, external))
        return rid


class DocxWriter:
    def __init__(self, model: M.Document, losses: LossLog, progress=None, keep_breaks: bool = False):
        self.model = model
        self.keep_breaks = keep_breaks  # write the reader's LockBreaks: Hangul's own line and page breaks
        self.losses = losses
        self.progress = progress
        self.media: list[tuple[str, bytes]] = []
        self._media_keys: dict[int, str] = {}
        self.parts: list[Part] = []
        self.footnotes: list = []  # (id, blocks)
        self.endnotes: list = []
        self.comments: dict[int, tuple] = {}  # model cid -> (word id, comment)
        self._comment_ends: set[int] = set()
        self.doc_pr_id = 0
        self.bookmark_id = 0
        self.bookmark_names: set[str] = set()
        self.hf_count = 0
        self._slack = 0  # extra character spacing (twips) in the paragraph being written
        self._scale = 0  # Word-only character width % in the paragraph being written (0: as Hangul's)
        self._done = 0
        self._total = max(1, sum(_count(s.blocks) for s in model.sections))
        self.omml = None

    # ------------------------------------------------------------------ package
    def write(self) -> bytes:
        doc_root = w("document")
        body = w("body", None, doc_root)
        self.main = Part("word/document.xml", doc_root)
        secs = [s for s in self.model.sections]
        for i, sec in enumerate(secs):
            start = len(body)
            self.write_blocks(body, sec.blocks, self.main, story="body")
            sect_pr = self.sect_pr(sec)
            if i == len(secs) - 1:
                _fix_tables(body)
                body.append(sect_pr)
            else:
                last = body[-1] if len(body) > start else None
                if last is None or last.tag != W + "p":
                    last = self.tiny_paragraph(body)
                ppr = last.find(W + "pPr")
                if ppr is None:
                    ppr = w("pPr")
                    last.insert(0, ppr)
                rpr = ppr.find(W + "rPr")
                if rpr is not None:
                    rpr.addnext(sect_pr)
                else:
                    ppr.append(sect_pr)
        _fix_tables(body)
        if len(self._comment_ends) < len(self.comments):  # a memo whose range never closed
            last_p = body.findall(W + "p")[-1] if body.findall(W + "p") else self.tiny_paragraph(body)
            for cid, (wid, _) in self.comments.items():
                if cid not in self._comment_ends:
                    self.write_comment_mark(last_p, M.Comment(cid=cid, start=False), "body")
        self.report(0.9, "Word 문서로 묶는 중")
        return self.package()

    def report(self, frac: float, text: str) -> None:
        if self.progress:
            try:
                self.progress(frac, text)
            except Exception:  # noqa: BLE001
                pass

    def package(self) -> bytes:
        main = self.main
        overrides = {"/word/document.xml": CT_MAIN + "document.main+xml"}
        parts: list[tuple[str, bytes]] = []

        def add(part: Part, ctype: str):
            overrides["/" + part.name] = ctype
            parts.append((part.name, _xml(part.root)))
            if part.rels:
                folder, base = part.name.rsplit("/", 1)
                parts.append((f"{folder}/_rels/{base}.rels", _rels(part.rels)))

        styles = Part("word/styles.xml", self.styles_xml())
        main.rel(REL_BASE + "styles", "styles.xml")
        add(styles, CT_MAIN + "styles+xml")
        settings = Part("word/settings.xml", self.settings_xml())
        main.rel(REL_BASE + "settings", "settings.xml")
        add(settings, CT_MAIN + "settings+xml")
        if self.model.numbering:
            num = Part("word/numbering.xml", self.numbering_xml())
            main.rel(REL_BASE + "numbering", "numbering.xml")
            add(num, CT_MAIN + "numbering+xml")
        for kind, notes in (("footnote", self.footnotes), ("endnote", self.endnotes)):
            if not notes:
                continue
            part = self.notes_part(kind, notes)
            main.rel(REL_BASE + kind + "s", kind + "s.xml")
            add(part, CT_MAIN + kind + "s+xml")
        if self.comments:
            part = self.comments_part()
            main.rel(REL_BASE + "comments", "comments.xml")
            add(part, CT_MAIN + "comments+xml")
        for part in self.parts:  # headers / footers
            kind = "header" if part.root.tag == W + "hdr" else "footer"
            add(part, CT_MAIN + kind + "+xml")
        fonts = Part("word/fontTable.xml", self.font_table_xml())
        main.rel(REL_BASE + "fontTable", "fontTable.xml")
        add(fonts, CT_MAIN + "fontTable+xml")
        parts.insert(0, ("word/document.xml", _xml(main.root)))
        parts.insert(1, ("word/_rels/document.xml.rels", _rels(main.rels)))
        overrides["/docProps/core.xml"] = "application/vnd.openxmlformats-package.core-properties+xml"
        overrides["/docProps/app.xml"] = "application/vnd.openxmlformats-officedocument.extended-properties+xml"
        parts.append(("docProps/core.xml", self.core_xml()))
        parts.append(("docProps/app.xml", self.app_xml()))
        ct = etree.Element("{%s}Types" % CT_NS, nsmap={None: CT_NS})
        exts = {"rels": "application/vnd.openxmlformats-package.relationships+xml", "xml": "application/xml"}
        for name, _ in self.media:
            ext = name.rsplit(".", 1)[-1]
            exts.setdefault(ext, MIME.get(ext, "application/octet-stream"))
        for ext, ctype in exts.items():
            etree.SubElement(ct, "{%s}Default" % CT_NS, Extension=ext, ContentType=ctype)
        for pn, ctype in overrides.items():
            etree.SubElement(ct, "{%s}Override" % CT_NS, PartName=pn, ContentType=ctype)
        root_rels = [("rId1", REL_BASE + "officeDocument", "word/document.xml", False),
                     ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                      "docProps/core.xml", False),
                     ("rId3", REL_BASE + "extended-properties", "docProps/app.xml", False)]
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", _xml(ct))
            z.writestr("_rels/.rels", _rels(root_rels))
            for name, data in parts:
                z.writestr(name, data)
            for name, data in self.media:
                z.writestr("word/" + name, data, compress_type=zipfile.ZIP_STORED)
        return buf.getvalue()

    # ------------------------------------------------------------------ blocks
    def write_blocks(self, parent, blocks: list, part: Part, story: str) -> None:
        if self.keep_breaks and story == "body":
            if LOCK_PAGE_MODE == "hybrid":
                _demote_risky_pages(blocks)
            if LOCK_PAGE_MODE == "soft" or LOCK_SOFT_CHAINS:
                _soft_keeps(blocks)
        for b in blocks:
            if isinstance(b, M.Paragraph):
                self.write_paragraph(parent, b, part, story)
                if b.after:
                    self.write_blocks(parent, b.after, part, story)
            elif isinstance(b, M.Table):
                self.write_table(parent, b, part, story)
            if story == "body":
                self._done += 1
                if self._done % 50 == 0:
                    self.report(0.3 + 0.55 * self._done / self._total, "Word 문서로 옮기는 중")

    def tiny_paragraph(self, parent):
        p = w("p", None, parent)
        ppr = w("pPr", None, p)
        self.spacing(ppr, TINY)
        rpr = w("rPr", None, ppr)
        w("sz", {"val": 2}, rpr)
        w("szCs", {"val": 2}, rpr)
        return p

    def write_paragraph(self, parent, para: M.Paragraph, part: Part, story: str) -> None:
        p = w("p", None, parent)
        ppr_d = para.ppr
        ppr = w("pPr", None, p)
        if story == "note":
            pass
        onoff(ppr, "keepNext", True if ppr_d.get("keepNext") else None)
        onoff(ppr, "keepLines", True if ppr_d.get("keepLines") else None)
        soft = [t for t, k in (("keepNext", "_soft_next"), ("keepLines", "_soft_lines"))
                if self.keep_breaks and ppr_d.get(k) and not ppr_d.get(t)]
        if soft and story == "body":  # Hangul's page as one block Word moves whole (Word-only)
            _alternate(ppr, lambda el: [w(t, None, el) for t in soft], lambda el: None)
        hard = LOCK_PAGE_MODE in ("hard", "hybrid") and not ppr_d.get("_page_soft")
        if (para.page_break or ppr_d.get("pageBreakBefore")) and story == "body":
            w("pageBreakBefore", None, ppr)
        elif self.keep_breaks and hard and ppr_d.get("_page_lock") == "page" and story == "body":
            _alternate(ppr, lambda el: w("pageBreakBefore", None, el), lambda el: None)
        if "widowControl" in ppr_d:
            onoff(ppr, "widowControl", bool(ppr_d["widowControl"]))
        if para.num is not None and para.num[0] in self.model.numbering:
            num = w("numPr", None, ppr)
            w("ilvl", {"val": para.num[1]}, num)
            w("numId", {"val": para.num[0]}, num)
        if ppr_d.get("pBdr"):
            bdr = w("pBdr", None, ppr)
            for side in ("top", "left", "bottom", "right"):
                b = ppr_d["pBdr"].get(side)
                if b:
                    w(side, {"val": b[0], "sz": b[1], "space": b[3], "color": b[2]}, bdr)
        if ppr_d.get("shd"):
            w("shd", {"val": "clear", "color": "auto", "fill": ppr_d["shd"]}, ppr)
        if ppr_d.get("tabs"):
            tabs = w("tabs", None, ppr)
            for val, pos, leader in sorted(ppr_d["tabs"], key=lambda t: t[1]):
                if pos <= 0:
                    continue
                w("tab", {"val": val, "leader": leader, "pos": min(pos, 31680)}, tabs)
            if not len(tabs):
                ppr.remove(tabs)
        if "autoSpaceDE" in ppr_d:
            onoff(ppr, "autoSpaceDE", bool(ppr_d["autoSpaceDE"]))
            onoff(ppr, "autoSpaceDN", bool(ppr_d.get("autoSpaceDN")))
        self.spacing(ppr, ppr_d)
        ind = {}
        if ppr_d.get("ind_left"):
            ind["left"] = ppr_d["ind_left"]
        if ppr_d.get("ind_right"):
            ind["right"] = ppr_d["ind_right"]
        if ppr_d.get("ind_hanging"):
            ind["hanging"] = ppr_d["ind_hanging"]
        elif ppr_d.get("ind_first"):
            ind["firstLine"] = ppr_d["ind_first"]
        if ind or para.num is not None:
            ind.setdefault("left", 0)
            if para.num is not None and "hanging" not in ind and "firstLine" not in ind:
                ind["firstLine"] = 0
            w("ind", ind, ppr)
        if ppr_d.get("jc"):
            w("jc", {"val": ppr_d["jc"]}, ppr)
        if ppr_d.get("outline_lvl") is not None and story == "body":
            w("outlineLvl", {"val": ppr_d["outline_lvl"]}, ppr)
        if para.mark_rpr:
            self.rpr(ppr, para.mark_rpr, mark=True)
        if para.column_break and story == "body":
            r = w("r", None, p)
            w("br", {"type": "column"}, r)
        elif self.keep_breaks and hard and ppr_d.get("_page_lock") == "column" and story == "body":
            self.write_lock_break(p, M.LockBreak(kind="column", rpr=para.mark_rpr or {}))
        locked = self.keep_breaks and ppr_d.get("_locked")
        outer = self._slack, self._scale
        self._slack, self._scale = (LOCK_CHAR_SLACK, LOCK_CHAR_SCALE) if locked else (0, 0)
        self.write_items(p, para.items, part, story)
        self._slack, self._scale = outer
        if len(ppr) == 0:
            p.remove(ppr)

    def spacing(self, ppr, d: dict) -> None:
        attrs = {}
        if d.get("before") is not None:
            attrs["before"] = max(0, int(d["before"]))
        if d.get("after") is not None:
            attrs["after"] = max(0, int(d["after"]))
        if d.get("line"):
            attrs["line"] = int(d["line"])
            attrs["lineRule"] = d.get("line_rule") or "auto"
        fallback_line = d.get("_line_fallback")
        if self.keep_breaks and d.get("_lock_line") and not fallback_line:
            # Hangul's own line pitch for Word, the paragraph's line setting for Hangul's DOCX import
            word = dict(attrs, line=int(d["_lock_line"]), lineRule="exact")
            if word != attrs:
                _alternate(ppr, lambda el: w("spacing", word, el),
                           lambda el: w("spacing", attrs, el) if attrs else None)
                return
        if attrs and fallback_line and fallback_line != attrs.get("line"):
            _alternate(ppr, lambda el: w("spacing", attrs, el), lambda el: w("spacing", dict(attrs, line=int(fallback_line)), el))
        elif attrs:
            w("spacing", attrs, ppr)

    def rpr(self, parent, r: dict, mark: bool = False, extra: dict | None = None):
        r = dict(r, **(extra or {}))
        rp = w("rPr", None, parent)
        f = r.get("fonts")
        if f:
            if SUBSTITUTE_FONTS:
                f = {k: _substitute(v) for k, v in f.items()}
            w("rFonts", {"ascii": f.get("ascii"), "hAnsi": f.get("hAnsi"), "eastAsia": f.get("eastAsia"),
                         "cs": f.get("cs")}, rp)
        onoff(rp, "b", True if r.get("b") else None)
        onoff(rp, "bCs", True if r.get("b") else None)
        onoff(rp, "i", True if r.get("i") else None)
        onoff(rp, "iCs", True if r.get("i") else None)
        onoff(rp, "strike", True if r.get("strike") else None)
        onoff(rp, "dstrike", True if r.get("dstrike") and not r.get("strike") else None)
        onoff(rp, "outline", True if r.get("outline") else None)
        onoff(rp, "shadow", True if r.get("shadow") else None)
        onoff(rp, "emboss", True if r.get("emboss") else None)
        onoff(rp, "imprint", True if r.get("imprint") and not r.get("emboss") else None)
        if r.get("color"):
            w("color", {"val": r["color"]}, rp)
        sp_word = max(-31680, min(31680, int(r.get("spacing") or 0)))
        sp_hangul = max(-31680, min(31680, int(r.get("_spacing_fallback", sp_word) or 0)))
        if sp_word == sp_hangul:
            if sp_word:
                w("spacing", {"val": sp_word}, rp)
        else:
            _alternate(rp, lambda el: w("spacing", {"val": sp_word}, el), lambda el: w("spacing", {"val": sp_hangul}, el))
        if r.get("_w_word") and r["_w_word"] != (r.get("w") or 100):
            _alternate(rp, lambda el: w("w", {"val": r["_w_word"]}, el),
                       lambda el: w("w", {"val": r["w"]}, el) if r.get("w") else None)
        elif r.get("w"):
            w("w", {"val": r["w"]}, rp)
        if r.get("position"):
            w("position", {"val": int(r["position"])}, rp)
        if r.get("sz"):
            w("sz", {"val": r["sz"]}, rp)
            w("szCs", {"val": r["sz"]}, rp)
        if r.get("u"):
            w("u", {"val": r["u"], "color": r.get("u_color")}, rp)
        if r.get("shd"):
            w("shd", {"val": "clear", "color": "auto", "fill": r["shd"]}, rp)
        if r.get("vertAlign"):
            w("vertAlign", {"val": r["vertAlign"]}, rp)
        if len(rp) == 0 and not mark:
            parent.remove(rp)
        return rp

    # ------------------------------------------------------------------ inline items
    def write_items(self, p, items: list, part: Part, story: str, link=False) -> None:
        for it in items:
            if isinstance(it, M.Text):
                self.write_text(p, it.text, it.rpr)
            elif isinstance(it, M.Field):
                self.write_field(p, it, story)
            elif isinstance(it, M.Hyperlink):
                if link or not it.url:
                    self.write_items(p, it.items, part, story, link=link)
                    continue
                rid = part.rel(REL_BASE + "hyperlink", it.url, external=True)
                h = w("hyperlink", {R + "id": rid, "history": 1}, p)
                self.write_items(h, it.items, part, story, link=True)
                if len(h) == 0:
                    p.remove(h)
            elif isinstance(it, M.NoteRef):
                self.write_note_ref(p, it, story)
            elif isinstance(it, M.Image):
                self.write_image(p, it, part)
            elif isinstance(it, M.Bookmark):
                self.write_bookmark(p, it.name)
            elif isinstance(it, M.Equation):
                self.write_equation(p, it)
            elif isinstance(it, M.Comment):
                self.write_comment_mark(p, it, story)
            elif isinstance(it, M.Shape):
                self.write_shape(p, it, part, story)
            elif isinstance(it, M.LockBreak):
                if self.keep_breaks:
                    self.write_lock_break(p, it)

    def write_text(self, p, text: str, rpr: dict, extra: dict | None = None) -> None:
        if not text:
            return
        slack = self._slack
        if GLYPH_SPACING and "spacing" not in (extra or {}):
            pieces = _glyph_spacing(text, rpr)
            if pieces is not None:
                flat = rpr.get("spacing") or 0  # what Hangul's DOCX import reads back as the original spacing
                for chunk, sp in pieces:
                    more = dict(extra or {}, spacing=sp + slack, _spacing_fallback=flat)
                    if self._scale:
                        more["_w_word"] = max(1, int(round((rpr.get("w") or 100) * self._scale / 100)))
                    self._write_run(p, chunk, rpr, more)
                return
        if self._scale and "_w_word" not in (extra or {}):
            extra = dict(extra or {}, _w_word=max(1, int(round((rpr.get("w") or 100) * self._scale / 100))))
        if slack and "spacing" not in (extra or {}):
            # a kept line a little narrower in Word than in Hangul, so Word never wraps it a second time
            flat = rpr.get("spacing") or 0
            extra = dict(extra or {}, spacing=flat + slack, _spacing_fallback=flat)
        self._write_run(p, text, rpr, extra)

    def _write_run(self, p, text: str, rpr: dict, extra: dict | None) -> None:
        r = w("r", None, p)
        self.rpr(r, rpr, extra=extra)
        for i, chunk in enumerate(re.split(r"(\t|\n)", text)):
            if chunk == "\t":
                w("tab", None, r)
            elif chunk == "\n":
                w("br", None, r)
            elif chunk:
                t = w("t", None, r)
                t.text = chunk
                if chunk != chunk.strip() or "  " in chunk:
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    def write_lock_break(self, p, br: M.LockBreak) -> None:
        """Hangul's own line (page, column) break: Word takes the w14 choice, Hangul's DOCX import takes the
        empty fallback and lays the line out itself. The run carries the line's own character shape, so the
        break does not change the line's height."""
        r = w("r", None, p)
        self.rpr(r, br.rpr)
        attrs = {"type": br.kind} if br.kind in ("page", "column") and LOCK_PAGE_MODE in ("hard", "hybrid") else None
        _alternate(r, lambda el: w("br", attrs, el), lambda el: None)

    def write_field(self, p, f: M.Field, story: str) -> None:
        if f.kind == "NOTEREF":
            r = w("r", None, p)
            self.rpr(r, f.rpr, extra={"vertAlign": "superscript"})
            w("endnoteRef" if story == "endnote" else "footnoteRef", None, r)
            return
        fmt = FIELD_FMT.get(f.fmt or "DIGIT", "ARABIC")
        code = "PAGE" if f.kind == "PAGE" else "NUMPAGES"
        fs = w("fldSimple", {"instr": f" {code} \\* {fmt} "}, p)
        r = w("r", None, fs)
        self.rpr(r, f.rpr)
        t = w("t", None, r)
        t.text = "1"

    def write_note_ref(self, p, ref: M.NoteRef, story: str) -> None:
        if story in ("footnote", "endnote", "note", "textbox"):  # Word has no note inside a note: keep the text
            for b in ref.blocks:
                if isinstance(b, M.Paragraph):
                    self.write_items(p, [i for i in b.items if not isinstance(i, M.Field)], self.main, story)
            return
        notes = self.footnotes if ref.kind == "footnote" else self.endnotes
        nid = len(notes) + 1
        notes.append((nid, ref.blocks))
        r = w("r", None, p)
        self.rpr(r, ref.rpr, extra={"vertAlign": "superscript"})
        w("footnoteReference" if ref.kind == "footnote" else "endnoteReference", {"id": nid}, r)

    def write_comment_mark(self, p, c: M.Comment, story: str) -> None:
        if story not in ("body", "cell"):
            return
        if c.start:
            if c.cid in self.comments:
                return
            wid = len(self.comments)
            self.comments[c.cid] = (wid, c)
            w("commentRangeStart", {"id": wid}, p)
            return
        if c.cid not in self.comments or c.cid in self._comment_ends:
            return
        wid = self.comments[c.cid][0]
        self._comment_ends.add(c.cid)
        w("commentRangeEnd", {"id": wid}, p)
        r = w("r", None, p)
        w("commentReference", {"id": wid}, r)

    def write_bookmark(self, p, name: str) -> None:
        clean = re.sub(r"[^\w]", "_", name)[:40] or "_bm"
        if not re.match(r"[^\W\d_]", clean):
            clean = ("b" + clean)[:40]
        base, n = clean, 1
        while clean in self.bookmark_names:
            n += 1
            clean = f"{base[:36]}_{n}"
        self.bookmark_names.add(clean)
        self.bookmark_id += 1
        w("bookmarkStart", {"id": self.bookmark_id, "name": clean}, p)
        w("bookmarkEnd", {"id": self.bookmark_id}, p)

    def media_name(self, img: M.Image) -> str:
        key = hash(img.data)
        if key in self._media_keys:
            return self._media_keys[key]
        name = f"media/image{len(self.media) + 1}.{img.fmt}"
        self.media.append((name, img.data))
        self._media_keys[key] = name
        return name

    def write_image(self, p, img: M.Image, part: Part) -> None:
        name = self.media_name(img)
        rid = part.rel(REL_BASE + "image", name if part.name.count("/") == 1 else "../" + name)
        self.doc_pr_id += 1
        n = self.doc_pr_id
        r = w("r", None, p)
        drawing = w("drawing", None, r)
        anchor = img.anchor or {}
        if img.floating and anchor.get("h_rel"):
            dist = anchor.get("dist") or {}
            holder = etree.SubElement(drawing, WP + "anchor", {
                "distT": str(dist.get("top", 0)), "distB": str(dist.get("bottom", 0)),
                "distL": str(dist.get("left", 0)), "distR": str(dist.get("right", 0)), "simplePos": "0",
                "relativeHeight": str(251658240 + n), "behindDoc": "1" if anchor.get("behind") else "0",
                "locked": "0", "layoutInCell": "1", "allowOverlap": "1" if anchor.get("overlap", True) or not KEEP_NO_OVERLAP else "0"})
            etree.SubElement(holder, WP + "simplePos", x="0", y="0")
            for axis, rel_key, off_key, al_key in (("H", "h_rel", "h_off", "h_align"), ("V", "v_rel", "v_off", "v_align")):
                pos = etree.SubElement(holder, WP + "position" + axis, relativeFrom=anchor.get(rel_key) or "column")
                if anchor.get(al_key):
                    etree.SubElement(pos, WP + "align").text = anchor[al_key]
                else:
                    etree.SubElement(pos, WP + "posOffset").text = str(int(anchor.get(off_key) or 0))
        else:
            holder = etree.SubElement(drawing, WP + "inline", distT="0", distB="0", distL="0", distR="0")
        etree.SubElement(holder, WP + "extent", cx=str(img.cx), cy=str(img.cy))
        etree.SubElement(holder, WP + "effectExtent", l="0", t="0", r="0", b="0")
        if holder.tag == WP + "anchor":
            wrap = anchor.get("wrap") or "topAndBottom"
            if wrap == "square":
                etree.SubElement(holder, WP + "wrapSquare", wrapText="bothSides")
            elif wrap == "none":
                etree.SubElement(holder, WP + "wrapNone")
            else:
                etree.SubElement(holder, WP + "wrapTopAndBottom")
        etree.SubElement(holder, WP + "docPr", id=str(n), name=f"그림 {n}")
        gf = etree.SubElement(holder, WP + "cNvGraphicFramePr")
        etree.SubElement(gf, A + "graphicFrameLocks", noChangeAspect="1")
        graphic = etree.SubElement(holder, A + "graphic")
        gd = etree.SubElement(graphic, A + "graphicData", uri="http://schemas.openxmlformats.org/drawingml/2006/picture")
        pic = etree.SubElement(gd, PIC + "pic")
        nv = etree.SubElement(pic, PIC + "nvPicPr")
        etree.SubElement(nv, PIC + "cNvPr", id="0", name=name.rsplit("/", 1)[-1])
        etree.SubElement(nv, PIC + "cNvPicPr")
        bf = etree.SubElement(pic, PIC + "blipFill")
        etree.SubElement(bf, A + "blip", {R + "embed": rid})
        crop = anchor.get("crop")
        if crop:
            etree.SubElement(bf, A + "srcRect", l=str(crop[0]), t=str(crop[1]), r=str(crop[2]), b=str(crop[3]))
        st = etree.SubElement(bf, A + "stretch")
        etree.SubElement(st, A + "fillRect")
        sp = etree.SubElement(pic, PIC + "spPr")
        xf = etree.SubElement(sp, A + "xfrm")
        etree.SubElement(xf, A + "off", x="0", y="0")
        etree.SubElement(xf, A + "ext", cx=str(img.cx), cy=str(img.cy))
        geom = etree.SubElement(sp, A + "prstGeom", prst="rect")
        etree.SubElement(geom, A + "avLst")

    # ------------------------------------------------------------------ drawings (VML, as Hangul's own .docx)
    def write_shape(self, p, shp: M.Shape, part: Part, story: str) -> None:
        if story in ("footnote", "endnote", "note", "comment", "textbox"):
            for b in shp.blocks or []:  # no drawing there in Word: keep its text in the line
                if isinstance(b, M.Paragraph):
                    self.write_items(p, b.items, part, story)
            return
        r = w("r", None, p)
        if not shp.floating and shp.kind != "group" and shp.image is None and INLINE_DRAWINGML:
            # Word sets an inline VML shape against the top of a tall line; DrawingML sits on the baseline
            # like a picture. Hangul's DOCX import takes the VML fallback.
            ac = etree.SubElement(r, MC + "AlternateContent")
            self.wps_inline(etree.SubElement(ac, MC + "Choice", Requires="wps"), shp, part)
            r = etree.SubElement(ac, MC + "Fallback")
        pict = w("pict", None, r)
        self.doc_pr_id += 1
        style = [] if not shp.floating else ["position:absolute"]
        if shp.floating:
            style += _vml_position(shp, self.doc_pr_id)
        style += [f"width:{shp.w:.2f}pt", f"height:{shp.h:.2f}pt"]
        if shp.kind == "group":
            el = etree.SubElement(pict, V + "group", {
                "id": f"_x0000_g{self.doc_pr_id}", "style": ";".join(style),
                "coordorigin": "0,0", "coordsize": f"{max(1, round(shp.w * 100))},{max(1, round(shp.h * 100))}"})
            for c in shp.children:
                cs = ["position:absolute", f"left:{round(c.x * 100)}", f"top:{round(c.y * 100)}",
                      f"width:{max(1, round(c.w * 100))}", f"height:{max(1, round(c.h * 100))}"]
                self.vml_leaf(el, c, cs, part, story, scale=100)
        else:
            el = self.vml_leaf(pict, shp, style, part, story, scale=1)
        if shp.floating:
            etree.SubElement(el, W10 + "wrap", type=shp.wrap if shp.wrap != "none" else "none")

    def wps_inline(self, parent, shp: M.Shape, part: Part) -> None:
        self.doc_pr_id += 1
        n = self.doc_pr_id
        cx, cy = max(1, int(shp.w * 12700)), max(1, int(shp.h * 12700))
        drawing = w("drawing", None, parent)
        inl = etree.SubElement(drawing, WP + "inline", distT="0", distB="0", distL="0", distR="0")
        etree.SubElement(inl, WP + "extent", cx=str(cx), cy=str(cy))
        etree.SubElement(inl, WP + "effectExtent", l="0", t="0", r="0", b="0")
        etree.SubElement(inl, WP + "docPr", id=str(n), name=f"도형 {n}")
        etree.SubElement(inl, WP + "cNvGraphicFramePr")
        gd = etree.SubElement(etree.SubElement(inl, A + "graphic"), A + "graphicData", uri=WPS_NS)
        sp = etree.SubElement(gd, WPS + "wsp")
        etree.SubElement(sp, WPS + "cNvSpPr", txBox="1" if shp.blocks and shp.kind == "rect" else "0")
        pr = etree.SubElement(sp, WPS + "spPr")
        xf = etree.SubElement(pr, A + "xfrm")
        etree.SubElement(xf, A + "off", x="0", y="0")
        etree.SubElement(xf, A + "ext", cx=str(cx), cy=str(cy))
        if shp.kind in ("polyline", "line"):
            geom = etree.SubElement(pr, A + "custGeom")
            for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
                etree.SubElement(geom, A + tag)
            etree.SubElement(geom, A + "rect", l="0", t="0", r="r", b="b")
            pl = etree.SubElement(etree.SubElement(geom, A + "pathLst"), A + "path", w=str(cx), h=str(cy))
            for i, (x, y) in enumerate(shp.points):
                el = etree.SubElement(pl, A + ("moveTo" if i == 0 else "lnTo"))
                etree.SubElement(el, A + "pt", x=str(int(x * 12700)), y=str(int(y * 12700)))
        else:
            prst = {"oval": "ellipse", "roundrect": "roundRect"}.get(shp.kind, "rect")
            geom = etree.SubElement(pr, A + "prstGeom", prst=prst)
            av = etree.SubElement(geom, A + "avLst")
            if prst == "roundRect":
                etree.SubElement(av, A + "gd", name="adj", fmla=f"val {int(shp.radius * 100000)}")
        if shp.fill and shp.kind != "line":
            etree.SubElement(etree.SubElement(pr, A + "solidFill"), A + "srgbClr", val=shp.fill)
        else:
            etree.SubElement(pr, A + "noFill")
        ln = etree.SubElement(pr, A + "ln")
        if shp.stroke:
            col, weight, dash = shp.stroke
            ln.set("w", str(int(weight * 12700)))
            etree.SubElement(etree.SubElement(ln, A + "solidFill"), A + "srgbClr", val=col)
            if dash:
                etree.SubElement(ln, A + "prstDash", val={"dot": "sysDot", "dash": "dash", "dashDot": "dashDot",
                                                          "longDash": "lgDash"}.get(dash, "dash"))
        else:
            etree.SubElement(ln, A + "noFill")
        if shp.blocks:
            box = w("txbxContent", None, etree.SubElement(sp, WPS + "txbx"))
            self.write_blocks(box, shp.blocks, part, "textbox")
            _fix_tables(box)
            if not len(box) or box[-1].tag != W + "p":
                w("p", None, box)
        l_, t_, r_, b_ = (str(int(v * 12700)) for v in shp.inset)
        body = etree.SubElement(sp, WPS + "bodyPr", lIns=l_, tIns=t_, rIns=r_, bIns=b_,
                                anchor={"middle": "ctr", "bottom": "b"}.get(shp.v_anchor, "t"))
        if shp.fit_text:
            etree.SubElement(body, A + "spAutoFit")

    def vml_leaf(self, parent, shp: M.Shape, style: list, part: Part, story: str, scale: int):
        self.doc_pr_id += 1
        attrs = {"id": f"_x0000_s{self.doc_pr_id}"}
        if shp.image is not None:
            name = self.media_name(shp.image)
            rid = part.rel(REL_BASE + "image", name if part.name.count("/") == 1 else "../" + name)
            el = etree.SubElement(parent, V + "shape", dict(attrs, style=";".join(style), stroked="f", filled="f"))
            etree.SubElement(el, V + "imagedata", {R + "id": rid, O + "title": ""})
            return el
        tag = {"rect": "rect", "roundrect": "roundrect", "oval": "oval", "line": "line",
               "polyline": "polyline"}.get(shp.kind, "rect")
        if shp.blocks and shp.v_anchor != "top":
            style = style + [f"v-text-anchor:{shp.v_anchor}"]
        attrs["style"] = ";".join(style)
        if tag == "roundrect":
            attrs["arcsize"] = f"{shp.radius:.2f}"
        unit = "" if scale != 1 else "pt"
        if tag == "line":  # from/to carry the place (Hangul's own export writes them so)
            (x1, y1), (x2, y2) = shp.points
            ox, oy = (shp.x, shp.y) if (scale != 1 or shp.floating) else (0.0, 0.0)
            attrs["from"] = f"{_vml_num((ox + x1) * scale)}{unit},{_vml_num((oy + y1) * scale)}{unit}"
            attrs["to"] = f"{_vml_num((ox + x2) * scale)}{unit},{_vml_num((oy + y2) * scale)}{unit}"
            keep = [s for s in style if not s.startswith(("left:", "top:", "width:", "height:", "margin-left:", "margin-top:"))]
            if shp.floating and scale == 1:
                keep += ["margin-left:0", "margin-top:0"]
            attrs["style"] = ";".join(keep)
        if tag == "polyline":
            attrs["points"] = " ".join(f"{_vml_num(x * scale)}{unit},{_vml_num(y * scale)}{unit}" for x, y in shp.points)
        if shp.stroke:
            col, weight, dash = shp.stroke
            attrs.update(strokecolor="#" + col, strokeweight=f"{weight:.2f}pt")
        else:
            attrs["stroked"] = "f"
        if shp.fill and tag != "line":
            attrs["fillcolor"] = "#" + shp.fill
        else:
            attrs["filled"] = "f"
        el = etree.SubElement(parent, V + tag, attrs)
        if shp.stroke and shp.stroke[2]:
            etree.SubElement(el, V + "stroke", dashstyle=shp.stroke[2])
        if shp.blocks:
            tb = etree.SubElement(el, V + "textbox", inset=",".join(f"{v:.2f}pt" for v in shp.inset))
            if shp.fit_text:
                tb.set("style", "mso-fit-shape-to-text:t")
            box = w("txbxContent", None, tb)
            self.write_blocks(box, shp.blocks, part, "textbox")
            _fix_tables(box)
            if not len(box) or box[-1].tag != W + "p":
                w("p", None, box)
        return el

    def write_equation(self, p, eq: M.Equation) -> None:
        if eq.latex:
            try:
                from .omml import latex_to_omml

                math = latex_to_omml(eq.latex, eq.rpr)
            except Exception:  # noqa: BLE001
                math = None
            if math is not None:
                p.append(math)
                self.losses.add("equation_omml")
                return
        self.write_text(p, eq.latex or eq.script, eq.rpr)
        self.losses.add("equation_text")

    # ------------------------------------------------------------------ tables
    def write_table(self, parent, t: M.Table, part: Part, story: str) -> None:
        tbl = w("tbl", None, parent)
        tp = w("tblPr", None, tbl)
        if t.float and story in ("body", "cell", "header", "footer"):
            w("tblpPr", t.float, tp)
            w("tblOverlap", {"val": "overlap"}, tp)
        w("tblW", {"w": sum(t.grid), "type": "dxa"}, tp)
        if t.jc in ("center", "right"):
            w("jc", {"val": t.jc}, tp)
        if t.indent:
            w("tblInd", {"w": t.indent, "type": "dxa"}, tp)
        w("tblLayout", {"type": "fixed"}, tp)
        cm = t.cell_margins or {}
        mar = w("tblCellMar", None, tp)
        for side in ("top", "left", "bottom", "right"):
            w(side, {"w": cm.get(side, 0), "type": "dxa"}, mar)
        w("tblLook", {"val": "0000", "firstRow": 0, "lastRow": 0, "firstColumn": 0, "lastColumn": 0,
                      "noHBand": 1, "noVBand": 1}, tp)
        grid = w("tblGrid", None, tbl)
        for g in t.grid:
            w("gridCol", {"w": g}, grid)
        first_para = True
        rows_xml = []
        for row in t.rows:
            tr = w("tr", None, tbl)
            rows_xml.append(tr)
            trp = w("trPr", None, tr)
            if t.split in ("TABLE", "NONE"):  # Hangul breaks this table only between rows (or not at all)
                w("cantSplit", None, trp)
            if row.height:
                rule = row.height_rule or "atLeast"
                word_h = 20 if row.text_filled and rule == "atLeast" else _word_row_height(row, cm)
                if ROW_HEIGHT_MODE == "full" or word_h == row.height:
                    w("trHeight", {"val": row.height, "hRule": rule}, trp)
                elif ROW_HEIGHT_MODE == "reduced":
                    w("trHeight", {"val": word_h, "hRule": rule}, trp)
                else:  # Word reads the w14 choice, a reader without it the fallback (Hangul's own height)
                    ac = etree.SubElement(trp, MC + "AlternateContent")
                    ch = etree.SubElement(ac, MC + "Choice", Requires="w14")
                    w("trHeight", {"val": word_h, "hRule": rule}, ch)
                    fb = etree.SubElement(ac, MC + "Fallback")
                    w("trHeight", {"val": row.height, "hRule": rule}, fb)
            if row.header:
                w("tblHeader", None, trp)
            if len(trp) == 0:
                tr.remove(trp)
            for cell in row.cells:
                tc = w("tc", None, tr)
                tcp = w("tcPr", None, tc)
                w("tcW", {"w": cell.width or 0, "type": "dxa"}, tcp)
                if cell.span > 1:
                    w("gridSpan", {"val": cell.span}, tcp)
                if cell.vmerge == "restart":
                    w("vMerge", {"val": "restart"}, tcp)
                elif cell.vmerge == "continue":
                    w("vMerge", None, tcp)
                if cell.borders:
                    bd = w("tcBorders", None, tcp)
                    for side in ("top", "left", "bottom", "right"):
                        b = cell.borders.get(side)
                        if b:
                            w(side, {"val": b[0], "sz": b[1], "space": 0, "color": b[2]}, bd)
                        else:
                            w(side, {"val": "nil"}, bd)
                if cell.fill:
                    w("shd", {"val": "clear", "color": "auto", "fill": cell.fill}, tcp)
                if cell.margins and cell.margins != cm:
                    mm = w("tcMar", None, tcp)
                    for side in ("top", "left", "bottom", "right"):
                        w(side, {"w": cell.margins.get(side, 0), "type": "dxa"}, mm)
                if cell.text_dir:
                    w("textDirection", {"val": cell.text_dir}, tcp)
                if cell.valign and cell.valign != "top":
                    w("vAlign", {"val": cell.valign}, tcp)
                if cell.vmerge == "continue" or not cell.blocks:
                    self.tiny_paragraph(tc) if cell.vmerge == "continue" else self.empty_cell_paragraph(tc)
                else:
                    self.write_blocks(tc, cell.blocks, part, story if story != "body" else "cell")
                    if first_para and (t.page_break or t.column_break) and story == "body":
                        p0 = tc.find(W + "p")
                        if p0 is not None:
                            ppr = p0.find(W + "pPr")
                            if ppr is None:
                                ppr = w("pPr")
                                p0.insert(0, ppr)
                            if t.page_break:
                                ppr.insert(0, w("pageBreakBefore"))
                first_para = False
                _fix_tables(tc)
        if t.split == "NONE":  # Word keeps a table together through keep-with-next on its rows
            for tr in rows_xml[:-1]:
                for tc in tr.findall(W + "tc"):
                    for p in tc.findall(W + "p"):
                        ppr = p.find(W + "pPr")
                        if ppr is None:
                            ppr = w("pPr")
                            p.insert(0, ppr)
                        if ppr.find(W + "keepNext") is None:
                            ppr.insert(0, w("keepNext"))

    def empty_cell_paragraph(self, tc):
        p = w("p", None, tc)
        ppr = w("pPr", None, p)
        self.spacing(ppr, {"before": 0, "after": 0, "line": 240, "line_rule": "auto"})
        self.rpr(ppr, self.model.default_rpr or {}, mark=True)
        return p

    # ------------------------------------------------------------------ sections
    def sect_pr(self, sec: M.Section):
        sp = w("sectPr")
        even = self.model.even_odd_headers
        hide = set(getattr(sec, "hide_first", ()) or ())
        bg = None
        if sec.background is not None:  # Word draws a page picture from the header, behind the text
            bg = M.Paragraph(ppr={"before": 0, "after": 0, "line": 20, "line_rule": "exact"}, mark_rpr={"sz": 2},
                             items=[sec.background])
            hf = sec.headers
            hf.default = [bg] + list(hf.default or [])
            if hf.even is not None:
                hf.even = [bg] + list(hf.even)
            sec.background = None
        for kind, hf in (("header", sec.headers), ("footer", sec.footers)):
            slots = []
            if hf.default is not None:
                slots.append(("default", hf.default))
            if even:
                if hf.even is not None:
                    slots.append(("even", hf.even))
                elif hf.default is not None:
                    slots.append(("even", hf.default))
            if sec.title_pg:
                hidden = kind in hide
                first = [] if hidden else (hf.default or [])
                if kind == "footer" and "pagenum" in hide and not hidden:
                    first = _without_page_fields(first)
                if kind == "header" and hidden and bg is not None:
                    first = [bg]
                slots.append(("first", first))
            for typ, blocks in slots:
                rid = self.header_part(kind, blocks)
                w(kind + "Reference", {"type": typ, R + "id": rid}, sp)
        for tag, d in (("footnotePr", sec.footnote_pr), ("endnotePr", sec.endnote_pr)):
            if not d:
                continue
            np_ = w(tag, None, sp)
            if tag == "endnotePr" and d.get("pos"):
                w("pos", {"val": d["pos"]}, np_)
            w("numFmt", {"val": d.get("fmt") or "decimal"}, np_)
            if d.get("start", 1) != 1:
                w("numStart", {"val": d["start"]}, np_)
            w("numRestart", {"val": d.get("restart") or "continuous"}, np_)
        w("type", {"val": sec.start_type or "nextPage"}, sp)
        w("pgSz", {"w": sec.page_w, "h": sec.page_h, "orient": "landscape" if sec.landscape else None}, sp)
        m = sec.margins
        mar = {"top": m.get("top", 1440), "right": m.get("right", 1440), "bottom": m.get("bottom", 1440),
               "left": m.get("left", 1440), "header": m.get("header", 720), "footer": m.get("footer", 720),
               "gutter": m.get("gutter", 0)}
        if self.keep_breaks and LOCK_BOTTOM_SLACK and _has_page_lock(sec.blocks):
            # every page starts where Hangul's does: a little room below keeps a page whose content
            # comes out a bit taller in Word from spilling its last line onto a page of its own
            word = dict(mar, bottom=max(0, mar["bottom"] - LOCK_BOTTOM_SLACK))
            _alternate(sp, lambda el: w("pgMar", word, el), lambda el: w("pgMar", mar, el))
        else:
            w("pgMar", mar, sp)
        if sec.page_borders:
            pb = w("pgBorders", {"offsetFrom": sec.page_borders.get("offset_from", "page")}, sp)
            for side in ("top", "left", "bottom", "right"):
                b = sec.page_borders.get(side)
                if b:
                    w(side, {"val": b[0], "sz": b[1], "space": b[3], "color": b[2]}, pb)
        if sec.pg_fmt or sec.pg_start:
            w("pgNumType", {"fmt": sec.pg_fmt, "start": sec.pg_start}, sp)
        if sec.cols > 1:
            cols = w("cols", {"num": sec.cols, "space": sec.col_space, "sep": 1 if sec.col_sep else None,
                              "equalWidth": 0 if sec.col_widths else None}, sp)
            for cw, gap in sec.col_widths or []:
                w("col", {"w": cw, "space": gap}, cols)
        else:
            w("cols", {"space": 720}, sp)
        if sec.title_pg:
            w("titlePg", None, sp)
        if sec.gutter_top:
            pass
        if sec.line_pitch:
            w("docGrid", {"type": "lines", "linePitch": sec.line_pitch}, sp)
        return sp

    def header_part(self, kind: str, blocks: list) -> str:
        self.hf_count += 1
        root = w("hdr" if kind == "header" else "ftr")
        part = Part(f"word/{kind}{self.hf_count}.xml", root)
        self.write_blocks(root, blocks or [], part, story=kind)
        if not len(root) or root[-1].tag != W + "p":
            if len(root):  # Word needs a paragraph after a table: keep it from growing the header
                self.tiny_paragraph(root)
            else:
                p = w("p", None, root)
                ppr = w("pPr", None, p)
                self.spacing(ppr, {"before": 0, "after": 0})
        _fix_tables(root)
        self.parts.append(part)
        return self.main.rel(REL_BASE + kind, f"{kind}{self.hf_count}.xml")

    def notes_part(self, kind: str, notes: list) -> Part:
        root = w(kind + "s")
        part = Part(f"word/{kind}s.xml", root)
        for nid, typ in ((-1, "separator"), (0, "continuationSeparator")):
            n = w(kind, {"type": typ, "id": nid}, root)
            p = w("p", None, n)
            ppr = w("pPr", None, p)
            self.spacing(ppr, {"before": 0, "after": 0, "line": 240, "line_rule": "auto"})
            r = w("r", None, p)
            w("separator" if typ == "separator" else "continuationSeparator", None, r)
        for nid, blocks in notes:
            n = w(kind, {"id": nid}, root)
            self.write_blocks(n, blocks, part, story=kind)
            first_p = n.find(W + "p")
            if first_p is None:
                first_p = w("p", None, n)
            if first_p.find(".//" + W + kind + "Ref") is None:
                r = w("r")
                rp = w("rPr", None, r)
                w("vertAlign", {"val": "superscript"}, rp)
                w(kind + "Ref", None, r)
                ppr = first_p.find(W + "pPr")
                if ppr is not None:
                    ppr.addnext(r)
                else:
                    first_p.insert(0, r)
            _fix_tables(n)
        return part

    def comments_part(self) -> Part:
        root = w("comments")
        part = Part("word/comments.xml", root)
        for wid, c in sorted(self.comments.values(), key=lambda x: x[0]):
            author = (c.author or "").strip() or "한글 메모"
            initials = "".join(ch for ch in author if not ch.isspace())[:2]
            el = w("comment", {"id": wid, "author": author, "date": c.date, "initials": initials}, root)
            self.write_blocks(el, c.blocks or [], part, story="comment")
            if not len(el):
                w("p", None, el)
            first_p = el.find(W + "p")
            r = w("r")
            w("annotationRef", None, r)
            ppr = first_p.find(W + "pPr")
            if ppr is not None:
                ppr.addnext(r)
            else:
                first_p.insert(0, r)
            _fix_tables(el)
        return part

    # ------------------------------------------------------------------ fixed parts
    def styles_xml(self):
        root = w("styles")
        dd = w("docDefaults", None, root)
        rd = w("rPrDefault", None, dd)
        base = dict(self.model.default_rpr or {})
        rp = self.rpr(rd, {"fonts": base.get("fonts"), "sz": base.get("sz") or 20}, mark=True)
        w("lang", {"val": "en-US", "eastAsia": "ko-KR", "bidi": "ar-SA"}, rp)
        pd = w("pPrDefault", None, dd)
        pp = w("pPr", None, pd)
        self.spacing(pp, {"before": 0, "after": 0, "line": 240, "line_rule": "auto"})
        normal = w("style", {"type": "paragraph", "default": 1, "styleId": "Normal"}, root)
        w("name", {"val": "Normal"}, normal)
        w("qFormat", None, normal)
        np_ = w("pPr", None, normal)
        dp = self.model.default_ppr or {}
        onoff(np_, "widowControl", bool(dp.get("widowControl")))
        self.spacing(np_, dp)
        if dp.get("jc"):
            w("jc", {"val": dp["jc"]}, np_)
        self.rpr(normal, base, mark=True)
        dpf = w("style", {"type": "character", "default": 1, "styleId": "DefaultParagraphFont"}, root)
        w("name", {"val": "Default Paragraph Font"}, dpf)
        w("uiPriority", {"val": 1}, dpf)
        w("semiHidden", None, dpf)
        w("unhideWhenUsed", None, dpf)
        tn = w("style", {"type": "table", "default": 1, "styleId": "TableNormal"}, root)
        w("name", {"val": "Normal Table"}, tn)
        w("uiPriority", {"val": 99}, tn)
        w("semiHidden", None, tn)
        w("unhideWhenUsed", None, tn)
        tp = w("tblPr", None, tn)
        w("tblInd", {"w": 0, "type": "dxa"}, tp)
        mar = w("tblCellMar", None, tp)
        for side, v in (("top", 0), ("left", 108), ("bottom", 0), ("right", 108)):
            w(side, {"w": v, "type": "dxa"}, mar)
        nl = w("style", {"type": "numbering", "default": 1, "styleId": "NoList"}, root)
        w("name", {"val": "No List"}, nl)
        w("uiPriority", {"val": 99}, nl)
        w("semiHidden", None, nl)
        w("unhideWhenUsed", None, nl)
        return root

    def settings_xml(self):
        root = w("settings")
        w("zoom", {"percent": 100}, root)
        w("defaultTabStop", {"val": self.model.default_tab or 800}, root)
        if self.model.even_odd_headers:
            w("evenAndOddHeaders", None, root)
        w("characterSpacingControl", {"val": "doNotCompress"}, root)
        if self.footnotes:
            fp = w("footnotePr", None, root)
            w("footnote", {"id": -1}, fp)
            w("footnote", {"id": 0}, fp)
        if self.endnotes:
            ep = w("endnotePr", None, root)
            w("endnote", {"id": -1}, ep)
            w("endnote", {"id": 0}, ep)
        compat = w("compat", None, root)
        w("compatSetting", {"name": "compatibilityMode", "uri": "http://schemas.microsoft.com/office/word",
                            "val": 15}, compat)
        return root

    def numbering_xml(self):
        root = w("numbering")
        ids = sorted(self.model.numbering, key=lambda x: int(x))
        for nid in ids:
            spec = self.model.numbering[nid]
            an = w("abstractNum", {"abstractNumId": nid}, root)
            w("multiLevelType", {"val": "multilevel"}, an)
            levels = spec.get("levels") or {}
            for i in range(9):
                lv = levels.get(i) or {"start": 1, "fmt": "decimal", "text": ""}
                el = w("lvl", {"ilvl": i}, an)
                w("start", {"val": max(0, int(lv.get("start", 1)))}, el)
                w("numFmt", {"val": lv.get("fmt") or "decimal"}, el)
                suff = lv.get("suff") or ("tab" if lv.get("_hang", 0) >= max(1, lv.get("_flat", 0)) else "space")
                w("suff", {"val": suff}, el)
                w("lvlText", {"val": lv.get("text") or ""}, el)
                w("lvlJc", {"val": lv.get("jc") or "left"}, el)
                if lv.get("rpr"):
                    self.rpr(el, lv["rpr"])
                elif lv.get("font"):
                    rp = w("rPr", None, el)
                    w("rFonts", {"ascii": lv["font"], "hAnsi": lv["font"], "eastAsia": lv["font"]}, rp)
        for nid in ids:
            num = w("num", {"numId": nid}, root)
            w("abstractNumId", {"val": nid}, num)
        return root

    def font_table_xml(self):
        root = w("fonts")
        names = set()
        for r in _all_rprs(self.model):
            for v in (r.get("fonts") or {}).values():
                if v:
                    names.add(v)
        for n in sorted(names):
            f = w("font", {"name": n}, root)
            alt, family = fallback(n)
            if alt and alt != n:
                w("altName", {"val": alt}, f)
                if is_hangul_only(n):
                    self.losses.add_note(f"font_substitute:{n}", "changed", f"글꼴 대체: {n} → {alt} (워드에 이 글꼴이 없을 때)")
            if re.search(r"[가-힣]", n) or alt:
                w("charset", {"val": "81"}, f)
            if family:
                w("family", {"val": family}, f)
                w("pitch", {"val": "variable"}, f)
        return root

    def core_xml(self) -> bytes:
        now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
        dc = "http://purl.org/dc/elements/1.1/"
        dct = "http://purl.org/dc/terms/"
        xsi = "http://www.w3.org/2001/XMLSchema-instance"
        root = etree.Element("{%s}coreProperties" % cp, nsmap={"cp": cp, "dc": dc, "dcterms": dct, "xsi": xsi})
        if self.model.title:
            etree.SubElement(root, "{%s}title" % dc).text = self.model.title
        for tag in ("created", "modified"):
            el = etree.SubElement(root, "{%s}%s" % (dct, tag))
            el.set("{%s}type" % xsi, "dcterms:W3CDTF")
            el.text = now
        return _xml(root)

    def app_xml(self) -> bytes:
        ns = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
        root = etree.Element("{%s}Properties" % ns, nsmap={None: ns})
        etree.SubElement(root, "{%s}Application" % ns).text = "docx2hwpx"
        return _xml(root)


# ----------------------------------------------------------------------------- helpers

def _xml(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rels(rels) -> bytes:
    root = etree.Element("{%s}Relationships" % PR_NS, nsmap={None: PR_NS})
    for rid, rtype, target, external in rels:
        el = etree.SubElement(root, "{%s}Relationship" % PR_NS, Id=rid, Type=rtype, Target=target)
        if external:
            el.set("TargetMode", "External")
    return _xml(root)


def _fix_tables(container) -> None:
    """Word joins two tables with nothing between them, and a cell must end with a paragraph."""
    kids = list(container)
    for a, b in zip(kids, kids[1:]):
        if a.tag == W + "tbl" and b.tag == W + "tbl":
            p = etree.Element(W + "p")
            ppr = etree.SubElement(p, W + "pPr")
            etree.SubElement(ppr, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "20",
                                                  W + "lineRule": "exact"})
            rp = etree.SubElement(ppr, W + "rPr")
            etree.SubElement(rp, W + "sz", {W + "val": "2"})
            a.addnext(p)
    if container.tag == W + "tc" or container.tag in (W + "hdr", W + "ftr", W + "footnote", W + "endnote",
                                                      W + "comment"):
        last = container[-1] if len(container) else None
        if last is None or last.tag not in (W + "p",):
            if last is not None and last.tag == W + "tcPr" and container.tag == W + "tc":
                pass
            p = etree.SubElement(container, W + "p")
            ppr = etree.SubElement(p, W + "pPr")
            etree.SubElement(ppr, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "20",
                                                  W + "lineRule": "exact"})
            rp = etree.SubElement(ppr, W + "rPr")
            etree.SubElement(rp, W + "sz", {W + "val": "2"})


# Letter spacing and blanks as Hangul lays them out (measured with native .hwpx lines in Hangul and the
# same lines in desktop Word): Hangul's letter spacing is a percent of each glyph's own width (a full
# Hangul syllable: the character size; Latin letters, digits and blanks: about half of it), and a blank
# in Hangul is wider than the same font's blank in Word (word_fonts.space_extra). Word's w:spacing is
# one fixed amount per run, so a text run is cut where the glyph class changes.
GLYPH_SPACING = True
LOCK_CHAR_SLACK = -8  # twips per character taken off (negative) in paragraphs whose Hangul lines are kept
LOCK_CHAR_SCALE = 0  # Word-only character width (%) in paragraphs whose Hangul lines are kept (0: none)
LOCK_PAGE_MODE = "hybrid"  # Hangul's page starts in Word: "hard" breaks, or "soft" keep-together chains
LOCK_SOFT_CHAINS = False  # with hard breaks too: keep each Hangul page together as a chain
LOCK_BOTTOM_SLACK = 400  # twips Word may run past Hangul's bottom margin when Hangul's page starts are kept


def _demote_risky_pages(blocks: list) -> None:
    """Hard page breaks only after a Hangul page of text: a table or drawing on the page may come out taller
    in Word, and a forced break after it would leave its last bit alone on a page."""
    risky = False
    for b in blocks:
        if isinstance(b, M.Table):
            risky = True
            continue
        if not isinstance(b, M.Paragraph):
            continue
        if b.page_break:
            risky = False
        elif b.ppr.get("_page_lock"):
            if risky:
                b.ppr["_page_soft"] = True
            risky = False
        for it in b.items:
            if isinstance(it, (M.Image, M.Shape, M.Equation)):
                risky = True
            elif isinstance(it, M.LockBreak) and it.kind != "line":
                if risky:
                    it.kind = "line"
                risky = False
        if b.after:
            risky = True


def _soft_keeps(blocks: list) -> None:
    """Hangul's page as a keep-together chain: every paragraph but the page's last keeps with the next,
    and a paragraph wholly on one page keeps its lines. Word moves a chain whole only when it fits a page."""
    for i, b in enumerate(blocks):
        if not isinstance(b, M.Paragraph) or not b.ppr.get("_locked") or b.after:
            continue
        nxt = blocks[i + 1] if i + 1 < len(blocks) else None
        split = any(isinstance(it, M.LockBreak) and it.kind != "line" for it in b.items)
        if not split:
            b.ppr["_soft_lines"] = True
        if isinstance(nxt, M.Paragraph) and not (nxt.page_break or nxt.ppr.get("_page_lock")):
            b.ppr["_soft_next"] = True


def _has_page_lock(blocks: list) -> bool:
    for b in blocks:
        if isinstance(b, M.Paragraph):
            if b.ppr.get("_page_lock") or any(isinstance(i, M.LockBreak) and i.kind != "line" for i in b.items):
                return True
    return False

SUBSTITUTE_FONTS = False  # measurement: draw Hangul-only fonts in their fallback, as a Word-only PC does


def _substitute(name):
    if name and (is_hangul_only(name) or (SUBSTITUTE_FONTS == "all" and name in HANGUL_TTF)):
        alt, _ = fallback(name)
        return alt or name
    return name


def _char_class(ch: str) -> str:
    if ch == " ":
        return "space"
    if ch in "\t\n":
        return "ctl"
    if unicodedata.east_asian_width(ch) in ("W", "F", "A") and ord(ch) > 0x2000:
        return "full"
    return "half"


def _glyph_spacing(text: str, rpr: dict) -> list[tuple[str, int]] | None:
    """Text cut into (chunk, w:spacing twips) pieces, or None when one run says it all."""
    pct_full, pct_half = rpr.get("spacing_pct") or (0, 0)
    fonts = rpr.get("fonts") or {}
    size = (rpr.get("sz") or 20) * 10  # twips
    ratio = (rpr.get("w") or 100) / 100
    face = fonts.get("ascii") or fonts.get("eastAsia") or ""
    extra = space_extra(_substitute(face) if SUBSTITUTE_FONTS else face)
    if not pct_full and not pct_half and not (extra and " " in text):
        return None
    amount = {"full": pct_full / 100 * size * ratio, "half": pct_half / 100 * size * ratio * 0.5,
              "space": pct_half / 100 * size * ratio * 0.5 + extra * size * ratio, "ctl": 0.0}
    out: list[tuple[str, int]] = []
    for ch in text:
        sp = int(round(amount[_char_class(ch)]))
        sp = max(-31680, min(31680, sp))
        if out and (out[-1][1] == sp or ch in "\t\n"):
            out[-1] = (out[-1][0] + ch, out[-1][1])
        else:
            out.append((ch, sp))
    return out


def _vml_num(v: float) -> str:
    s = f"{v:.2f}".rstrip("0").rstrip(".")
    return s if s not in ("", "-0") else "0"


def _vml_position(shp: M.Shape, n: int) -> list:
    out = [f"mso-position-horizontal-relative:{shp.h_rel}", f"mso-position-vertical-relative:{shp.v_rel}"]
    out.append(f"mso-position-horizontal:{shp.h_align}" if shp.h_align else f"margin-left:{_vml_num(shp.x)}pt")
    out.append(f"mso-position-vertical:{shp.v_align}" if shp.v_align else f"margin-top:{_vml_num(shp.y)}pt")
    out.append(f"z-index:{-(251658240 - shp.z) if shp.behind else shp.z + 1}")
    for side, v in zip(("left", "top", "right", "bottom"), shp.dist):
        if v:
            out.append(f"mso-wrap-distance-{side}:{_vml_num(v)}pt")
    return out


def _alternate(parent, word, other) -> None:
    """A value only Word should use: mc:AlternateContent whose w14 choice Word takes, while a reader
    without w14 (desktop Hangul's DOCX import, measured) takes the fallback."""
    ac = etree.SubElement(parent, MC + "AlternateContent")
    word(etree.SubElement(ac, MC + "Choice", Requires="w14"))
    other(etree.SubElement(ac, MC + "Fallback"))


def _word_row_height(row: M.Row, table_margins: dict) -> int:
    """Hangul's row height (cell size: margins and the line between rows included) as Word's trHeight.

    Measured in desktop Word: an "at least" row comes out as trHeight + the cells' top and bottom
    margins + the row's top border, so those are taken off here to keep Hangul's row pitch.
    """
    h = row.height
    if (row.height_rule or "atLeast") != "atLeast":
        return h
    margins = border = 0
    for cell in row.cells:
        m = cell.margins or table_margins
        margins = max(margins, (m.get("top") or 0) + (m.get("bottom") or 0))
        b = (cell.borders or {}).get("top")
        if b and b[1]:
            border = max(border, int(b[1]))
    return max(20, h - margins - int(round(border * 2.5)))


def _count(blocks) -> int:
    return len(blocks)


def _without_page_fields(blocks: list) -> list:
    out = []
    for b in blocks:
        if isinstance(b, M.Paragraph):
            items = [i for i in b.items if not (isinstance(i, M.Field) and i.kind in ("PAGE", "NUMPAGES"))]
            if any(isinstance(i, M.Field) for i in b.items) and not any(
                    isinstance(i, M.Text) and i.text.strip(" -") for i in items):
                items = []
            out.append(M.Paragraph(ppr=b.ppr, mark_rpr=b.mark_rpr, items=items))
        else:
            out.append(b)
    return out


def _all_rprs(model: M.Document):
    seen = set()

    def walk_items(items):
        for it in items:
            r = getattr(it, "rpr", None)
            if isinstance(r, dict) and id(r) not in seen:
                seen.add(id(r))
                yield r
            if isinstance(it, M.Hyperlink):
                yield from walk_items(it.items)
            if isinstance(it, M.NoteRef):
                yield from walk_blocks(it.blocks)
            if isinstance(it, M.Shape):
                yield from walk_blocks(it.blocks)
                for c in it.children:
                    yield from walk_blocks(c.blocks)

    def walk_blocks(blocks):
        for b in blocks:
            if isinstance(b, M.Paragraph):
                yield from walk_items(b.items)
                yield from walk_blocks(b.after)
            elif isinstance(b, M.Table):
                for row in b.rows:
                    for c in row.cells:
                        yield from walk_blocks(c.blocks)

    if model.default_rpr:
        yield model.default_rpr
    for s in model.sections:
        yield from walk_blocks(s.blocks)
        for hf in (s.headers, s.footers):
            for blocks in (hf.default, hf.first, hf.even):
                if blocks:
                    yield from walk_blocks(blocks)
