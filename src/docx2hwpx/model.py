"""Intermediate model shared by both directions.

Word -> Hangul: docx_reader fills it, writer.py writes .hwpx.
Hangul -> Word: hwpx_reader fills it, docx_writer.py writes .docx.

Lengths are kept in Word units (twips = 1/20 pt, EMU for drawings); the .hwpx writer converts to
HWPUNIT (1/100 pt = twips * 5) and the .hwpx reader converts from it (twips = HWPUNIT / 5).
Run and paragraph properties are already resolved (docDefaults -> styles -> direct formatting).
The `ppr`/`rpr` dicts are direction-specific: each reader fills the keys its writer reads
(hwpx_reader documents the Word-ready keys it uses).
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Union


@dataclass
class Text:
    text: str
    rpr: dict


@dataclass
class Field:
    kind: str  # "PAGE" | "NUMPAGES" | "NOTEREF" (the number mark inside a footnote/endnote)
    rpr: dict
    fmt: str = "DIGIT"


@dataclass
class NoteRef:
    kind: str  # "footnote" | "endnote"
    blocks: list
    rpr: dict


@dataclass
class Hyperlink:
    url: str | None  # None: an internal anchor (kept as text)
    items: list


@dataclass
class Image:
    data: bytes
    fmt: str
    cx: int  # EMU
    cy: int  # EMU
    rpr: dict
    floating: bool = False
    anchor: dict | None = None  # floating placement read from wp:anchor (EMU offsets)


@dataclass
class LockBreak:
    """Hangul -> Word: where Hangul starts a new line (or page/column) inside a paragraph. Written only when
    Hangul's own breaks are kept, as a break Word takes and Hangul's DOCX import skips."""
    kind: str = "line"  # "line" | "page" | "column"
    rpr: dict = field(default_factory=dict)


@dataclass
class Bookmark:
    name: str


@dataclass
class Comment:
    """A memo anchored on a text range: a start mark and an end mark share cid."""
    cid: int
    start: bool
    blocks: list = field(default_factory=list)
    author: str = ""
    date: str | None = None


@dataclass
class Equation:
    latex: str | None  # None: the equation script could not be read
    script: str
    rpr: dict


@dataclass
class Shape:
    """A drawing object (Hangul -> Word): rectangle, ellipse, line, polygon or text box.

    Sizes and positions are in points; a shape inside a Hangul drawing group is already moved and
    scaled to the group's drawn place. Written as VML (what desktop Hangul's own .docx export writes).
    """
    kind: str  # "rect" | "oval" | "line" | "polyline"
    w: float
    h: float
    x: float = 0.0  # offset from the anchor frame (floating) in pt
    y: float = 0.0
    floating: bool = True
    h_rel: str = "column"  # VML mso-position-horizontal-relative: page | margin | text | char
    v_rel: str = "text"  # page | margin | text | line
    h_align: str | None = None  # left | center | right (instead of x)
    v_align: str | None = None  # top | center | bottom (instead of y)
    wrap: str = "topAndBottom"  # square | topAndBottom | none
    behind: bool = False
    z: int = 0
    stroke: tuple | None = None  # (color "RRGGBB", weight pt, dash or None)
    fill: str | None = None  # "RRGGBB"
    points: list = field(default_factory=list)  # polyline / line points in pt, relative to the shape box
    radius: float = 0.0  # rounded corners (fraction 0..0.5)
    blocks: list = field(default_factory=list)  # text box contents
    inset: tuple = (2.83, 2.83, 2.83, 2.83)  # left, top, right, bottom (pt)
    v_anchor: str = "top"  # text box contents: top | middle | bottom
    image: Image | None = None  # a picture placed inside a drawing group
    children: list = field(default_factory=list)  # kind "group": shapes placed in the group's box (pt)
    dist: tuple = (0.0, 0.0, 0.0, 0.0)  # distance from wrapped text: left, top, right, bottom (pt)
    fit_text: bool = False  # the text box grows with its contents


Inline = Union[Text, Field, NoteRef, Hyperlink, Image, Bookmark, Equation, Comment, Shape, LockBreak]


@dataclass
class Paragraph:
    ppr: dict
    mark_rpr: dict
    items: list = field(default_factory=list)
    style_id: str | None = None
    num: tuple | None = None  # (numId, ilvl)
    page_break: bool = False  # starts on a new page (hp:p pageBreak)
    column_break: bool = False
    after: list = field(default_factory=list)  # blocks pulled out of the paragraph (text box contents)

    def is_empty(self) -> bool:
        return not self.items and not self.after


@dataclass
class Cell:
    blocks: list
    span: int = 1
    vmerge: str | None = None  # "restart" | "continue" | None
    width: int | None = None  # twips (tcW dxa)
    borders: dict = field(default_factory=dict)  # side -> (val, sz, color) or None
    fill: str | None = None
    valign: str | None = None  # top|center|bottom
    margins: dict = field(default_factory=dict)  # side -> twips
    text_dir: str | None = None  # "tbRl" for vertical text


@dataclass
class Row:
    cells: list
    height: int | None = None
    height_rule: str | None = None
    header: bool = False
    text_filled: bool = False  # Hangul took the height from a cell's own text (Word: no minimum needed)


@dataclass
class Table:
    grid: list  # column widths, twips
    rows: list
    width: tuple | None = None  # (w, type)
    jc: str | None = None
    indent: int = 0
    cell_margins: dict = field(default_factory=dict)  # side -> twips
    page_break: bool = False  # Hangul -> Word: the table starts a new page
    column_break: bool = False
    float: dict | None = None  # Hangul -> Word: w:tblpPr attributes of a table placed outside the text flow
    split: str = "CELL"  # Hangul -> Word: how the table may break across pages (CELL, TABLE: rows only, NONE)


@dataclass
class HeaderFooterSet:
    default: list | None = None
    first: list | None = None
    even: list | None = None


@dataclass
class Section:
    page_w: int = 11906
    page_h: int = 16838
    landscape: bool = False
    margins: dict = field(default_factory=lambda: {"top": 1440, "bottom": 1440, "left": 1440, "right": 1440,
                                                   "header": 720, "footer": 720, "gutter": 0})
    cols: int = 1
    col_space: int = 720
    col_sep: bool = False
    col_widths: list | None = None  # [(w, space)] when not equal
    start_type: str = "nextPage"
    title_pg: bool = False
    hide_first: tuple = ()  # Hangul -> Word: what the first page hides ("header", "footer", "pagenum")
    pg_start: int | None = None
    pg_fmt: str | None = None
    line_pitch: int | None = None  # docGrid of type lines: every line snaps to this pitch (twips)
    gutter_top: bool = False
    page_borders: dict | None = None  # side -> (val, sz, color, space); "offset_from": page|text
    footnote_pr: dict | None = None  # {"fmt", "restart", "start", "pos"}
    background: "Image | None" = None  # Hangul -> Word: a page background picture (drawn behind the text)
    endnote_pr: dict | None = None
    headers: HeaderFooterSet = field(default_factory=HeaderFooterSet)
    footers: HeaderFooterSet = field(default_factory=HeaderFooterSet)
    blocks: list = field(default_factory=list)


@dataclass
class Document:
    sections: list
    even_odd_headers: bool = False
    numbering: dict = field(default_factory=dict)  # numId -> {ilvl: level dict}
    default_para: "Paragraph | None" = None  # an empty Normal paragraph (anchor for a table with no text after)
    default_rpr: dict = field(default_factory=dict)  # Hangul -> Word: the base character shape (Normal)
    default_ppr: dict = field(default_factory=dict)  # Hangul -> Word: the base paragraph shape (Normal)
    default_tab: int = 800  # twips
    title: str = ""
