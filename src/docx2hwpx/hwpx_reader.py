"""Read a Hangul document (.hwpx, or .hwp converted in memory) into the intermediate model.

The .hwpx package is read as plain OWPML XML (Contents/header.xml + Contents/sectionN.xml). An .hwp
file is opened with python-hwpx (`HwpxDocument.open`), which converts it to the same package in
memory; the .hwp file itself is only read, never written.

Every length goes into the model in Word units (twips = HWPUNIT / 5, EMU = HWPUNIT * 127), and the
`ppr`/`rpr` dicts carry Word-ready values for docx_writer:

  rpr: fonts {ascii,hAnsi,eastAsia,cs}, sz (half-points), b, i, u (Word underline value), u_color,
       strike, dstrike, color (RRGGBB), shd (RRGGBB), vertAlign, spacing (twips), w (percent),
       position (half-points), outline, shadow, emboss, imprint
  ppr: jc, ind_left, ind_right, ind_first, ind_hanging, before, after, line, line_rule, keepNext,
       keepLines, pageBreakBefore, widowControl, autoSpaceDE, autoSpaceDN, snapToGrid, tabs
       [(val, pos, leader)], pBdr {side: (val, sz, color, space)}, shd, outline_lvl, textDirection

Anything Word cannot hold (shapes, OLE, charts, memos, master pages, ...) is counted in the LossLog.
"""
from __future__ import annotations

import io
import posixpath
import re
import warnings
import zipfile
from collections import Counter

from lxml import etree

from . import model as M
from .losses import LossLog
from .word_fonts import repair_name

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
MAX_ENTRIES = 20000
MAX_TOTAL = 1 << 30  # uncompressed bytes
MAX_PART = 256 << 20

DEFAULT_FACE = "함초롬바탕"
DEFAULT_RPR = {"sz": 20, "fonts": {"ascii": DEFAULT_FACE, "hAnsi": DEFAULT_FACE, "eastAsia": DEFAULT_FACE,
                                   "cs": DEFAULT_FACE}}

ALIGN = {"LEFT": "left", "RIGHT": "right", "CENTER": "center", "JUSTIFY": "both", "DISTRIBUTE": "distribute",
         "DISTRIBUTE_SPACE": "distribute"}
UNDERLINE = {"SOLID": "single", "DASH": "dash", "DOT": "dotted", "DASH_DOT": "dotDash",
             "DASH_DOT_DOT": "dotDotDash", "LONG_DASH": "dashLong", "CIRCLE": "dotted", "DOUBLE_SLIM": "double",
             "SLIM_THICK": "double", "THICK_SLIM": "double", "SLIM_THICK_SLIM": "double", "WAVE": "wave",
             "DOUBLE_WAVE": "wavyDouble", "THICK_3D": "thick", "THICK_3D_REVERS": "thick", "3D": "single",
             "3D_REVERS": "single"}
BORDER = {"SOLID": "single", "DASH": "dashed", "DOT": "dotted", "DASH_DOT": "dotDash",
          "DASH_DOT_DOT": "dotDotDash", "LONG_DASH": "dashed", "CIRCLE": "dotted", "DOUBLE_SLIM": "double",
          "SLIM_THICK": "thinThickSmallGap", "THICK_SLIM": "thickThinSmallGap",
          "SLIM_THICK_SLIM": "thinThickThinSmallGap", "WAVE": "wave", "DOUBLE_WAVE": "doubleWave",
          "THICK_3D": "threeDEmboss", "THICK_3D_REVERS": "threeDEngrave", "3D": "threeDEmboss",
          "3D_REVERS": "threeDEngrave"}
LEADER = {"SOLID": "underscore", "DASH": "dot", "DOT": "dot", "DASH_DOT": "dot", "DASH_DOT_DOT": "dot",
          "LONG_DASH": "hyphen", "CIRCLE": "middleDot", "DOUBLE_SLIM": "heavy", "SLIM_THICK": "heavy",
          "THICK_SLIM": "heavy", "SLIM_THICK_SLIM": "heavy"}
TAB_TYPE = {"LEFT": "left", "RIGHT": "right", "CENTER": "center", "DECIMAL": "decimal"}
NUM_FMT = {"DIGIT": "decimal", "CIRCLED_DIGIT": "decimalEnclosedCircle", "ROMAN_CAPITAL": "upperRoman",
           "ROMAN_SMALL": "lowerRoman", "LATIN_CAPITAL": "upperLetter", "LATIN_SMALL": "lowerLetter",
           "CIRCLED_LATIN_CAPITAL": "upperLetter", "CIRCLED_LATIN_SMALL": "lowerLetter",
           "HANGUL_SYLLABLE": "ganada", "CIRCLED_HANGUL_SYLLABLE": "ganada", "HANGUL_JAMO": "chosung",
           "CIRCLED_HANGUL_JAMO": "chosung", "HANGUL_PHONETIC": "koreanDigital", "IDEOGRAPH": "chineseCounting",
           "CIRCLED_IDEOGRAPH": "ideographEnclosedCircle", "DECAGON_CIRCLE": "decimal",
           "DECAGON_CIRCLE_HANJA": "decimal", "SYMBOL": "decimal", "USER_CHAR": "decimal"}
PAGE_NUM_FMT = {"DIGIT": "decimal", "ROMAN_CAPITAL": "upperRoman", "ROMAN_SMALL": "lowerRoman",
                "LATIN_CAPITAL": "upperLetter", "LATIN_SMALL": "lowerLetter", "HANGUL_SYLLABLE": "ganada",
                "HANGUL_JAMO": "chosung", "CIRCLED_DIGIT": "decimalEnclosedCircle",
                "IDEOGRAPH": "chineseCounting"}
NOTE_RESTART = {"CONTINUOUS": "continuous", "ON_SECTION": "eachSect", "ON_PAGE": "eachPage"}
IMAGE_EXT = {"png": "png", "jpg": "jpg", "jpeg": "jpg", "gif": "gif", "bmp": "bmp", "tif": "tif", "tiff": "tif",
             "emf": "emf", "wmf": "wmf"}
SHAPES = {"rect", "ellipse", "arc", "polygon", "curve", "line", "connectLine", "container", "textart"}
FORMS = {"btn", "radioBtn", "checkBtn", "comboBox", "edit", "listBox", "scrollBar"}
# what python-hwpx could not carry out of an .hwp file -> loss feature
HWP5_SKIP = {"memo-body": "comment", "track-changes": "tracked_change", "doc-history": "doc_history",
             "control-eqed": "equation_dropped", "equation-caption": "equation_dropped", "control-form": "form_control",
             "master-page": "master_page", "presentation": "presentation", "compose-frame": "shape",
             "control-gso": "shape", "shape-data": "shape", "ole-object-type": "ole_dropped",
             "ole-draw-aspect": "ole_dropped", "picture-effects": "picture_effect", "textart-code": "textart"}
CTRLS = {"fieldBegin", "fieldEnd", "bookmark", "autoNum", "newNum", "pageNum", "pageHiding", "header", "footer",
         "footNote", "endNote", "colPr", "indexmark", "hiddenComment", "pageNumCtrl"}

_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


class HangulReadError(Exception):
    """The file is not a readable Hangul document; message is Korean, one line."""


def L(tag) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def kids(el, name: str | None = None):
    if el is None:
        return []
    return [c for c in el if isinstance(c.tag, str) and (name is None or L(c.tag) == name)]


def kid(el, name: str):
    if el is None:
        return None
    for c in el:
        if isinstance(c.tag, str) and L(c.tag) == name:
            return c
    return None


def to_int(v, default: int = 0) -> int:
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return default


def tw(hwpunit) -> int:
    """HWPUNIT (1/100 pt) -> twips (1/20 pt)."""
    return int(round(to_int(hwpunit) / 5))


def color(v) -> str | None:
    if not v or v == "none":
        return None
    v = v.strip().lstrip("#")
    if len(v) == 8:  # AARRGGBB
        v = v[2:]
    if len(v) != 6 or not re.fullmatch(r"[0-9A-Fa-f]{6}", v):
        return None
    return v.upper()


def border_sz(width: str | None) -> int:
    """'0.12 mm' -> eighths of a point (2..96)."""
    m = re.match(r"\s*([\d.]+)\s*mm", width or "")
    mm = float(m.group(1)) if m else 0.12
    return max(2, min(96, int(round(mm * 72 / 25.4 * 8))))


def clean_text(s: str) -> str:
    return _BAD_XML.sub("", s or "")


def effective(el):
    """Children of el with hp:switch resolved (the HwpUnitChar case if present, else the default)."""
    out = []
    for c in kids(el):
        if L(c.tag) == "switch":
            case = kid(c, "case")
            default = kid(c, "default")
            pick = case if case is not None else default
            out.extend(kids(pick))
        else:
            out.append(c)
    return out


def switch_value(el, name: str, base_char: int = 1000):
    """A length element (hc:left value=.. unit=..) under el, in HWPUNIT, resolving hp:switch.

    Desktop Hangul writes the real value in the HwpUnitChar case (unit HWPUNIT or CHAR) and twice the
    value in the default branch; a plain element (no switch) is read like the default branch.
    """
    for c in kids(el):
        if L(c.tag) != "switch":
            continue
        case = kid(c, "case")
        if case is not None:
            hit = next((e for e in case.iter() if isinstance(e.tag, str) and L(e.tag) == name), None)
            if hit is not None and (hit.get("unit") or "HWPUNIT") == "HWPUNIT":
                return to_int(hit.get("value"))
        default = kid(c, "default")
        if default is not None:
            hit = next((e for e in default.iter() if isinstance(e.tag, str) and L(e.tag) == name), None)
            if hit is not None:
                return to_int(hit.get("value")) // 2
    hit = next((e for e in el.iter() if isinstance(e.tag, str) and L(e.tag) == name
                and not any(L(a.tag) == "switch" for a in e.iterancestors())), None)
    if hit is None:
        return None
    v = to_int(hit.get("value"))
    if (hit.get("unit") or "") == "CHAR":
        return v * base_char
    return v // 2


# ----------------------------------------------------------------------------- package

def open_package(source, losses: LossLog) -> dict[str, bytes]:
    """The package parts of a .hwpx or .hwp file, by name. Raises HangulReadError."""
    try:
        with open(source, "rb") as fh:
            head = fh.read(8)
    except OSError:
        raise HangulReadError("원본 파일을 읽을 수 없습니다.")
    if head == OLE_MAGIC:
        return _open_hwp(source, losses)
    if not zipfile.is_zipfile(source):
        raise HangulReadError("한글 문서(.hwpx/.hwp)가 아니거나 파일이 손상되었습니다.")
    try:
        with zipfile.ZipFile(source) as z:
            return _read_zip(z)
    except HangulReadError:
        raise
    except (zipfile.BadZipFile, EOFError, OSError, ValueError, RuntimeError):
        raise HangulReadError("한글 문서(.hwpx)가 손상되어 읽을 수 없습니다.")


def _read_zip(z: zipfile.ZipFile) -> dict[str, bytes]:
    infos = [i for i in z.infolist() if not i.is_dir()]
    if len(infos) > MAX_ENTRIES or sum(i.file_size for i in infos) > MAX_TOTAL:
        raise HangulReadError("문서가 너무 커서 바꿀 수 없습니다.")
    names = {i.filename for i in infos}
    if not any(re.match(r"(?i)contents/section\d+\.xml$", n) for n in names):
        if "word/document.xml" in names:
            raise HangulReadError("워드 문서입니다. 확장자를 .docx 로 바꾼 뒤 다시 시도해 주세요.")
        raise HangulReadError("한글 문서(.hwpx)가 아니거나 파일이 손상되었습니다.")
    manifest = None
    for n in names:
        if n.lower() == "meta-inf/manifest.xml":
            manifest = z.read(n)
    if manifest and b"encryption-data" in manifest:
        raise HangulReadError("암호가 걸린 문서는 바꿀 수 없습니다. 한/글에서 암호를 푼 뒤 다시 시도해 주세요.")
    files = {}
    for i in infos:
        if i.file_size > MAX_PART:
            raise HangulReadError("문서가 너무 커서 바꿀 수 없습니다.")
        files[i.filename] = z.read(i.filename)
    return files


def _open_hwp(source, losses: LossLog) -> dict[str, bytes]:
    try:
        import hwpx
        from hwpx.errors import Hwp5Error
    except Exception:  # noqa: BLE001
        raise HangulReadError("한글(.hwp) 문서를 여는 부품을 불러오지 못했습니다.")
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            doc = hwpx.HwpxDocument.open(str(source))
    except Hwp5Error as ex:
        code = getattr(ex, "code", "") or ""
        msg = {
            "hwp5-password": "암호가 걸린 한글 문서는 바꿀 수 없습니다. 한/글에서 암호를 푼 뒤 다시 시도해 주세요.",
            "hwp5-distribution": "배포용 한글 문서는 바꿀 수 없습니다. 한/글에서 일반 문서로 저장한 뒤 다시 시도해 주세요.",
            "hwp5-drm": "보안(DRM)이 걸린 한글 문서는 바꿀 수 없습니다.",
            "hwp5-not-hwp5": "한글 문서(.hwp)가 아닙니다. (예전 워드 .doc 파일일 수 있습니다)",
            "hwp5-version-unsupported": "너무 오래된 한글 문서 형식이라 바꿀 수 없습니다. 한/글에서 다시 저장해 주세요.",
            "hwp5-limit-exceeded": "문서가 너무 크거나 복잡해서 바꿀 수 없습니다.",
        }.get(code, "한글 문서(.hwp)가 손상되어 읽을 수 없습니다.")
        raise HangulReadError(msg)
    except MemoryError:
        raise HangulReadError("문서가 너무 커서 바꿀 수 없습니다.")
    except Exception:  # noqa: BLE001
        raise HangulReadError("한글 문서(.hwp)가 손상되어 읽을 수 없습니다.")
    report = getattr(doc, "conversion_report", None)
    if report is not None:
        for kind, n in dict(report.unconverted).items():
            losses.add(HWP5_SKIP.get(kind, "hwp_other"), int(n))
    try:
        data = doc.to_bytes()
    except Exception:  # noqa: BLE001 - fall back to the raw converted package
        try:
            from hwpx.hwp5.package import convert, to_hwpx_bytes

            with open(source, "rb") as fh:
                data = to_hwpx_bytes(convert(fh.read()).files)
        except Exception:  # noqa: BLE001
            raise HangulReadError("한글 문서(.hwp)를 읽는 중 오류가 났습니다.")
    finally:
        try:
            doc.close()
        except Exception:  # noqa: BLE001
            pass
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return _read_zip(z)


# ----------------------------------------------------------------------------- reader

class _Story:
    """Per-story state (body, a header, a note, a cell list share the field stack of their story)."""

    def __init__(self):
        self.fields: list[dict] = []  # open fields: {"type", "id", "link"}
        self.deleting = False
        self.markpen: str | None = None


class HwpxReader:
    def __init__(self, files: dict[str, bytes], losses: LossLog):
        self.files = files
        self.lower = {n.lower(): n for n in files}
        self.losses = losses
        self._xml_cache: dict[str, object] = {}
        self.bin_items: dict[str, str] = {}  # manifest id -> part name
        self.section_parts: list[str] = []
        self._read_manifest()
        self._read_header()
        self.numbering_out: dict[str, dict] = {}  # Word numId -> {"levels": {ilvl: lvl}}
        self._num_ids: dict[tuple, str] = {}
        self.seq = Counter()  # caption numbers (picture/table/equation)
        self.comment_seq = 0
        self.title = ""
        self.keep_breaks = False  # mark where Hangul broke lines and pages (Word keeps them, see LockBreak)
        self.lock_count = 0  # paragraphs whose lines were kept
        self.lock_skipped = 0  # paragraphs whose line starts did not fit their text (left to Word)

    # ------------------------------------------------------------------ package
    def part(self, name: str) -> bytes | None:
        real = self.lower.get(name.lower())
        return self.files.get(real) if real else None

    def xml(self, name: str):
        if name not in self._xml_cache:
            data = self.part(name)
            root = None
            if data is not None:
                try:
                    root = etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, huge_tree=True,
                                                                         remove_comments=True))
                except etree.XMLSyntaxError:
                    root = None
            self._xml_cache[name] = root
        return self._xml_cache[name]

    def _read_manifest(self):
        hpf_name = next((n for n in self.files if n.lower().endswith("content.hpf")), None)
        sections = []
        if hpf_name:
            root = self.xml(hpf_name)
            base = posixpath.dirname(hpf_name)
            if root is not None:
                items = {}
                for it in root.iter():
                    if L(it.tag) == "item":
                        href = it.get("href") or ""
                        name = href if self.part(href) is not None else posixpath.normpath(posixpath.join(base, href))
                        items[it.get("id")] = name
                        self.bin_items[it.get("id")] = name
                for ref in root.iter():
                    if L(ref.tag) == "itemref":
                        name = items.get(ref.get("idref"))
                        if name and re.search(r"(?i)section\d+\.xml$", name) and self.part(name) is not None:
                            sections.append(name)
        if not sections:
            found = [n for n in self.files if re.match(r"(?i)contents/section(\d+)\.xml$", n)]
            sections = sorted(found, key=lambda n: int(re.search(r"(\d+)\.xml$", n).group(1)))
        self.section_parts = sections
        self.title = ""

    # ------------------------------------------------------------------ header
    def _read_header(self):
        head = None
        name = next((n for n in self.files if re.match(r"(?i)contents/header\.xml$", n)), None)
        if name:
            head = self.xml(name)
        self.head = head
        # A document Hangul made from Word keeps Word's line model (targetProgram MS_WORD): its line
        # percent is a multiple of the font's own line. A native Hangul document measures the line
        # percent against the character size, which Word expresses as an "at least" line pitch.
        self.native_lines = True
        self.fonts: dict[str, dict[str, str]] = {}
        self.charpr: dict[str, object] = {}
        self.parapr: dict[str, object] = {}
        self.bfills: dict[str, dict] = {}
        self.tabprs: dict[str, list] = {}
        self.numberings: dict[str, dict] = {}
        self.bullets: dict[str, tuple] = {}
        self.styles: dict[str, dict] = {}
        self._rpr_cache: dict[str, dict] = {}
        self._ppr_cache: dict[str, tuple] = {}
        if head is None:
            return
        repaired: set[str] = set()
        for el in head.iter():
            if not isinstance(el.tag, str):
                continue
            t = L(el.tag)
            if t == "fontface":
                lang = el.get("lang") or ""
                faces = {}
                for f in kids(el, "font"):
                    face = f.get("face") or ""
                    fixed = repair_name(face)
                    if fixed != face and face not in repaired:
                        repaired.add(face)
                        self.losses.add("font_name_repaired")
                    faces[f.get("id")] = fixed
                self.fonts[lang] = faces
            elif t == "charPr":
                self.charpr[el.get("id")] = el
            elif t == "paraPr":
                self.parapr[el.get("id")] = el
            elif t == "borderFill":
                self.bfills[el.get("id")] = self._border_fill(el)
            elif t == "tabPr":
                self.tabprs[el.get("id")] = self._tab_pr(el)
            elif t == "numbering":
                levels = {}
                for ph in el.iter():
                    if L(ph.tag) == "paraHead":
                        levels[to_int(ph.get("level"), 1)] = {
                            "start": to_int(ph.get("start"), 1), "fmt": ph.get("numFormat") or "DIGIT",
                            "text": ph.text or "", "char": ph.get("charPrIDRef"), "align": ph.get("align") or "LEFT",
                            "auto_indent": ph.get("autoIndent") == "1"}
                self.numberings[el.get("id")] = {"start": to_int(el.get("start"), 1), "levels": levels}
            elif t == "bullet":
                ph = kid(el, "paraHead")
                self.bullets[el.get("id")] = (el.get("char") or "•", ph.get("charPrIDRef") if ph is not None else None,
                                              el.get("useImage") == "1")
            elif t == "style":
                self.styles[el.get("id")] = dict(el.attrib)
            elif t == "compatibleDocument":
                self.native_lines = (el.get("targetProgram") or "HWP201X") != "MS_WORD"
        if head.find(".//{*}masterPage") is not None:
            self.losses.add("master_page")

    def _border_fill(self, el) -> dict:
        out = {"sides": {}, "fill": None, "diag": False, "image": False}
        for side in ("left", "right", "top", "bottom"):
            b = kid(el, side + "Border")
            if b is None or (b.get("type") or "NONE") == "NONE":
                out["sides"][side] = None
            else:
                out["sides"][side] = (BORDER.get(b.get("type"), "single"), border_sz(b.get("width")),
                                      color(b.get("color")) or "000000")
        for d in ("slash", "backSlash"):
            s = kid(el, d)
            if s is not None and (s.get("type") or "NONE") != "NONE":
                out["diag"] = True
        fb = kid(el, "fillBrush")
        if fb is not None:
            wb = kid(fb, "winBrush")
            if wb is not None and color(wb.get("faceColor")) and to_int(wb.get("alpha"), 0) < 255:
                out["fill"] = color(wb.get("faceColor"))
            gr = kid(fb, "gradation")
            if gr is not None and out["fill"] is None:
                cs = [color(c.get("value")) for c in kids(gr, "color")]
                cs = [c for c in cs if c]
                if cs:
                    out["fill"] = cs[0]
                    out["gradient"] = True
            ib = kid(fb, "imgBrush")
            if ib is not None:
                out["image"] = True
                img = next((e for e in ib.iter() if isinstance(e.tag, str) and L(e.tag) == "img"), None)
                if img is not None:
                    out["image_ref"] = img.get("binaryItemIDRef")
        return out

    def _tab_pr(self, el) -> list:
        """Tab stops; desktop Hangul writes one hp:switch per stop (real value in the case branch)."""
        found = []  # (tabItem, real HWPUNIT pos)
        for c in kids(el):
            n = L(c.tag)
            if n == "tabItem":
                found.append((c, to_int(c.get("pos")) // 2))
            elif n == "switch":
                case, default = kid(c, "case"), kid(c, "default")
                hits = [t for t in kids(case, "tabItem")] if case is not None else []
                if hits and all((t.get("unit") or "HWPUNIT") == "HWPUNIT" for t in hits):
                    found.extend((t, to_int(t.get("pos"))) for t in hits)
                elif default is not None:
                    found.extend((t, to_int(t.get("pos")) // 2) for t in kids(default, "tabItem"))
        return [(TAB_TYPE.get(t.get("type") or "LEFT", "left"), pos, LEADER.get(t.get("leader") or "NONE"))
                for t, pos in found]

    # ------------------------------------------------------------------ shapes
    def rpr(self, cid) -> dict:
        cid = cid if cid is not None else "0"
        if cid in self._rpr_cache:
            return self._rpr_cache[cid]
        el = self.charpr.get(cid)
        if el is None:
            el = self.charpr.get("0")
        if el is None:
            r = {k: (dict(v) if isinstance(v, dict) else v) for k, v in DEFAULT_RPR.items()}
            self._rpr_cache[cid] = r
            return r
        r: dict = {}
        height = to_int(el.get("height"), 1000)
        r["sz"] = max(2, min(3276, int(round(height / 50))))
        fr = kid(el, "fontRef")

        def face(lang, key):
            fid = fr.get(key) if fr is not None else None
            return (self.fonts.get(lang) or {}).get(fid) or None

        hangul = face("HANGUL", "hangul") or DEFAULT_FACE
        latin = face("LATIN", "latin") or hangul
        r["fonts"] = {"ascii": latin, "hAnsi": latin, "eastAsia": hangul, "cs": latin}
        c = color(el.get("textColor"))
        if c and c != "000000":
            r["color"] = c
        shade = color(el.get("shadeColor"))
        if shade and shade != "FFFFFF":
            r["shd"] = shade
        for k in kids(el):
            t = L(k.tag)
            if t == "bold":
                r["b"] = True
            elif t == "italic":
                r["i"] = True
            elif t == "underline":
                typ = k.get("type") or "NONE"
                if typ == "BOTTOM":
                    r["u"] = UNDERLINE.get(k.get("shape") or "SOLID", "single")
                    uc = color(k.get("color"))
                    if uc and uc != (r.get("color") or "000000"):
                        r["u_color"] = uc
                elif typ == "CENTER":
                    r["strike"] = True
            elif t == "strikeout":
                shape = k.get("shape") or "NONE"
                if shape not in ("NONE", "3D"):
                    if shape in ("DOUBLE_SLIM", "SLIM_THICK", "THICK_SLIM", "SLIM_THICK_SLIM"):
                        r["dstrike"] = True
                    else:
                        r["strike"] = True
            elif t == "outline":
                if (k.get("type") or "NONE") != "NONE":
                    r["outline"] = True
            elif t == "shadow":
                if (k.get("type") or "NONE") != "NONE":
                    r["shadow"] = True
            elif t == "emboss":
                r["emboss"] = True
            elif t == "engrave":
                r["imprint"] = True
            elif t == "supscript":
                r["vertAlign"] = "superscript"
            elif t == "subscript":
                r["vertAlign"] = "subscript"
            elif t == "ratio":
                w = to_int(k.get("hangul"), 100)
                if w != 100:
                    r["w"] = max(1, min(600, w))
            elif t == "spacing":
                sp = to_int(k.get("hangul"), 0)
                if sp:
                    r["spacing"] = int(round(height / 5 * sp / 100 * CHAR_SPACING_SCALE))
                sp_latin = to_int(k.get("latin"), sp)
                if sp or sp_latin:
                    r["spacing_pct"] = (sp, sp_latin)
            elif t == "offset":
                off = to_int(k.get("hangul"), 0)
                if off:
                    r["position"] = -int(round(r["sz"] * off / 100))
        self._rpr_cache[cid] = r
        return r

    def base_char_size(self) -> int:
        st = self.styles.get("0") or {}
        el = self.charpr.get(st.get("charPrIDRef") or "0")
        return to_int(el.get("height"), 1000) if el is not None else 1000

    def ppr(self, pid) -> tuple[dict, dict | None]:
        """(ppr, heading) for a paraPr id; heading = {"type", "idRef", "level"} or None."""
        pid = pid if pid is not None else "0"
        if pid in self._ppr_cache:
            return self._ppr_cache[pid]
        el = self.parapr.get(pid)
        if el is None:
            el = self.parapr.get("0")
        p: dict = {}
        heading = None
        if el is None:
            p.update(jc="both", line=384, line_rule="auto")
            self._ppr_cache[pid] = (p, None)
            return p, None
        base = self.base_char_size()
        eff = effective(el)
        for k in eff:
            t = L(k.tag)
            if t == "align":
                p["jc"] = ALIGN.get(k.get("horizontal") or "JUSTIFY", "both")
            elif t == "heading":
                typ = k.get("type") or "NONE"
                if typ != "NONE":
                    heading = {"type": typ, "idRef": k.get("idRef") or "0", "level": to_int(k.get("level"))}
            elif t == "breakSetting":
                if k.get("keepWithNext") == "1":
                    p["keepNext"] = True
                if k.get("keepLines") == "1":
                    p["keepLines"] = True
                if k.get("pageBreakBefore") == "1":
                    p["pageBreakBefore"] = True
                p["widowControl"] = k.get("widowOrphan") == "1"
            elif t == "autoSpacing":
                p["autoSpaceDE"] = k.get("eAsianEng") == "1"
                p["autoSpaceDN"] = k.get("eAsianNum") == "1"
            elif t == "border":
                bf = self.bfills.get(k.get("borderFillIDRef") or "")
                if bf:
                    sides = {}
                    offs = {"left": k.get("offsetLeft"), "right": k.get("offsetRight"), "top": k.get("offsetTop"),
                            "bottom": k.get("offsetBottom")}
                    for side, b in bf["sides"].items():
                        if b:
                            space = max(0, min(31, int(round(to_int(offs[side]) / 100))))
                            sides[side] = (b[0], b[1], b[2], space)
                    if sides:
                        p["pBdr"] = sides
                    if bf["fill"] and bf["fill"] != "FFFFFF":
                        p["shd"] = bf["fill"]
        margin_holder = el
        left = switch_value(margin_holder, "left", base) or 0
        right = switch_value(margin_holder, "right", base) or 0
        indent = switch_value(margin_holder, "intent", base) or 0
        prev = switch_value(margin_holder, "prev", base) or 0
        nxt = switch_value(margin_holder, "next", base) or 0
        if indent < 0:
            p["ind_left"] = tw(left - indent)
            p["ind_hanging"] = tw(-indent)
        else:
            p["ind_left"] = tw(left)
            if indent:
                p["ind_first"] = tw(indent)
        if right:
            p["ind_right"] = tw(right)
        p["before"] = max(0, tw(prev))
        p["after"] = max(0, tw(nxt))
        ls = next((e for e in eff if L(e.tag) == "lineSpacing"), None)
        if ls is None:
            ls = next((e for e in el.iter() if isinstance(e.tag, str) and L(e.tag) == "lineSpacing"), None)
        typ = (ls.get("type") if ls is not None else "PERCENT") or "PERCENT"
        val = to_int(ls.get("value"), 160) if ls is not None else 160
        in_switch = ls is not None and ls.getparent() is not None and L(ls.getparent().tag) in ("case", "default")
        if typ != "PERCENT" and ls is not None and (not in_switch or L(ls.getparent().tag) == "default"):
            if (ls.get("unit") or "") == "CHAR":
                val = val * base
            else:
                val //= 2
        if typ == "PERCENT":
            p["line"], p["line_rule"] = max(24, int(round(val * 2.4))), "auto"
            p["line_pct"] = val
        elif typ == "FIXED":
            p["line"], p["line_rule"] = max(20, tw(val)), "exact"
        elif typ == "AT_LEAST":
            p["line"], p["line_rule"] = max(20, tw(val)), "atLeast"
        else:  # BETWEEN_LINES: font line + gap; approximated against the base font
            p["line"], p["line_rule"] = max(24, int(round(240 * (1 + val / max(base, 100))))), "auto"
            p["line_gap"] = tw(val)
        tabs = self.tabprs.get(el.get("tabPrIDRef") or "")
        if tabs:
            hang_left = tw(left)
            p["tabs"] = [(v, pos_tw + hang_left, lead) for v, pos_tw, lead in
                         ((v, tw(pos), lead) for v, pos, lead in tabs)]
        p["snapToGrid"] = el.get("snapToGrid") != "0"
        self._ppr_cache[pid] = (p, heading)
        return p, heading

    # ------------------------------------------------------------------ numbering
    def list_num(self, heading: dict, sec_ctx: dict, mark_rpr: dict):
        """Word (numId, ilvl) for a Hangul paragraph head, or None when it shows nothing."""
        typ = heading["type"]
        level = max(0, min(8, heading["level"]))
        if typ == "OUTLINE":
            nid = sec_ctx.get("outline_id") or "1"
            key = ("outline", nid)
            src = self.numberings.get(nid)
        elif typ == "NUMBER":
            nid = heading["idRef"]
            key = ("number", nid)
            src = self.numberings.get(nid)
        else:
            bid = heading["idRef"]
            key = ("bullet", bid)
            src = None
        if typ == "BULLET":
            b = self.bullets.get(bid)
            if b is None:
                return None
            ch, cpr, image = b
            ch = "•" if image or not ch else ch
            wid = self._num_ids.get(key)
            if wid is None:
                wid = str(len(self._num_ids) + 1)
                self._num_ids[key] = wid
                lrpr = self.rpr(cpr) if cpr and cpr in self.charpr else None
                lvl_font = None
                if 0xF000 <= ord(ch[0]) <= 0xF0FF and lrpr is None:
                    lvl_font = "Wingdings"  # Hangul draws its symbol-set bullets from Wingdings
                self.numbering_out[wid] = {"levels": {
                    i: {"start": 1, "fmt": "bullet", "text": ch, "font": lvl_font, "rpr": lrpr}
                    for i in range(9)}}
            return (wid, level)
        if src is None:
            return None
        lv = src["levels"].get(level + 1)
        if lv is None or not (lv["text"] or "").strip():
            return None
        wid = self._num_ids.get(key)
        if wid is None:
            wid = str(len(self._num_ids) + 1)
            self._num_ids[key] = wid
            levels = {}
            for i in range(9):
                h = src["levels"].get(i + 1)
                if h is None:
                    levels[i] = {"start": 1, "fmt": "decimal", "text": "", "rpr": None}
                    continue
                text = h["text"] or ""
                text = re.sub(r"\^([1-9])", lambda m: "%" + m.group(1), text)
                text = text.replace("^N", "%" + str(i + 1)).replace("^10", "%9")
                cpr = h["char"]
                lrpr = self.rpr(cpr) if cpr and cpr in self.charpr else None
                levels[i] = {"start": h["start"], "fmt": NUM_FMT.get(h["fmt"], "decimal"), "text": text,
                             "rpr": lrpr, "jc": {"RIGHT": "right", "CENTER": "center"}.get(h["align"], "left")}
            self.numbering_out[wid] = {"levels": levels}
        return (wid, level)

    # ------------------------------------------------------------------ document
    def read(self) -> M.Document:
        sections: list[M.Section] = []
        self.even_odd = False
        style0 = self.styles.get("0") or {}
        default_rpr = self.rpr(style0.get("charPrIDRef") or "0")
        default_ppr, _ = self.ppr(style0.get("paraPrIDRef") or "0")
        tab_default = 4000
        for part in self.section_parts:
            root = self.xml(part)
            if root is None:
                raise HangulReadError("한글 문서의 본문을 읽을 수 없습니다. 파일이 손상되었습니다.")
            sec_ctx = {"outline_id": None, "first": True}
            sec = M.Section()
            sections.append(sec)
            sec_pr = next((e for e in root.iter() if isinstance(e.tag, str) and L(e.tag) == "secPr"), None)
            if sec_pr is not None:
                if len(sections) == 1:
                    if sec_pr.get("tabStopVal"):
                        tab_default = to_int(sec_pr.get("tabStopVal"), tab_default)
                    elif sec_pr.get("tabStop"):
                        tab_default = to_int(sec_pr.get("tabStop"), tab_default * 2) // 2
                self.apply_sec_pr(sec, sec_pr, sec_ctx)
            elif len(sections) > 1:
                prev = sections[-2]
                sec.page_w, sec.page_h, sec.landscape = prev.page_w, prev.page_h, prev.landscape
                sec.margins = dict(prev.margins)
            story = _Story()
            ctx = {"sec": sec, "sections": sections, "sec_ctx": sec_ctx, "story": story, "where": "body"}
            if sec_pr is not None:  # some writers put the header/footer in secPr itself
                for c in kids(sec_pr):
                    if L(c.tag) in ("header", "footer"):
                        self.read_ctrl(c, self.rpr(None), ctx, M.Paragraph(ppr={}, mark_rpr={}), story,
                                       lambda *_: None, lambda: [], True)
            memos = sum(1 for e in root.iter() if isinstance(e.tag, str) and L(e.tag) == "memo")
            self.losses.add("comment", memos)  # section-level memo lists have no anchor in the text
            for el in kids(root):
                got = self.read_blocks([el], ctx)
                ctx["sec"].blocks.extend(got)
            hide = sec_ctx.get("hide_first")
            if hide:
                sec.hide_first = tuple(sorted(hide))
                sec.title_pg = True
        if not sections:
            sections = [M.Section()]
        doc = M.Document(sections=sections, even_odd_headers=self.even_odd, numbering=self.numbering_out)
        doc.default_rpr = default_rpr
        doc.default_ppr = default_ppr
        doc.default_tab = max(20, tw(tab_default))
        return doc

    def apply_sec_pr(self, sec: M.Section, sp, sec_ctx: dict) -> None:
        sec_ctx["outline_id"] = sp.get("outlineShapeIDRef")
        if (sp.get("textDirection") or "HORIZONTAL") != "HORIZONTAL":
            self.losses.add("vertical_text")
        if to_int(sp.get("masterPageCnt")) > 0:
            self.losses.add("master_page", to_int(sp.get("masterPageCnt")))
        pg = kid(sp, "pagePr")
        if pg is not None:
            w, h = tw(pg.get("width") or 59528), tw(pg.get("height") or 84188)
            land = (pg.get("landscape") or "WIDELY") == "NARROWLY"
            if land:
                w, h = max(w, h), min(w, h)
            sec.page_w, sec.page_h, sec.landscape = w, h, land
            m = kid(pg, "margin")
            if m is not None:
                top, bottom = to_int(m.get("top")), to_int(m.get("bottom"))
                header, footer = to_int(m.get("header")), to_int(m.get("footer"))
                sec.margins = {"top": tw(top + header), "bottom": tw(bottom + footer), "left": tw(m.get("left")),
                               "right": tw(m.get("right")), "header": tw(top), "footer": tw(bottom),
                               "gutter": tw(m.get("gutter"))}
                if (pg.get("gutterType") or "") == "TOP_BOTTOM":
                    sec.gutter_top = True
        sn = kid(sp, "startNum")
        if sn is not None and to_int(sn.get("page")) > 0:
            sec.pg_start = to_int(sn.get("page"))
        grid = kid(sp, "grid")
        if grid is not None and to_int(grid.get("lineGrid")) > 0:
            sec.line_pitch = tw(grid.get("lineGrid"))
        vis = kid(sp, "visibility")
        if vis is not None:
            for attr, what in (("hideFirstHeader", "header"), ("hideFirstFooter", "footer"),
                               ("hideFirstPageNum", "pagenum")):
                if vis.get(attr) == "1":
                    sec_ctx.setdefault("hide_first", set()).add(what)
        ln = kid(sp, "lineNumberShape")
        if ln is not None and to_int(ln.get("countBy")) > 0:
            self.losses.add("line_numbers")
        for kind in ("footNotePr", "endNotePr"):
            np_ = kid(sp, kind)
            if np_ is None:
                continue
            fmt_el = kid(np_, "autoNumFormat")
            num = kid(np_, "numbering")
            pl = kid(np_, "placement")
            d = {"fmt": PAGE_NUM_FMT.get((fmt_el.get("type") if fmt_el is not None else "DIGIT") or "DIGIT",
                                         "decimal"),
                 "restart": NOTE_RESTART.get((num.get("type") if num is not None else "") or "", "continuous"),
                 "start": max(1, to_int(num.get("newNum"), 1)) if num is not None else 1}
            if kind == "endNotePr":
                d["pos"] = "sectEnd" if pl is not None and pl.get("place") == "END_OF_SECTION" else "docEnd"
                sec.endnote_pr = d
            else:
                sec.footnote_pr = d
        for pbf in kids(sp, "pageBorderFill"):
            if (pbf.get("type") or "BOTH") not in ("BOTH", "ODD"):
                continue
            bf = self.bfills.get(pbf.get("borderFillIDRef") or "")
            if bf and bf.get("image_ref") and sec.background is None:
                sec.background = self.page_picture(bf["image_ref"], sec, pbf)
            if not bf or not any(bf["sides"].values()):
                continue
            off = kid(pbf, "offset")
            borders = {}
            for side, b in bf["sides"].items():
                if b:
                    space = int(round(to_int(off.get(side) if off is not None else 0) / 100))
                    borders[side] = (b[0], b[1], b[2], max(0, min(31, space)))
            borders["offset_from"] = "text" if (pbf.get("textBorder") or "PAPER") == "CONTENT" else "page"
            sec.page_borders = borders
            break

    def apply_columns(self, sec: M.Section, col) -> None:
        n = max(1, min(45, to_int(col.get("colCount"), 1)))
        sec.cols = n
        sec.col_space = tw(col.get("sameGap") or 0) if n > 1 else 720
        line = kid(col, "colLine")
        sec.col_sep = line is not None and (line.get("type") or "NONE") != "NONE"
        if n > 1 and col.get("sameSz") == "0":
            sizes = kids(col, "colSz")
            if sizes:
                sec.col_widths = [(tw(c.get("width")), tw(c.get("gap"))) for c in sizes]
        else:
            sec.col_widths = None

    # ------------------------------------------------------------------ blocks
    def read_blocks(self, elements, ctx: dict) -> list:
        blocks: list = []
        for el in elements:
            t = L(el.tag)
            if t == "p":
                blocks.extend(self.read_paragraph(el, ctx))
            elif t == "tbl":  # a table directly in a section/list (not produced by Hangul, but seen)
                tb = self.read_table(el, ctx)
                if isinstance(tb, list):
                    blocks.extend(tb)
                elif tb is not None:
                    blocks.append(tb)
            elif t == "subList":
                blocks.extend(self.read_blocks(kids(el), ctx))
        return blocks

    def sub_blocks(self, holder, ctx: dict, where: str) -> list:
        """Paragraphs of a subList (cell, header, note, text box) in their own story."""
        if holder is None:
            return []
        sub = kid(holder, "subList")
        src = sub if sub is not None else holder
        inner = dict(ctx)
        inner["story"] = _Story()
        inner["where"] = where
        return self.read_blocks(kids(src), inner)

    def read_paragraph(self, p_el, ctx: dict) -> list:
        """Blocks for one hp:p: usually one Paragraph; tables split it (Word has no table in a line)."""
        ppr, heading = self.ppr(p_el.get("paraPrIDRef"))
        style = self.styles.get(p_el.get("styleIDRef") or "")
        style_id = (style.get("engName") or style.get("name")) if style else None
        body = ctx["where"] == "body"
        lsa = kid(p_el, "linesegarray")
        segs = kids(lsa, "lineseg") if lsa is not None else []
        resets: set[int] = set()  # lines Hangul put at the top of a new page (or column)
        page_top = False  # the paragraph itself starts a page in Hangul (no page break of its own)
        if body:  # which page of the section Hangul laid this paragraph on (its line positions restart per page)
            sc = ctx["sec_ctx"]
            if segs:
                first = to_int(segs[0].get("vertpos"))
                if "last_vpos" in sc and (first < sc["last_vpos"] or p_el.get("pageBreak") == "1"):
                    sc["page"] = sc.get("page", 0) + 1
                    # a page Word also starts here (a page break): where a mid-section restart can split
                    sc["page_start"] = len(ctx["sec"].blocks) if p_el.get("pageBreak") == "1" else None
                    # the first line of a page sits at the paragraph's spacing before (Hangul keeps it at the
                    # top); a line further down follows a table that went on to this page
                    if p_el.get("pageBreak") != "1" and first <= (ppr.get("before") or 0) * 5 + 10:
                        page_top = True
                pos = sc["last_vpos"] = first
                for i, s in enumerate(segs[1:], 1):
                    v = to_int(s.get("vertpos"))
                    if v < pos:
                        sc["page"] = sc.get("page", 0) + 1
                        resets.add(i)
                    pos = v
                sc["last_vpos"] = pos
            elif p_el.get("pageBreak") == "1" and "last_vpos" in sc:
                sc["page"] = sc.get("page", 0) + 1
        locked = False
        if self.keep_breaks and segs:
            new_page = "column" if body and (ctx["sec"].cols or 1) > 1 else "page"
            if len(segs) > 1:
                tps = [to_int(s.get("textpos"), -1) for s in segs]
                if tps[0] == 0 and all(b > a for a, b in zip(tps, tps[1:])):
                    marks = {tp: (new_page if i in resets and LOCK_PAGES else "line")
                             for i, tp in enumerate(tps[1:], 1)}
                    locked = _mark_breaks(p_el, marks)
                if locked:
                    self.lock_count += 1
                else:
                    self.lock_skipped += 1
            else:
                locked = True
            if not locked or not LOCK_PAGES:
                page_top = False
        else:
            page_top = False

        def new_para(first: bool) -> M.Paragraph:
            pp = dict(ppr)
            if not first:
                pp.pop("pageBreakBefore", None)
                pp["before"] = 0
            return M.Paragraph(ppr=pp, mark_rpr={}, items=[], style_id=style_id)

        para = new_para(True)
        if p_el.get("pageBreak") == "1" and body:
            para.page_break = True
        if p_el.get("columnBreak") == "1" and body:
            para.column_break = True
        pieces: list = []  # paragraph pieces and inline tables, in order
        pre_tables: list = []  # tables anchored at the paragraph (not inline): above its text
        cur = para
        story: _Story = ctx["story"]
        sink: list = cur.items
        state = {"first_rpr": None}

        def restart_sink():
            nonlocal sink
            sink = cur.items
            for f in story.fields:
                if f.get("link") is not None:
                    link = M.Hyperlink(url=f["link"].url, items=[])
                    f["link"] = link
                    sink.append(link)
                    sink = link.items

        restart_sink()

        def add_text(text: str, rpr: dict):
            if not text or story.deleting:
                return
            text = clean_text(text)
            if not text:
                return
            if story.markpen:
                rpr = dict(rpr, shd=story.markpen)
            if state["first_rpr"] is None and text.strip():
                state["first_rpr"] = rpr
            if sink and isinstance(sink[-1], M.Text) and sink[-1].rpr is rpr:
                sink[-1].text += text
            else:
                sink.append(M.Text(text, rpr))

        def add_break(kind, rpr: dict):
            sink.append(M.LockBreak(kind=kind or "line", rpr=rpr))

        def place_table(tb: M.Table, inline: bool, caption):
            nonlocal cur
            before, after = caption
            if not inline:
                pre_tables.extend(before + [tb] + after)
                return
            if cur.items and _only_floating(cur.items):
                _anchor_line(cur)
                pieces.append(cur)
            elif _has_content(cur.items):
                pieces.append(cur)
            if ppr.get("jc") in ("center", "right") and not tb.jc:
                tb.jc = ppr["jc"]
            elif not tb.jc and ppr.get("ind_left"):  # a table in a line starts at the paragraph's margin
                tb.indent = ppr["ind_left"] - (ppr.get("ind_hanging") or 0) + (ppr.get("ind_first") or 0)
            pieces.extend(before + [tb] + after)
            cur = new_para(False)
            restart_sink()

        first_in_section = ctx["sec_ctx"].get("first") and body
        if body:
            ctx["sec_ctx"]["first"] = False

        def on_ctrl(c, rpr):
            nonlocal sink
            n = L(c.tag)
            if n == LOCK_NAME:
                add_break(c.get("kind"), rpr)
                return
            if n == "colPr":
                if body:
                    self.column_change(c, ctx)
                return
            self.read_ctrl(c, rpr, ctx, cur, story, add_text, lambda: sink, first_in_section)
            if n == "fieldBegin":
                link = story.fields[-1].get("link") if story.fields else None
                if link is not None:
                    sink.append(link)
                    sink = link.items
            elif n == "fieldEnd":
                restart_sink()

        def on_object(ch, rpr):
            t = L(ch.tag)
            if t == "tbl":
                tb = self.read_table(ch, ctx)
                if tb is None:
                    return
                if isinstance(tb, list):  # flattened: its cell text after the paragraph
                    cur.after.extend(tb)
                    return
                pos = kid(ch, "pos")
                inline = pos is None or pos.get("treatAsChar") == "1"
                wrap = ch.get("textWrap") or "TOP_AND_BOTTOM"
                own_text = any("".join(t.itertext()).strip() for r in kids(p_el, "run") for t in kids(r, "t"))
                if inline and own_text and INLINE_TABLE_BOX and ctx["where"] in ("body", "cell", "header") \
                        and not ctx.get("in_textbox") and len(tb.rows) <= 3:
                    # a small table set in a line of text (a page-number box in a footer): Word has no table
                    # inside a line, an inline text box holding it keeps the line
                    sz = kid(ch, "sz")
                    if sz is not None and to_int(sz.get("width")) > 0 and to_int(sz.get("height")) > 0:
                        box = M.Shape(kind="rect", w=to_int(sz.get("width")) / 100, h=to_int(sz.get("height")) / 100,
                                      floating=False, blocks=[tb], inset=(0.0, 0.0, 0.0, 0.0), fit_text=True)
                        one = tb.rows[0].cells[0] if len(tb.rows) == 1 and len(tb.rows[0].cells) == 1 else None
                        if one is not None:  # a one-cell box: the cell itself is the text box (Hangul shows that)
                            b = (one.borders or {}).get("top")
                            box.blocks = one.blocks or [M.Paragraph(ppr={}, mark_rpr={}, items=[])]
                            box.stroke = (b[2], max(0.25, b[1] / 8), None) if b else None
                            box.fill = one.fill
                            m = one.margins or tb.cell_margins or {}
                            box.inset = tuple((m.get(s) or 0) / 20 for s in ("left", "top", "right", "bottom"))
                            box.v_anchor = {"center": "middle", "bottom": "bottom"}.get(one.valign or "", "top")
                        sink.append(box)
                        return
                if not inline and FLOATING_TABLES and wrap in ("IN_FRONT_OF_TEXT", "BEHIND_TEXT") and \
                        ctx["where"] in ("body", "cell", "header") and not ctx.get("in_textbox"):
                    # Word tables always push text aside: a table over or under the text rides in a text box
                    sz = kid(ch, "sz")
                    holder = M.Shape(kind="rect", w=to_int(sz.get("width")) / 100 if sz is not None else 100,
                                     h=to_int(sz.get("height")) / 100 if sz is not None else 20,
                                     blocks=[tb], inset=(0.0, 0.0, 0.0, 0.0), fit_text=True)
                    self.place(holder, ch, pos)
                    sink.append(holder)
                    return
                if not inline and FLOATING_TABLES and ctx["where"] in ("body", "cell", "header") and (
                        (ch.get("textWrap") or "TOP_AND_BOTTOM") != "TOP_AND_BOTTOM"
                        or (pos.get("vertRelTo") or "PARA") != "PARA"):
                    tb.float = _table_float(ch, pos)  # Word's floating table (w:tblpPr), as Hangul's own export
                elif not inline:
                    if (ch.get("textWrap") or "TOP_AND_BOTTOM") != "TOP_AND_BOTTOM":
                        self.losses.add("floating_table")
                    tb.jc = _obj_align(pos) or tb.jc
                    if not tb.jc and (pos.get("horzAlign") or "LEFT") == "LEFT" and \
                            (pos.get("horzRelTo") or "COLUMN") in ("COLUMN", "PARA"):
                        tb.indent = tw(pos.get("horzOffset"))
                place_table(tb, inline, self.caption_blocks(ch, ctx))
            elif t == "pic":
                img = self.read_picture(ch, rpr)
                if img is not None and not story.deleting:
                    sink.append(img)
                    b, a = self.caption_blocks(ch, ctx)
                    cur.after.extend(b + a)
            elif t == "equation":
                self.read_equation(ch, rpr, sink)
            elif t in SHAPES:
                self.read_shape(ch, rpr, ctx, cur, sink)
            elif t == "switch":
                self.read_switch_object(ch, rpr, ctx, cur, sink)
            elif t in ("ole", "chart"):
                self.losses.add("chart" if t == "chart" else "ole_dropped")
            elif t == "video":
                self.losses.add("video")
            elif t in FORMS:
                box = self.form_box(ch, ctx) if t in ("checkBtn", "radioBtn") and DRAW_SHAPES else None
                if box is not None:
                    sink.append(box)
                else:
                    self.read_form(ch, rpr, add_text)
            elif t == "compose":
                add_text(ch.get("composeText") or "", rpr)
                self.losses.add("compose")
            elif t == "dutmal":
                main = kid(ch, "mainText")
                add_text(main.text if main is not None else "", rpr)
                self.losses.add("dutmal")
            elif t == "markpenBegin":
                story.markpen = color(ch.get("color")) or "FFFF00"
            elif t == "markpenEnd":
                story.markpen = None
            elif t in CTRLS:
                on_ctrl(ch, rpr)

        last_rpr = self.rpr(None)
        for run in kids(p_el):
            rt = L(run.tag)
            if rt != "run":
                if rt in ("tbl", "pic"):
                    on_object(run, self.rpr(None))
                elif rt == LOCK_NAME:
                    add_break(run.get("kind"), last_rpr)
                continue
            rpr = last_rpr = self.rpr(run.get("charPrIDRef"))
            for ch in kids(run):
                t = L(ch.tag)
                if t == "secPr":
                    continue
                if t == "t":
                    self.read_t(ch, rpr, add_text, story, add_break)
                elif t == LOCK_NAME:
                    add_break(ch.get("kind"), rpr)
                elif t == "ctrl":
                    for c in kids(ch):
                        on_ctrl(c, rpr)
                else:
                    on_object(ch, rpr)
        if pieces and not cur.after and cur.items and _only_floating(cur.items):
            _anchor_line(cur)  # drawings anchored in a line that holds only a table: a 1 pt line above it
            pieces.insert(0, cur)
        elif _has_content(cur.items) or not pieces or cur.after:
            pieces.append(cur)
        result = pre_tables + pieces
        # the run that draws list numbers and empty lines: the paragraph's first text run
        first = state["first_rpr"]
        if first is None:
            runs = [r for r in kids(p_el) if L(r.tag) == "run"]
            first = self.rpr(runs[-1].get("charPrIDRef")) if runs else self.rpr(None)
        paras = [b for b in result if isinstance(b, M.Paragraph)]
        if locked:
            for pp in paras:
                lead = _trim_breaks(pp.items)
                if lead and lead != "line" and body and not pp.page_break:
                    pp.ppr["_page_lock"] = lead  # the page starts at this piece's first line
                pp.ppr["_locked"] = True
            if page_top and result and result[0] is para and not para.page_break:
                para.ppr["_page_lock"] = "column" if (ctx["sec"].cols or 1) > 1 else "page"
        for pp in paras:
            pp.mark_rpr = first
            if self.native_lines and NATIVE_LINE_RULE != "auto":
                _native_line(pp)
        if len(result) == 1 and paras:  # Hangul's own line layout of this paragraph (lines, last line height)
            lsa = kid(p_el, "linesegarray")
            segs = kids(lsa, "lineseg") if lsa is not None else []
            if segs:
                paras[0].ppr["_hlines"] = len(segs)
                paras[0].ppr["_hlast"] = tw(to_int(segs[-1].get("vertsize")))
                pitches = {to_int(s.get("vertsize")) + to_int(s.get("spacing")) for s in segs}
                if locked and LOCK_PITCH and len(pitches) == 1 and min(pitches) > 0 \
                        and all(isinstance(i, (M.Text, M.LockBreak, M.Bookmark, M.Field)) for i in paras[0].items):
                    # each line as tall as Hangul made it: the lines Hangul put on a page fill Word's page alike
                    paras[0].ppr["_lock_line"] = max(20, int(round(min(pitches) / 5)))
        if heading is not None and paras:
            target = next((pp for pp in paras if _has_content(pp.items)), paras[0])
            if heading["type"] == "OUTLINE":
                target.ppr["outline_lvl"] = max(0, min(8, heading["level"]))
            num = self.list_num(heading, ctx["sec_ctx"], first)
            if num is not None:
                target.num = num
                lv = self.numbering_out[num[0]]["levels"].get(num[1])
                if lv is not None:  # Hangul puts the text at the hanging indent: Word's tab after the number
                    key = "_hang" if target.ppr.get("ind_hanging") else "_flat"
                    lv[key] = lv.get(key, 0) + 1
        if result and result[0] is not para:
            head = result[0]
            if para.page_break:
                para.page_break = False
                head.page_break = True
            if para.column_break:
                para.column_break = False
                head.column_break = True
        return result

    def caption_blocks(self, obj, ctx: dict) -> tuple[list, list]:
        cap = kid(obj, "caption")
        if cap is None:
            return [], []
        blocks = self.sub_blocks(cap, ctx, "caption")
        if (cap.get("side") or "BOTTOM") == "TOP":
            return blocks, []
        return [], blocks

    def column_change(self, col, ctx: dict) -> None:
        """A colPr: the section's own columns, or (mid-section) a new continuous Word section."""
        sec: M.Section = ctx["sec"]
        if not sec.blocks:
            self.apply_columns(sec, col)
            return
        probe = M.Section()
        self.apply_columns(probe, col)
        if (probe.cols, probe.col_space, probe.col_widths, probe.col_sep) == \
                (sec.cols, sec.col_space, sec.col_widths, sec.col_sep):
            return
        new = M.Section(page_w=sec.page_w, page_h=sec.page_h, landscape=sec.landscape, margins=dict(sec.margins),
                        start_type="continuous", gutter_top=sec.gutter_top, page_borders=sec.page_borders,
                        footnote_pr=sec.footnote_pr, endnote_pr=sec.endnote_pr)
        self.apply_columns(new, col)
        ctx["sections"].append(new)
        ctx["sec"] = new

    def split_section(self, ctx: dict, at: int) -> M.Section:
        """A new Word section (next page) from block `at` of the current one; the blocks move over."""
        sec: M.Section = ctx["sec"]
        new = M.Section(page_w=sec.page_w, page_h=sec.page_h, landscape=sec.landscape, margins=dict(sec.margins),
                        start_type="nextPage", gutter_top=sec.gutter_top, page_borders=sec.page_borders,
                        footnote_pr=sec.footnote_pr, endnote_pr=sec.endnote_pr)
        new.cols, new.col_space, new.col_widths, new.col_sep = sec.cols, sec.col_space, sec.col_widths, sec.col_sep
        new.line_pitch, new.pg_fmt = sec.line_pitch, sec.pg_fmt
        moved = sec.blocks[at:]
        del sec.blocks[at:]
        if moved and isinstance(moved[0], (M.Paragraph, M.Table)):
            moved[0].page_break = False  # the section break starts the page
            if isinstance(moved[0], M.Paragraph):
                moved[0].ppr.pop("pageBreakBefore", None)
        new.blocks = moved
        hide = ctx["sec_ctx"].get("hide_first")
        if hide and not sec.hide_first:  # first-page settings belong to the section that is closed now
            sec.hide_first, sec.title_pg = tuple(sorted(hide)), True
            ctx["sec_ctx"]["hide_first"] = set()
        ctx["sections"].append(new)
        ctx["sec"] = new
        return new

    # ------------------------------------------------------------------ inline content
    def read_t(self, t_el, rpr: dict, add_text, story: _Story, add_break=None) -> None:
        add_text(t_el.text or "", rpr)
        for c in t_el:
            if isinstance(c.tag, str):
                n = L(c.tag)
                if n == LOCK_NAME:
                    if add_break is not None:
                        add_break(c.get("kind"), rpr)
                elif n == "tab":
                    add_text("\t", rpr)
                elif n == "lineBreak":
                    add_text("\n", rpr)
                elif n == "nbSpace":
                    add_text("\u00a0", rpr)
                elif n == "fwSpace":
                    add_text("\u00a0", rpr)
                elif n == "hyphen":
                    add_text("-", rpr)
                elif n == "markpenBegin":
                    story.markpen = color(c.get("color")) or "FFFF00"
                elif n == "markpenEnd":
                    story.markpen = None
                elif n == "deleteBegin":
                    story.deleting = True
                    self.losses.add("tracked_change")
                elif n == "deleteEnd":
                    story.deleting = False
                elif n == "insertBegin":
                    self.losses.add("tracked_change")
            add_text(c.tail or "", rpr)

    def read_ctrl(self, c, rpr: dict, ctx: dict, para: M.Paragraph, story: _Story, add_text, get_sink,
                  first_in_section: bool) -> None:
        sec: M.Section = ctx["sec"]
        t = L(c.tag)
        if t == "colPr":
            return  # handled by the caller (it may start a new section)
        if t in ("header", "footer"):
            if ctx["where"] not in ("body", "cell", "textbox"):  # Hangul applies one from a table cell too
                return
            blocks = self.sub_blocks(c, ctx, "header")
            which = c.get("applyPageType") or "BOTH"
            hf = sec.headers if t == "header" else sec.footers
            slot = {"BOTH": "default", "ODD": "default", "EVEN": "even"}.get(which, "default")
            if which == "EVEN":
                self.even_odd = True
            if getattr(hf, slot) is None:
                setattr(hf, slot, blocks)
            else:
                self.losses.add("header_changed")
            if which == "BOTH" and self.even_odd and hf.even is None:
                hf.even = blocks
        elif t in ("footNote", "endNote"):
            blocks = self.sub_blocks(c, ctx, "note")
            get_sink().append(M.NoteRef(kind="footnote" if t == "footNote" else "endnote", blocks=blocks, rpr=rpr))
        elif t == "autoNum":
            nt = c.get("numType") or "PAGE"
            fmt_el = kid(c, "autoNumFormat")
            fmt = (fmt_el.get("type") if fmt_el is not None else "DIGIT") or "DIGIT"
            if nt == "PAGE":
                get_sink().append(M.Field("PAGE", rpr, fmt))
            elif nt == "TOTAL_PAGE":
                get_sink().append(M.Field("NUMPAGES", rpr, fmt))
            elif nt in ("FOOTNOTE", "ENDNOTE"):
                if ctx["where"] == "note":
                    get_sink().append(M.Field("NOTEREF", rpr, fmt))
            else:  # caption numbers: kept as their current value
                self.seq[nt] += 1
                add_text(str(to_int(c.get("num"), self.seq[nt]) or self.seq[nt]), rpr)
                self.losses.add("auto_number")
        elif t == "newNum":
            if (c.get("numType") or "") == "PAGE" and ctx["where"] in ("body", "cell", "textbox"):
                num = max(1, to_int(c.get("num"), 1))
                sc = ctx["sec_ctx"]
                start = sc.get("page_start")
                if sc.get("page", 0) > 0 and start is not None and PAGE_RESTART_SPLIT:
                    # Hangul restarts the numbers on this page: Word needs a new section from the page's start
                    self.split_section(ctx, start).pg_start = num
                    sc["page_start"] = None
                else:
                    sec.pg_start = num
        elif t == "pageNum":
            if ctx["where"] in ("body", "cell", "textbox"):
                self.page_number(sec, c)
        elif t == "pageHiding":
            if ctx["where"] in ("body", "cell", "textbox"):
                hides = {what for attr, what in (("hideHeader", "header"), ("hideFooter", "footer"),
                                                 ("hidePageNum", "pagenum")) if c.get(attr) == "1"}
                if hides:
                    # on the section's first page by Hangul's own line positions: Word's first-page settings
                    if first_in_section or ctx["sec_ctx"].get("page", 0) == 0:
                        ctx["sec_ctx"].setdefault("hide_first", set()).update(hides)
                    else:
                        self.losses.add("page_hiding")
        elif t == "fieldBegin":
            ft = c.get("type") or ""
            f = {"type": ft, "id": c.get("id"), "link": None}
            if ft == "HYPERLINK":
                url = None
                for prm in c.iter():
                    if isinstance(prm.tag, str) and L(prm.tag) == "stringParam" and prm.get("name") in ("Path", "Command"):
                        val = (prm.text or "").strip()
                        if prm.get("name") == "Command":
                            val = val.split(";")[0].replace("\\:", ":").replace("\\\\", "\\")
                        if val and (url is None or prm.get("name") == "Path"):
                            url = val
                if url and re.match(r"(?i)^(https?|ftp|mailto|file):", url):
                    f["link"] = M.Hyperlink(url=url, items=[])
                elif url and re.match(r"(?i)^www\.", url):
                    f["link"] = M.Hyperlink(url="http://" + url, items=[])
                else:
                    self.losses.add("internal_link")
            elif ft == "CLICK_HERE":
                self.losses.add("click_here")
            elif ft == "MEMO":
                if ctx["where"] in ("body", "cell"):
                    params = {prm.get("name"): (prm.text or "").strip() for prm in c.iter()
                              if isinstance(prm.tag, str) and L(prm.tag).endswith("Param")}
                    self.comment_seq += 1
                    blocks = self.sub_blocks(c, ctx, "memo")
                    f["comment"] = self.comment_seq
                    get_sink().append(M.Comment(cid=self.comment_seq, start=True, blocks=blocks,
                                                author=params.get("Author") or "",
                                                date=_iso_date(params.get("CreateDateTime"))))
                else:
                    self.losses.add("comment")
            elif ft in ("BOOKMARK",):
                pass
            else:
                self.losses.add("field")
            story.fields.append(f)
        elif t == "fieldEnd":
            ref = c.get("beginIDRef")
            closed = None
            for i in range(len(story.fields) - 1, -1, -1):
                if ref is None or story.fields[i]["id"] == ref:
                    closed = story.fields.pop(i)
                    break
            else:
                if story.fields:
                    closed = story.fields.pop()
            if closed and closed.get("comment"):
                get_sink().append(M.Comment(cid=closed["comment"], start=False))
        elif t == "bookmark":
            name = c.get("name")
            if name:
                get_sink().append(M.Bookmark(name))
        elif t == "hiddenComment":
            self.losses.add("hidden_comment")
        # indexmark, pageNumCtrl: nothing to show

    def page_number(self, sec: M.Section, c) -> None:
        pos = c.get("pos") or "BOTTOM_CENTER"
        if pos == "NONE":
            return
        fmt = c.get("formatType") or "DIGIT"
        side = c.get("sideChar") or ""
        rpr = dict(self.rpr(None))
        items: list = []
        if side.strip():
            items.append(M.Text(side + " ", rpr))
        items.append(M.Field("PAGE", rpr, fmt))
        if side.strip():
            items.append(M.Text(" " + side, rpr))
        jc = "center"
        if pos.endswith("LEFT") or pos.startswith("INSIDE"):
            jc = "left"
        elif pos.endswith("RIGHT") or pos.startswith("OUTSIDE"):
            jc = "right"
        para = M.Paragraph(ppr={"jc": jc, "line": 240, "line_rule": "auto", "before": 0, "after": 0},
                           mark_rpr=rpr, items=items)
        top = pos.startswith("TOP") or pos.endswith("_TOP")
        hf = sec.headers if top else sec.footers
        if hf.default is None:
            hf.default = [para]
        else:
            hf.default = list(hf.default) + [para]
        if fmt in PAGE_NUM_FMT and fmt != "DIGIT":
            sec.pg_fmt = PAGE_NUM_FMT[fmt]

    def page_picture(self, ref: str, sec: M.Section, pbf) -> M.Image | None:
        """A page background picture as a picture behind the text, stretched over the paper."""
        name = self.bin_items.get(ref) or ""
        data = self.part(name) if name else None
        fmt = (IMAGE_EXT.get(name.rsplit(".", 1)[-1].lower()) if "." in name else None) or \
            (_sniff_image(data) if data else None)
        if data is None or fmt is None:
            self.losses.add("page_background")
            return None
        img = M.Image(data=data, fmt=fmt, cx=sec.page_w * 635, cy=sec.page_h * 635, rpr={}, floating=True)
        img.anchor = {"wrap": "none", "behind": True, "h_rel": "page", "v_rel": "page", "h_off": 0, "v_off": 0,
                      "overlap": True}
        return img

    # ------------------------------------------------------------------ objects
    def read_picture(self, pic, rpr: dict, force_inline: bool = False) -> M.Image | None:
        img_el = next((e for e in pic.iter() if isinstance(e.tag, str) and L(e.tag) == "img"), None)
        ref = img_el.get("binaryItemIDRef") if img_el is not None else None
        name = self.bin_items.get(ref or "") or (f"BinData/{ref}" if ref else None)
        data = self.part(name) if name else None
        if data is None and ref:
            cand = next((n for n in self.files if posixpath.basename(n).rsplit(".", 1)[0].lower() == ref.lower()), None)
            if cand:
                name, data = cand, self.files[cand]
        if data is None:
            self.losses.add("image_unsupported")
            return None
        ext = (name.rsplit(".", 1)[-1] if "." in name else "").lower()
        fmt = IMAGE_EXT.get(ext) or _sniff_image(data)
        if fmt is None:
            self.losses.add("image_unsupported")
            return None
        sz = kid(pic, "sz")
        cur = kid(pic, "curSz")
        w = to_int(sz.get("width")) if sz is not None else 0
        h = to_int(sz.get("height")) if sz is not None else 0
        if cur is not None and to_int(cur.get("width")) > 0 and to_int(cur.get("height")) > 0:
            w, h = to_int(cur.get("width")), to_int(cur.get("height"))
        if w <= 0 or h <= 0:
            org = kid(pic, "orgSz")
            w = to_int(org.get("width"), 7200) if org is not None else 7200
            h = to_int(org.get("height"), 7200) if org is not None else 7200
            # a picture in a drawing group: its scale chain (group, then its own) is in renderingInfo
            ri = kid(pic, "renderingInfo")
            sx = sy = 1.0
            for m in kids(ri, "scaMatrix") if ri is not None else []:
                try:
                    sx *= float(m.get("e1") or 1)
                    sy *= float(m.get("e5") or 1)
                except ValueError:
                    pass
            if 0 < sx < 100 and 0 < sy < 100:
                w, h = max(1, int(round(w * sx))), max(1, int(round(h * sy)))
        pos = kid(pic, "pos")
        floating = not force_inline and pos is not None and pos.get("treatAsChar") != "1"
        img = M.Image(data=data, fmt=fmt, cx=max(1, w * 127), cy=max(1, h * 127), rpr=rpr, floating=floating)
        crop = None
        clip, dim = kid(pic, "imgClip"), kid(pic, "imgDim")
        if clip is not None and dim is not None:
            dw, dh = to_int(dim.get("dimwidth")), to_int(dim.get("dimheight"))
            if dw > 0 and dh > 0:
                cl, cr = to_int(clip.get("left")), to_int(clip.get("right"), dw)
                ct, cb = to_int(clip.get("top")), to_int(clip.get("bottom"), dh)
                c = (cl * 100000 // dw, ct * 100000 // dh, (dw - cr) * 100000 // dw, (dh - cb) * 100000 // dh)
                if any(abs(x) > 50 for x in c) and all(-100000 < x < 100000 for x in c):
                    crop = c
        if floating:
            img.anchor = _anchor(pic, pos)
        img.anchor = dict(img.anchor or {}, crop=crop) if crop else img.anchor
        return img

    def read_equation(self, eq, rpr: dict, sink: list) -> None:
        script_el = kid(eq, "script")
        script = (script_el.text or "") if script_el is not None else ""
        latex = None
        if script.strip():
            try:
                from hwpx.equation import eqedit_to_latex

                latex = eqedit_to_latex(script)
            except Exception:  # noqa: BLE001
                latex = None
        eq_rpr = dict(rpr)
        bc = to_int(eq.get("baseUnit"), 0)
        if bc:
            eq_rpr["sz"] = max(2, int(round(bc / 50)))
        tc = color(eq.get("textColor"))
        if tc and tc != "000000":
            eq_rpr["color"] = tc
        sink.append(M.Equation(latex=latex, script=script, rpr=eq_rpr))

    def read_shape(self, el, rpr: dict, ctx: dict, para: M.Paragraph, sink: list) -> None:
        """Drawing objects: their text goes after the paragraph, pictures in a group stay as pictures."""
        t = L(el.tag)
        texts = []
        pics = []

        def walk(e, depth=0):
            for c in kids(e):
                n = L(c.tag)
                if n == "drawText":
                    texts.append(c)
                elif n == "pic":
                    pics.append(c)
                elif n in SHAPES and depth < 20:
                    walk(c, depth + 1)

        walk(el)
        if t != "textart" and DRAW_SHAPES:
            shape = self.drawing(el, ctx)
            if shape is not None:
                sink.append(shape)
                before, after = self.caption_blocks(el, ctx)
                para.after.extend(before + after)
                return
        if t == "textart":
            txt = el.get("text") or ""
            if txt:
                para.after.append(M.Paragraph(ppr=dict(para.ppr, jc="center"), mark_rpr=rpr,
                                              items=[M.Text(clean_text(txt), rpr)]))
            self.losses.add("textart")
            return
        kept = False
        for dt in texts:
            blocks = self.sub_blocks(dt, ctx, "textbox")
            if _blocks_have_content(blocks):
                para.after.extend(blocks)
                self.losses.add("textbox")
                kept = True
        for p in pics:
            img = self.read_picture(p, rpr, force_inline=True)
            if img is not None:
                sink.append(img)
                self.losses.add("grouped_picture")
                kept = True
        before, after = self.caption_blocks(el, ctx)
        if before or after:
            para.after.extend(before + after)
            kept = True
        if not kept:
            self.losses.add("shape")

    def drawing(self, el, ctx: dict) -> "M.Shape | None":
        """A Hangul drawing object as a Word (VML) shape; None when it stays an approximation."""
        if ctx.get("in_textbox") or ctx["where"] not in ("body", "cell", "header"):
            return None  # Word has no text box inside a text box, note or memo
        t = L(el.tag)
        pos = kid(el, "pos")
        if t == "container":
            kids_ = []
            for leaf in _leaves(el):
                shp = self.shape_leaf(leaf, ctx)
                if shp is None:
                    self.losses.add("shape")
                    continue
                kids_.append(shp)
            if not kids_:
                return None
            w, h = _drawn_size(el)
            group = M.Shape(kind="group", w=w, h=h, children=kids_)
            self.place(group, el, pos)
            return group
        shp = self.shape_leaf(el, ctx, top=True)
        if shp is None:
            return None
        self.place(shp, el, pos)
        return shp

    def place(self, shp: "M.Shape", el, pos) -> None:
        if pos is None or pos.get("treatAsChar") == "1":
            shp.floating = False
            return
        a = _anchor(el, pos)
        shp.floating = True
        shp.h_rel = {"page": "page", "margin": "margin"}.get(a["h_rel"], "text")
        shp.v_rel = {"page": "page", "margin": "margin", "line": "line"}.get(a["v_rel"], "text")
        shp.x = (a.get("h_off") or 0) / 12700
        shp.y = (a.get("v_off") or 0) / 12700
        shp.h_align, shp.v_align = a.get("h_align"), a.get("v_align")
        shp.wrap = a["wrap"] if a["wrap"] in ("square", "topAndBottom") else "none"
        shp.behind = a["behind"]
        shp.z = to_int(el.get("zOrder"))
        d = a.get("dist") or {}
        shp.dist = tuple((d.get(s) or 0) / 12700 for s in ("left", "top", "right", "bottom"))

    def shape_leaf(self, el, ctx: dict, top: bool = False) -> "M.Shape | None":
        t = L(el.tag)
        if top:
            sz = kid(el, "sz")
            w, h = (to_int(sz.get("width")) / 100, to_int(sz.get("height")) / 100) if sz is not None else _drawn_size(el)
            if w <= 0 or h <= 0:
                w, h = _drawn_size(el)
            box = (0.0, 0.0, w, h)
            mat = _chain(el)
            ox, oy = _apply(mat, 0, 0)
            org = kid(el, "orgSz")
            ow, oh = (to_int(org.get("width")), to_int(org.get("height"))) if org is not None else (0, 0)
            fx = w * 100 / ow if ow else 1.0
            fy = h * 100 / oh if oh else 1.0

            def pt(x, y):  # local -> pt inside the shape box
                return x * fx / 100, y * fy / 100
        else:
            mat = _chain(el)
            org = kid(el, "orgSz")
            ow, oh = (to_int(org.get("width")), to_int(org.get("height"))) if org is not None else (0, 0)
            xs, ys = zip(*(_apply(mat, x, y) for x, y in ((0, 0), (ow, 0), (0, oh), (ow, oh))))
            box = (min(xs) / 100, min(ys) / 100, (max(xs) - min(xs)) / 100, (max(ys) - min(ys)) / 100)

            def pt(x, y):
                px, py = _apply(mat, x, y)
                return px / 100 - box[0], py / 100 - box[1]
        shp = M.Shape(kind="rect", w=max(0.75, box[2]), h=max(0.75, box[3]), x=box[0], y=box[1])
        if t == "pic":
            img = self.read_picture(el, {}, force_inline=True)
            if img is None:
                return None
            img.cx, img.cy = int(shp.w * 12700), int(shp.h * 12700)
            shp.image = img
            return shp
        if t not in ("rect", "ellipse", "polygon", "line", "connectLine"):
            return None
        shp.stroke = _stroke(kid(el, "lineShape"))
        shp.fill = _fill(kid(el, "fillBrush"))
        if t == "rect":
            ratio = to_int(el.get("ratio"))
            if ratio:
                shp.kind, shp.radius = "roundrect", min(0.5, ratio / 100)
        elif t == "ellipse":
            shp.kind = "oval"
        elif t == "polygon":
            shp.kind = "polyline"
            shp.points = [pt(to_int(p.get("x")), to_int(p.get("y"))) for p in kids(el, "pt")]
            if len(shp.points) < 2:
                return None
            shp.points.append(shp.points[0])
        else:  # line, connectLine
            s, e = kid(el, "startPt"), kid(el, "endPt")
            if s is None or e is None:
                return None
            shp.kind = "line"
            shp.points = [pt(to_int(s.get("x")), to_int(s.get("y"))), pt(to_int(e.get("x")), to_int(e.get("y")))]
            shp.fill = None
        dt = kid(el, "drawText")
        if dt is not None:
            blocks = self.sub_blocks(dt, dict(ctx, in_textbox=True), "textbox")
            if _blocks_have_content(blocks):
                shp.blocks = blocks
                tm = kid(dt, "textMargin")
                if tm is not None:
                    shp.inset = tuple(to_int(tm.get(s)) / 100 for s in ("left", "top", "right", "bottom"))
                sub = kid(dt, "subList")
                va = (sub.get("vertAlign") if sub is not None else None) or "TOP"
                shp.v_anchor = {"CENTER": "middle", "BOTTOM": "bottom"}.get(va, "top")
        return shp

    def read_switch_object(self, sw, rpr, ctx, para, sink) -> None:
        holder = kid(sw, "default")
        case = kid(sw, "case")
        names = [L(c.tag) for c in kids(case)] + [L(c.tag) for c in kids(holder)]
        if "chart" in names:
            self.losses.add("chart")
            return
        for c in kids(holder if holder is not None else case):
            n = L(c.tag)
            if n == "pic":
                img = self.read_picture(c, rpr)
                if img is not None:
                    sink.append(img)
            elif n in SHAPES:
                self.read_shape(c, rpr, ctx, para, sink)
            elif n in ("ole", "chart"):
                self.losses.add("chart" if n == "chart" else "ole_dropped")

    def form_box(self, el, ctx: dict) -> "M.Shape | None":
        """A check box / radio button as Hangul draws it: its mark and caption in a box of the control's
        own size (an inline text box), so the line around it keeps Hangul's width."""
        if ctx.get("in_textbox") or ctx["where"] not in ("body", "cell", "header"):
            return None
        sz, pos = kid(el, "sz"), kid(el, "pos")
        if sz is None or (pos is not None and pos.get("treatAsChar") != "1"):
            return None
        w, h = to_int(sz.get("width")) / 100, to_int(sz.get("height")) / 100
        if w <= 0 or h <= 0:
            return None
        fc = kid(el, "formCharPr")
        frpr = self.rpr(fc.get("charPrIDRef") if fc is not None else None)
        t = L(el.tag)
        on = (el.get("value") or "").upper() in ("CHECKED", "1", "TRUE")
        mark = ("☑" if on else "☐") if t == "checkBtn" else ("◉" if on else "○")
        caption = el.get("caption") or ""
        size = (frpr.get("sz") or 20) * 10
        para = M.Paragraph(ppr={"before": 0, "after": 0, "line": max(20, min(int(h * 20), int(size * 1.2))),
                                "line_rule": "exact", "jc": "left"},
                           mark_rpr=frpr, items=[M.Text(mark + (" " + caption if caption else ""), frpr)])
        self.losses.add("form_control")
        return M.Shape(kind="rect", w=w, h=h, floating=False, blocks=[para], inset=(0.0, 0.0, 0.0, 0.0),
                       v_anchor="middle")

    def read_form(self, el, rpr: dict, add_text) -> None:
        t = L(el.tag)
        caption = el.get("caption") or ""
        if t in ("checkBtn", "radioBtn"):
            on = (el.get("value") or "").upper() in ("CHECKED", "1", "TRUE")
            mark = ("☑" if on else "☐") if t == "checkBtn" else ("◉" if on else "○")
            add_text(mark + (" " + caption if caption else ""), rpr)
        elif t in ("edit", "comboBox", "listBox"):
            txt = el.get("text") or ""
            if not txt:
                te = kid(el, "text")
                txt = te.text if te is not None and te.text else ""
            add_text(txt or caption, rpr)
        elif caption:
            add_text(caption, rpr)
        self.losses.add("form_control")

    # ------------------------------------------------------------------ tables
    def read_table(self, tbl, ctx: dict) -> "M.Table | list | None":
        rows_el = kids(tbl, "tr")
        if not rows_el:
            return None
        cells = []  # (row, col, rs, cs, w, h, tc)
        for r_i, tr in enumerate(rows_el):
            c_next = 0
            for tc in kids(tr, "tc"):
                addr = kid(tc, "cellAddr")
                span = kid(tc, "cellSpan")
                size = kid(tc, "cellSz")
                row = to_int(addr.get("rowAddr"), r_i) if addr is not None else r_i
                col = to_int(addr.get("colAddr"), c_next) if addr is not None else c_next
                cs = max(1, to_int(span.get("colSpan"), 1)) if span is not None else 1
                rs = max(1, to_int(span.get("rowSpan"), 1)) if span is not None else 1
                w = to_int(size.get("width")) if size is not None else 0
                h = to_int(size.get("height")) if size is not None else 0
                cells.append((row, col, rs, cs, w, h, tc))
                c_next = col + cs
        if not cells:
            return None
        n_rows = max(max(c[0] + c[2] for c in cells), to_int(tbl.get("rowCnt"), 0))
        n_cols = max(max(c[1] + c[3] for c in cells), 1)
        if n_cols > 63 or n_rows > 5000:
            # Word refuses more than 63 columns: keep the cell text as paragraphs
            self.losses.add("table_flattened")
            out = []
            for cell in sorted(cells, key=lambda c: (c[0], c[1])):
                out.extend(self.sub_blocks(cell[6], ctx, "cell"))
            return out
        tsz = kid(tbl, "sz")
        widths = _grid_widths(cells, n_cols, to_int(tsz.get("width")) if tsz is not None else 0)
        in_m = kid(tbl, "inMargin")
        tmar = {s: tw(in_m.get(s)) for s in ("left", "right", "top", "bottom")} if in_m is not None else \
            {"left": 102, "right": 102, "top": 28, "bottom": 28}
        table = M.Table(grid=[max(1, tw(w)) for w in widths], rows=[], cell_margins=tmar)
        if TABLE_SPLIT_RULES:
            table.split = (tbl.get("pageBreak") or "CELL").upper()
        table.width = (sum(table.grid), "dxa")
        occupied = {}
        start_at = {}
        for cell in cells:
            row, col, rs, cs, w, h, tc = cell
            if (row, col) in start_at:
                continue
            start_at[(row, col)] = cell
            for rr in range(row, row + rs):
                for cc in range(col, col + cs):
                    occupied.setdefault((rr, cc), cell)
        heights: dict[int, list] = {}
        filled: dict[int, bool] = {}  # a cell's own text fills the row in Hangul
        header_rows = set()
        for row, col, rs, cs, w, h, tc in cells:
            if rs == 1 and h > 0:
                heights.setdefault(row, []).append(h)
                used = _cell_text_height(tc, tmar)
                if used is not None and used >= h - FILLED_SLACK:
                    filled[row] = True
            if tc.get("header") == "1":
                header_rows.add(row)
        for r in range(n_rows):
            row = M.Row(cells=[])
            hs = heights.get(r)
            if hs:  # Hangul draws a row as tall as its tallest cell
                row.height, row.height_rule = tw(max(hs) if ROW_TALLEST else min(hs)), "atLeast"
                row.text_filled = bool(filled.get(r)) and row.height >= TALL_ROW
            row.header = r in header_rows and r == len([x for x in header_rows if x < r])
            c = 0
            while c < n_cols:
                cell = occupied.get((r, c))
                if cell is None:
                    row.cells.append(M.Cell(blocks=[], span=1, width=table.grid[c]))
                    c += 1
                    continue
                crow, ccol, rs, cs, w, h, tc = cell
                if ccol != c:  # the grid could not place this cell exactly: fill the gap
                    row.cells.append(M.Cell(blocks=[], span=1, width=table.grid[c]))
                    c += 1
                    continue
                span = min(cs, n_cols - c)
                width = sum(table.grid[c:c + span])
                if crow == r:
                    mc = self.read_cell(tc, ctx, tmar)
                    mc.span, mc.width = span, width
                    if rs > 1:
                        mc.vmerge = "restart"
                    row.cells.append(mc)
                else:
                    first = self._cell_cache.get(id(tc)) if hasattr(self, "_cell_cache") else None
                    cont = M.Cell(blocks=[], span=span, width=width, vmerge="continue",
                                  borders=first.borders if first else {}, fill=first.fill if first else None)
                    row.cells.append(cont)
                c += span
            table.rows.append(row)
        if tbl.get("repeatHeader") == "1" and header_rows:
            pass
        return table

    def read_cell(self, tc, ctx: dict, tmar: dict) -> M.Cell:
        sub = kid(tc, "subList")
        blocks = self.sub_blocks(tc, ctx, "cell")
        bf = self.bfills.get(tc.get("borderFillIDRef") or "") or {"sides": {}, "fill": None}
        borders = {side: bf["sides"].get(side) for side in ("top", "left", "bottom", "right")}
        _cell_last_line(blocks)
        cell = M.Cell(blocks=blocks, borders=borders, fill=bf.get("fill"))
        if bf.get("diag"):
            self.losses.add("cell_diagonal")
        if sub is not None:
            va = sub.get("vertAlign") or "TOP"
            cell.valign = {"CENTER": "center", "BOTTOM": "bottom"}.get(va, "top")
            if (sub.get("textDirection") or "HORIZONTAL") == "VERTICAL":
                cell.text_dir = "tbRl"
        if tc.get("hasMargin") == "1":
            cm = kid(tc, "cellMargin")
            if cm is not None:
                cell.margins = {s: tw(cm.get(s)) for s in ("left", "right", "top", "bottom")}
        if not hasattr(self, "_cell_cache"):
            self._cell_cache = {}
        self._cell_cache[id(tc)] = cell
        return cell


# ----------------------------------------------------------------------------- helpers

# How a native Hangul line percent goes to Word. "hybrid": an exact pitch (largest character x
# percent, what Hangul draws) for text lines, at least that pitch where a picture or equation sits in
# the line (an exact line would cut it). Measured on the public set by reopening in Hangul:
# hybrid/exact keep the page count far more often than "atLeast" or "auto" (percent x 2.4, what
# Hangul's own .docx export writes). Measurement scripts may switch it.
NATIVE_LINE_RULE = "hybrid"
# Hangul letter spacing (percent of the character size) in Word twips, at the half scale desktop
# Hangul itself writes and reads back (measured: keeps page counts where the full scale does not).
# Measured again in desktop Word (-10 % / -25 % lines against Hangul's own layout): half scale breaks
# lines where Hangul does; full scale packs far more text into a line.
CHAR_SPACING_SCALE = 0.5
# A table row whose height Hangul took from a cell's own text (within FILLED_SLACK HWPUNIT) and that is at
# least TALL_ROW twips tall is written without a row height: Word will not start an "at least" row on a
# page that cannot hold all of it, so a long text cell jumped to the next page (measured in Word).
FILLED_SLACK = 600
ROW_TALLEST = True
INLINE_TABLE_BOX = True
# Off: Word then numbers the pages as Hangul does, but desktop Hangul's DOCX import turns the extra
# section break into a blank page (public set: Hangul reopen 70 -> 69 of 78, Word page counts unchanged).
PAGE_RESTART_SPLIT = False
# Off: Hangul's own page-break rule for a table (rows only / whole table) as Word's cantSplit + keep-with-next
# changed no Word page start and Hangul's DOCX import read it back worse (reopen page starts 63.2% -> 57.3%).
TABLE_SPLIT_RULES = False
# Hangul's own breaks kept (keep_breaks): also give each kept paragraph Hangul's own line pitch (Word-only
# value), and force Hangul's page starts in Word. Switches for measuring.
LOCK_PITCH = True
LOCK_PAGES = True
CELL_LAST_LINE = True
TALL_ROW = 3000


def _max_size(items: list, default: int) -> int:
    best = 0
    for it in items:
        if isinstance(it, M.Text) and it.text.strip():
            best = max(best, it.rpr.get("sz") or 0)
        elif isinstance(it, (M.Field, M.NoteRef)):
            best = max(best, it.rpr.get("sz") or 0)
        elif isinstance(it, M.Hyperlink):
            best = max(best, _max_size(it.items, 0))
    return best or default


def _has_tall_inline(items: list) -> bool:
    for it in items:
        if isinstance(it, (M.Image, M.Shape)) and not it.floating:
            return True
        if isinstance(it, M.Equation):
            return True
        if isinstance(it, M.Hyperlink) and _has_tall_inline(it.items):
            return True
    return False


def _native_line(para: M.Paragraph) -> None:
    """Hangul's line pitch (character size x percent, or size + gap) as a Word line height."""
    ppr = para.ppr
    size = _max_size(para.items, para.mark_rpr.get("sz") or 20) * 10  # twips
    if ppr.get("line_pct"):
        pct = ppr["line_pct"]
        line = max(20, int(round(size * pct / 100)))
    elif ppr.get("line_gap") is not None:
        pct = 100 + 100 * ppr["line_gap"] / max(size, 1)
        line = max(20, size + ppr["line_gap"])
    else:
        return
    rule = NATIVE_LINE_RULE
    if rule == "hybrid":
        rule = "atLeast" if pct < 100 or _has_tall_inline(para.items) else "exact"
    ppr["line"], ppr["line_rule"] = line, rule


DRAW_SHAPES = True
FLOATING_TABLES = True


def _signed(v) -> int:
    n = to_int(v)
    return n - (1 << 32) if n >= 1 << 31 else n


def _table_float(tbl, pos) -> dict:
    """Hangul's placement of a table that is not in the text flow, as w:tblpPr attributes (twips)."""
    anchor = {"PAPER": "page", "PAGE": "margin"}
    d = {"vertAnchor": anchor.get(pos.get("vertRelTo") or "", "text"),
         "horzAnchor": anchor.get(pos.get("horzRelTo") or "", "text")}
    ha, va = pos.get("horzAlign") or "LEFT", pos.get("vertAlign") or "TOP"
    if ha == "LEFT":
        d["tblpX"] = _signed(pos.get("horzOffset")) // 5
    else:
        d["tblpXSpec"] = {"CENTER": "center", "RIGHT": "right", "INSIDE": "inside", "OUTSIDE": "outside"}.get(ha, "left")
    if va == "TOP" or d["vertAnchor"] == "text":
        d["tblpY"] = _signed(pos.get("vertOffset")) // 5
    else:
        d["tblpYSpec"] = {"CENTER": "center", "BOTTOM": "bottom"}.get(va, "top")
    om = kid(tbl, "outMargin")
    for side, key in (("left", "leftFromText"), ("right", "rightFromText"), ("top", "topFromText"),
                      ("bottom", "bottomFromText")):
        d[key] = max(0, to_int(om.get(side)) // 5) if om is not None else 0
    return d
_LEAF_KINDS = {"rect", "ellipse", "polygon", "line", "connectLine", "pic", "arc", "curve", "textart", "ole"}


def _leaves(container):
    """Drawing objects inside a (nested) Hangul drawing group, in order."""
    for c in kids(container):
        n = L(c.tag)
        if n == "container":
            yield from _leaves(c)
        elif n in _LEAF_KINDS:
            yield c


def _matrices(el) -> list:
    ri = kid(el, "renderingInfo")
    out = []
    for m in kids(ri) if ri is not None else []:
        if L(m.tag) == "rotMatrix":
            continue  # rotation is not carried over
        try:
            out.append(tuple(float(m.get(k) or 0) for k in ("e1", "e2", "e3", "e4", "e5", "e6")))
        except ValueError:
            pass
    return out


def _chain(el):
    """Hangul's drawing chain: translation, then the group scales (own first): point -> drawn place."""
    return _matrices(el)


def _apply(mats, x: float, y: float) -> tuple[float, float]:
    for e1, e2, e3, e4, e5, e6 in reversed(mats):
        x, y = e1 * x + e2 * y + e3, e4 * x + e5 * y + e6
    return x, y


def _drawn_size(el) -> tuple[float, float]:
    """Drawn size in pt: curSz, or the original size times the scale chain."""
    cur = kid(el, "curSz")
    if cur is not None and to_int(cur.get("width")) > 0 and to_int(cur.get("height")) > 0:
        return to_int(cur.get("width")) / 100, to_int(cur.get("height")) / 100
    org = kid(el, "orgSz")
    w = to_int(org.get("width")) if org is not None else 0
    h = to_int(org.get("height")) if org is not None else 0
    sx = sy = 1.0
    for m in _matrices(el)[1:]:
        sx, sy = sx * m[0], sy * m[4]
    return abs(w * sx) / 100, abs(h * sy) / 100


_DASH = {"DASH": "dash", "DOT": "dot", "DASH_DOT": "dashDot", "DASH_DOT_DOT": "longDashDotDot",
         "LONG_DASH": "longDash", "CIRCLE": "dot"}


def _stroke(ls) -> tuple | None:
    if ls is None or (ls.get("style") or "SOLID") == "NONE" or to_int(ls.get("width")) <= 0:
        return None
    return (color(ls.get("color")) or "000000", max(0.25, to_int(ls.get("width")) / 100),
            _DASH.get(ls.get("style") or "SOLID"))


def _fill(fb) -> str | None:
    if fb is None:
        return None
    wb = kid(fb, "winBrush")
    if wb is not None and color(wb.get("faceColor")) and to_int(wb.get("alpha"), 0) < 255:
        return color(wb.get("faceColor"))
    gr = kid(fb, "gradation")
    if gr is not None:
        cs = [color(c.get("value")) for c in kids(gr, "color")]
        cs = [c for c in cs if c]
        if cs:
            return cs[-1]
    return None


def _cell_text_height(tc, tmar: dict) -> int | None:
    """Height (HWPUNIT) Hangul laid the cell's text out in, margins included; None without line data."""
    sub = kid(tc, "subList")
    if sub is None:
        return None
    bottom = None
    last_pos = -1
    for p in kids(sub, "p"):
        lsa = kid(p, "linesegarray")
        for ls in kids(lsa, "lineseg") if lsa is not None else []:
            pos = to_int(ls.get("vertpos"))
            if pos < last_pos:  # the cell broke across pages: its text fills the row
                return 1 << 30
            last_pos = pos
            end = pos + to_int(ls.get("vertsize"))
            bottom = end if bottom is None else max(bottom, end)
    if bottom is None:
        return None
    m = kid(tc, "cellMargin") if tc.get("hasMargin") == "1" else None
    if m is not None:
        top, bot = to_int(m.get("top")), to_int(m.get("bottom"))
    else:  # tmar is in twips
        top, bot = (tmar.get("top") or 0) * 5, (tmar.get("bottom") or 0) * 5
    return bottom + top + bot


def _cell_last_line(blocks: list) -> None:
    """Hangul sizes a cell to its last line's text height: the line gap of that last line is not part of
    the cell. A Word exact line holds its whole pitch, so a one-line last paragraph gets the text height."""
    if not CELL_LAST_LINE:
        return
    last = blocks[-1] if blocks else None
    while isinstance(last, M.Paragraph) and last.after:
        last = last.after[-1]
    if not isinstance(last, M.Paragraph):
        return
    ppr = last.ppr
    if ppr.get("line_rule") != "exact" or ppr.get("_hlines") != 1 or not ppr.get("_hlast"):
        return
    if ppr.get("line_pct") is None and ppr.get("line_gap") is None:
        return  # a fixed Hangul line: Hangul keeps it whole
    line = max(20, min(int(ppr["line"]), int(ppr["_hlast"])))
    if line != ppr["line"]:
        ppr["_line_fallback"] = ppr["line"]  # Hangul's DOCX import keeps the whole pitch: give it that
        ppr["line"] = line


def _anchor_line(para: M.Paragraph) -> None:
    para.ppr = dict(para.ppr, before=0, after=0, line=20, line_rule="exact")
    para.ppr.pop("line_pct", None)
    para.ppr.pop("line_gap", None)
    para.mark_rpr = {"sz": 2}
    para.ppr["_anchor_only"] = True


def _only_floating(items: list) -> bool:
    """Only drawings placed outside the text flow (and marks): the line itself would be empty."""
    found = False
    for it in items:
        if isinstance(it, (M.Shape, M.Image)) and it.floating:
            found = True
        elif isinstance(it, M.Text) and not it.text.strip():
            continue
        elif not isinstance(it, (M.Bookmark, M.LockBreak)):
            return False
    return found


def _has_content(items: list) -> bool:
    for it in items:
        if isinstance(it, M.Text):
            if it.text.strip("\n"):
                return True
        elif isinstance(it, M.Hyperlink):
            if _has_content(it.items):
                return True
        elif not isinstance(it, (M.Bookmark, M.LockBreak)):
            return True
    return False


def _blocks_have_content(blocks: list) -> bool:
    for b in blocks:
        if isinstance(b, M.Table):
            return True
        if isinstance(b, M.Paragraph) and (_has_content(b.items) or b.after):
            return True
    return False


def _obj_align(pos) -> str | None:
    if pos is None:
        return None
    ha = pos.get("horzAlign") or "LEFT"
    rel = pos.get("horzRelTo") or "COLUMN"
    if rel in ("COLUMN", "PARA", "PAGE"):
        return {"CENTER": "center", "RIGHT": "right", "OUTSIDE": "right"}.get(ha)
    return None


def _anchor(obj, pos) -> dict:
    """Floating placement for a picture, in Word terms (EMU offsets)."""
    wrap = obj.get("textWrap") or "TOP_AND_BOTTOM"
    hrel = {"PAPER": "page", "PAGE": "margin", "COLUMN": "column", "PARA": "column"}.get(pos.get("horzRelTo") or "", "column")
    vrel = {"PAPER": "page", "PAGE": "margin", "PARA": "paragraph", "LINE": "line"}.get(pos.get("vertRelTo") or "", "paragraph")
    ha = pos.get("horzAlign") or "LEFT"
    va = pos.get("vertAlign") or "TOP"
    ho, vo = _signed(pos.get("horzOffset")) * 127, _signed(pos.get("vertOffset")) * 127
    out = {"wrap": {"SQUARE": "square", "TIGHT": "square", "THROUGH": "square", "TOP_AND_BOTTOM": "topAndBottom",
                    "BEHIND_TEXT": "none", "IN_FRONT_OF_TEXT": "none"}.get(wrap, "topAndBottom"),
           "behind": wrap == "BEHIND_TEXT", "h_rel": hrel, "v_rel": vrel,
           "overlap": pos.get("allowOverlap") == "1"}
    if ha == "LEFT" or ho:
        out["h_off"] = ho if ha == "LEFT" else None
        out["h_align"] = None if ha == "LEFT" else {"CENTER": "center", "RIGHT": "right"}.get(ha, "left")
    else:
        out["h_align"] = {"CENTER": "center", "RIGHT": "right", "INSIDE": "inside", "OUTSIDE": "outside"}.get(ha, "left")
    if va == "TOP" or (vo and vrel != "paragraph"):
        out["v_off"] = vo if va == "TOP" else None
        out["v_align"] = None if va == "TOP" else {"CENTER": "center", "BOTTOM": "bottom"}.get(va, "top")
    else:
        out["v_align"] = {"CENTER": "center", "BOTTOM": "bottom"}.get(va, "top")
        if vrel == "paragraph":  # Word aligns only against page/margin
            out["v_off"], out["v_align"] = vo, None
    om = kid(obj, "outMargin")
    if om is not None:
        out["dist"] = {s: to_int(om.get(s)) * 127 for s in ("left", "right", "top", "bottom")}
    return out


def _iso_date(v: str | None) -> str | None:
    """'2024-05-01 10:20:30' and similar -> '2024-05-01T10:20:30Z'; None when unreadable."""
    m = re.match(r"\s*(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?", v or "")
    if not m:
        return None
    y, mo, d, h, mi, sec = (int(x) if x else 0 for x in m.groups())
    if not (1 <= mo <= 12 and 1 <= d <= 31 and h < 24 and mi < 60 and sec < 60):
        return None
    return f"{y:04d}-{mo:02d}-{d:02d}T{h:02d}:{mi:02d}:{sec:02d}Z"


def _sniff_image(data: bytes) -> str | None:
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:3] == b"\xff\xd8\xff":
        return "jpg"
    if data[:4] in (b"GIF8",):
        return "gif"
    if data[:2] == b"BM":
        return "bmp"
    if data[:4] in (b"II*\x00", b"MM\x00*"):
        return "tif"
    if data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
        return "emf"
    if data[:4] == b"\xd7\xcd\xc6\x9a":
        return "wmf"
    return None


def _grid_widths(cells: list, n_cols: int, table_w: int) -> list[int]:
    """Column widths (HWPUNIT) that fit every cell's width: boundaries from rows walked left to right."""
    bounds: dict[int, list] = {0: [0]}
    rows: dict[int, list] = {}
    for c in cells:
        rows.setdefault(c[0], []).append(c)
    for r, cs in rows.items():
        cs.sort(key=lambda c: c[1])
        x = None
        for row, col, rs, span, w, h, tc in cs:
            if x is None:
                # a row that does not start at column 0: its first cell's left edge is known only if col 0 is
                x = 0 if col == 0 else None
            if x is not None:
                x += max(0, w)
                bounds.setdefault(col + span, []).append(x)
            else:
                x = None
    pos = {}
    for k, v in bounds.items():
        v = sorted(v)
        pos[k] = v[len(v) // 2]
    pos.setdefault(0, 0)
    if n_cols not in pos:
        pos[n_cols] = table_w if table_w > 0 else max(pos.values()) or n_cols * 2000
    keys = sorted(k for k in pos if 0 <= k <= n_cols)
    # interpolate missing boundaries, keep them increasing
    full = []
    for i in range(n_cols + 1):
        if i in pos:
            full.append(pos[i])
            continue
        lo = max(k for k in keys if k < i)
        hi = min(k for k in keys if k > i)
        full.append(pos[lo] + (pos[hi] - pos[lo]) * (i - lo) / (hi - lo))
    widths = []
    for i in range(n_cols):
        widths.append(max(100, int(round(full[i + 1] - full[i]))))
    return widths


def read_hangul(source, losses: LossLog, keep_breaks: bool = False) -> M.Document:
    """keep_breaks: mark Hangul's own line and page breaks (from each paragraph's line layout) for Word."""
    files = open_package(source, losses)
    reader = HwpxReader(files, losses)
    reader.keep_breaks = keep_breaks
    doc = reader.read()
    if keep_breaks and reader.lock_count:
        losses.add_note("hangul_breaks", "changed",
                        "한/글의 줄·쪽 나눔을 그대로 옮겼습니다. 워드에서 글을 고치면 줄이 어색해질 수 있습니다")
    return doc


# ----------------------------------------------------------------------------- Hangul's own line breaks
# Each hp:lineseg gives the text position where a line starts. Positions count Hangul's paragraph text:
# a character is 1 (2 past the BMP), a tab 8, a control or object 8 (measured on desktop Hangul saves;
# 2,672 multi-line starts in the public set all land on a unit boundary, none splits a Latin word).
LOCK_NAME = "lockBreak"
LOCK_TAG = "{urn:docx2hwpx:lock}" + LOCK_NAME
_T_UNITS = {"tab": 8, "lineBreak": 1, "nbSpace": 1, "fwSpace": 1, "hyphen": 1}


def _unit_slots(p_el):
    """[(text position, character or None, where a mark goes in front of it)], or None when a unit of the
    paragraph has no known size (highlighter and tracked-change marks: their lines are left to Word)."""
    slots: list = []
    pos = 0

    def chars(text, holder, attr):
        nonlocal pos
        for k, c in enumerate(text or ""):
            slots.append((pos, c, ("str", holder, attr, k)))
            pos += 2 if ord(c) > 0xFFFF else 1

    for run in p_el:
        if not isinstance(run.tag, str):
            continue
        n = L(run.tag)
        if n != "run":
            if n in ("tbl", "pic"):
                slots.append((pos, None, ("el", run)))
                pos += 8
            continue
        for ch in run:
            if not isinstance(ch.tag, str):
                continue
            t = L(ch.tag)
            if t == "t":
                chars(ch.text, ch, "text")
                for c in ch:
                    if not isinstance(c.tag, str):
                        continue
                    units = _T_UNITS.get(L(c.tag))
                    if units is None:
                        return None
                    slots.append((pos, "\t" if L(c.tag) == "tab" else None, ("el", c)))
                    pos += units
                    chars(c.tail, c, "tail")
            elif t == "ctrl":
                for c in ch:
                    if isinstance(c.tag, str):
                        slots.append((pos, None, ("el", c)))
                        pos += 8
            elif t in ("markpenBegin", "markpenEnd"):
                return None
            else:
                slots.append((pos, None, ("el", ch)))
                pos += 8
    return slots


def _mark_breaks(p_el, marks: dict) -> bool:
    """Put a mark element (LOCK_TAG, kind=line|page|column) in front of the unit at each text position.
    False (nothing changed) when a position does not fit the paragraph's text: a stale line layout."""
    slots = _unit_slots(p_el)
    if not slots:
        return False
    at = {pos: i for i, (pos, _, _) in enumerate(slots)}
    found = []
    for tp, kind in marks.items():
        i = at.get(tp)
        if not i:
            return False
        a, b = slots[i - 1][1], slots[i][1]
        if a and b and a.isascii() and b.isascii() and a.isalnum() and b.isalnum():
            return False  # Hangul does not break inside a Latin word or a number: written for other text
        found.append((i, kind))
    for i, kind in sorted(found, reverse=True):
        where = slots[i][2]
        mk = etree.Element(LOCK_TAG, kind=kind)
        if where[0] == "str":
            _, holder, attr, k = where
            if attr == "text":
                s = holder.text
                holder.text, mk.tail = s[:k], s[k:]
                holder.insert(0, mk)
            else:
                s = holder.tail
                holder.tail, mk.tail = s[:k], s[k:]
                holder.addnext(mk)
        else:
            where[1].addprevious(mk)
    return True


def _trim_breaks(items: list) -> str | None:
    """Drop breaks with nothing before or after them in the paragraph (a table split the line there) and
    all but the last of breaks in a row. Returns the kind of a dropped leading break."""
    flat: list = []  # (holder list, item)

    def walk(lst):
        for it in lst:
            if isinstance(it, M.Hyperlink):
                walk(it.items)
            else:
                flat.append((lst, it))
    walk(items)

    def content(it) -> bool:
        if isinstance(it, M.Text):
            return bool(it.text)
        return not isinstance(it, (M.Bookmark, M.LockBreak))
    drop = []
    lead = None
    seen = False
    pending = None
    for lst, it in flat:
        if isinstance(it, M.LockBreak):
            if not seen:
                lead = it.kind if lead in (None, "line") else lead
                drop.append((lst, it))
            else:
                if pending is not None:
                    if pending[1].kind != "line" and it.kind == "line":
                        it.kind = pending[1].kind
                    drop.append(pending)
                pending = (lst, it)
        elif content(it):
            seen = True
            pending = None
    if pending is not None:
        drop.append(pending)
    for lst, it in drop:
        lst.remove(it)
    return lead
