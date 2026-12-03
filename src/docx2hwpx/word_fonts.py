"""Font names for the Hangul -> Word direction.

Many Hangul documents use fonts that only Hangul carries (its own HFT fonts such as 휴먼명조, 한양신명조,
신명 태명조, or fonts a user installed). Word shows a font it lacks in 바탕, whatever the font's look. The
.docx keeps the original name (Word and Hangul use it where the font exists) and its font table gives Word a
fallback (w:altName, w:family), which Word uses only when the font is missing. Measured in desktop Word
against the same lines laid out by Hangul: 바탕 is the closest width for serif (명조) fonts — 함초롬바탕's Hangul
is narrower — and 맑은 고딕 the closest for sans (고딕) fonts.
"""
from __future__ import annotations

import re

SERIF_ALT = "바탕"
SANS_ALT = "맑은 고딕"

# Fonts every Korean Windows has: Word finds them, no fallback needed.
WINDOWS_FONTS = {
    "바탕", "바탕체", "굴림", "굴림체", "돋움", "돋움체", "궁서", "궁서체", "맑은 고딕", "맑은 고딕 Semilight", "새굴림",
    "Batang", "BatangChe", "Gulim", "GulimChe", "Dotum", "DotumChe", "Gungsuh", "GungsuhChe", "Malgun Gothic",
    "바탕체", "돋움체", "굴림체", "궁서체", "Arial", "Arial Black", "Arial Narrow", "Times New Roman", "Courier New", "Calibri", "Cambria", "Candara",
    "Consolas", "Constantia", "Corbel", "Georgia", "Tahoma", "Verdana", "Trebuchet MS", "Segoe UI",
    "Symbol", "Wingdings", "Webdings", "Lucida Console", "Comic Sans MS", "Impact", "Gulim", "MS Gothic",
    "MS Mincho", "SimSun", "MingLiU",
}
# Fonts desktop Hangul installs into Windows: present wherever Hangul is, missing on a Word-only PC.
# They get a fallback but no notice.
HANGUL_TTF = {
    "함초롬바탕", "함초롬돋움", "함초롬바탕 확장", "함초롬바탕 확장B", "함초롬돋움 확장", "HCR Batang", "HCR Dotum",
    "HCR Batang Ext", "HCR Batang ExtB", "HCR Dotum Ext", "한컴 고딕", "한컴산뜻돋움", "HY견고딕", "HY견명조",
    "HY궁서B", "HY그래픽M", "HY목각파임B", "HY신명조", "HY얕은샘물M", "HY엽서L", "HY엽서M", "HY중고딕",
    "HY헤드라인M", "휴먼둥근헤드라인", "휴먼매직체", "휴먼모음T", "휴먼아미체", "휴먼엑스포", "휴먼옛체", "휴먼편지체",
    "한컴 말랑말랑 Bold", "한컴 말랑말랑 Regular", "한컴 훈민정음 가로쓰기", "한컴 훈민정음 세로쓰기",
}
_SANS = ("고딕", "돋움", "돋음", "굴림", "헤드라인", "그래픽", "산세리프", "윤고딕", "Gothic", "Dotum", "Gulim", "Sans",
         "Pretendard", "Malgun", "Arial", "Helvetica", "Verdana", "Tahoma", "Spoqa", "Noto Sans")
_SERIF = ("명조", "바탕", "신명", "궁서", "세명", "태명", "신문명", "Batang", "Myeongjo", "Serif", "Times")
_HANGUL = re.compile(r"[가-힣ㄱ-ㆎ]")


# Hangul fonts whose Latin letters, digits and blanks are about half the character size: a monospaced
# Windows face matches their line widths far better than 바탕 / 맑은 고딕 (measured in Word against Hangul:
# hyphens, digits, Latin, blanks and Korean lines).
MONO_FALLBACK = {"휴먼명조": "바탕체", "휴먼고딕": "돋움체", "한양중고딕": "돋움체"}


def fallback(name: str) -> tuple[str | None, str | None]:
    """(alt font, w:family) for a font Word may lack; (None, family) when Word has it or no class is known."""
    if not name or name in WINDOWS_FONTS:
        return None, None
    if name in MONO_FALLBACK:
        return MONO_FALLBACK[name], "modern"
    sans = any(k.lower() in name.lower() for k in _SANS)
    serif = not sans and any(k.lower() in name.lower() for k in _SERIF)
    if sans:
        return SANS_ALT, "swiss"
    if serif or _HANGUL.search(name):  # an unnamed Korean face: Word's own default (바탕), said out loud
        return SERIF_ALT, "roman"
    return None, None


def is_hangul_only(name: str) -> bool:
    """A font a Word-only PC lacks and Hangul users may not have either (worth a notice)."""
    return bool(name) and name not in WINDOWS_FONTS and name not in HANGUL_TTF


# How much wider (in em) Hangul draws a blank than Word draws the same font's blank: Hangul's blank is
# about half the character size, Word uses the font's own (narrower) blank. Measured from the same lines
# laid out by Hangul (native .hwpx) and by Word; monospaced faces already have a half-size blank.
SPACE_EXTRA_EM = {
    "바탕": 0.168, "돋움": 0.167, "굴림": 0.169, "궁서": 0.168, "맑은 고딕": 0.147, "새굴림": 0.169,
    "함초롬바탕": 0.201, "함초롬돋움": 0.206, "HCR Batang": 0.201, "HCR Dotum": 0.206,
    "HY신명조": 0.164, "HY중고딕": 0.167, "HY견고딕": 0.171, "HY견명조": 0.171, "HY헤드라인M": 0.169,
    "한컴 고딕": 0.233,
}
HANGUL_ONLY_SPACE = True
# Applied at 0.7: a line Word draws a little too wide loses its last word to the next line (a whole line),
# one a little too narrow costs nothing; measured over 1141 paragraphs against Hangul's own line count
# (same count 1099 -> 1102, Word a line longer 18 -> 10) and on page counts.
SPACE_EXTRA_SCALE = 0.7
_MONO = {"바탕체", "굴림체", "돋움체", "궁서체", "BatangChe", "GulimChe", "DotumChe", "GungsuhChe"}


def space_extra(name: str) -> float:
    """Extra blank width (em) that makes Word's blank as wide as Hangul's, for a run in this font."""
    if not name or name in _MONO:
        return 0.0
    if name in SPACE_EXTRA_EM:
        return SPACE_EXTRA_EM[name] * SPACE_EXTRA_SCALE
    if name in WINDOWS_FONTS or not HANGUL_ONLY_SPACE:
        return 0.0
    alt, _ = fallback(name)  # a font Word lacks is drawn in its fallback (measured the same way)
    return SPACE_EXTRA_EM.get(alt or "", 0.0) * SPACE_EXTRA_SCALE


_ODD = re.compile(r"[一-鿿｡-ﾟ]")
_PDF_NAME = re.compile(r"^\*?(.+?)(?:,(?:Bold|Italic|BoldItalic))?-Identity-H$")


def repair_name(name: str) -> str:
    """Undo a face name stored in the wrong code page (CP949 bytes read as UTF-8 / CP932) and the
    "*Name-Identity-H" form PDF converters leave; only when the result is a clean Korean/Latin name."""
    if not name:
        return name
    out = name
    if _ODD.search(out):
        for wrong, right in (("cp949", "utf-8"), ("cp932", "cp949")):
            try:
                cand = out.encode(wrong).decode(right)
            except (UnicodeError, LookupError):
                continue
            if not _ODD.search(cand) and re.fullmatch(r"[가-힣 A-Za-z0-9*,_\-]+", cand):
                out = cand
                break
    m = _PDF_NAME.match(out)
    if m and not _ODD.search(m.group(1)):
        out = m.group(1)
    return out
