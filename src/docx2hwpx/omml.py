"""LaTeX (as python-hwpx reads a Hangul equation script) -> Word equation (OMML).

Covers what Hangul equations commonly hold: fractions, roots, scripts, big operators with limits,
brackets, matrices and cases, accents, function names, Greek letters and operator symbols. Anything
else raises ValueError and the caller keeps the equation as text.
"""
from __future__ import annotations

import re

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "{%s}" % M_NS
W = "{%s}" % W_NS

SYMBOLS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε", "zeta": "ζ",
    "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν",
    "xi": "ξ", "omicron": "ο", "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ", "sigma": "σ",
    "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ",
    "omega": "ω", "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "times": "×", "div": "÷", "pm": "±", "mp": "∓", "cdot": "⋅", "cdots": "⋯", "ldots": "…", "dots": "…",
    "vdots": "⋮", "ddots": "⋱", "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠",
    "approx": "≈", "equiv": "≡", "sim": "∼", "simeq": "≃", "cong": "≅", "propto": "∝", "infty": "∞",
    "rightarrow": "→", "to": "→", "leftarrow": "←", "Rightarrow": "⇒", "Leftarrow": "⇐",
    "leftrightarrow": "↔", "Leftrightarrow": "⇔", "uparrow": "↑", "downarrow": "↓", "mapsto": "↦",
    "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "supset": "⊃", "subseteq": "⊆", "supseteq": "⊇",
    "cup": "∪", "cap": "∩", "emptyset": "∅", "varnothing": "∅", "forall": "∀", "exists": "∃", "neg": "¬",
    "land": "∧", "wedge": "∧", "lor": "∨", "vee": "∨", "partial": "∂", "nabla": "∇", "angle": "∠",
    "triangle": "△", "perp": "⊥", "parallel": "∥", "circ": "∘", "bullet": "∙", "star": "⋆", "ast": "∗",
    "therefore": "∴", "because": "∵", "prime": "′", "degree": "°", "ll": "≪", "gg": "≫", "oplus": "⊕",
    "otimes": "⊗", "odot": "⊙", "hbar": "ℏ", "ell": "ℓ", "Re": "ℜ", "Im": "ℑ", "aleph": "ℵ",
    "lbrace": "{", "rbrace": "}", "langle": "⟨", "rangle": "⟩", "lfloor": "⌊", "rfloor": "⌋",
    "lceil": "⌈", "rceil": "⌉", "vert": "|", "Vert": "‖", "mid": "∣", "backslash": "\\", "%": "%",
    "$": "$", "#": "#", "&": "&", "_": "_", "{": "{", "}": "}", ",": " ", ";": " ", ":": " ", "!": "",
    "quad": " ", "qquad": "  ", " ": " ", "colon": ":", "square": "□", "Box": "□", "diamond": "◇",
    "smile": "⌣", "frown": "⌢", "dagger": "†", "ddagger": "‡", "S": "§", "P": "¶", "cent": "¢",
}
NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭", "oint": "∮",
        "bigcup": "⋃", "bigcap": "⋂", "bigoplus": "⨁", "bigotimes": "⨂", "bigvee": "⋁", "bigwedge": "⋀"}
FUNCS = {"sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
         "coth", "log", "ln", "lg", "exp", "lim", "max", "min", "sup", "inf", "det", "gcd", "deg", "dim",
         "arg", "ker", "hom", "Pr", "limsup", "liminf"}
ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "tilde": "\u0303", "widetilde": "\u0303", "vec": "\u20d7",
           "dot": "\u0307", "ddot": "\u0308", "bar": "\u0305", "acute": "\u0301", "grave": "\u0300",
           "breve": "\u0306", "check": "\u030c", "overrightarrow": "\u20d7", "overleftarrow": "\u20d6"}
STYLES = {"mathrm": "p", "rm": "p", "mathbf": "b", "bf": "b", "mathit": "i", "it": "i", "mathsf": "p",
          "mathtt": "p", "operatorname": "p", "mathbb": "p", "mathcal": "p", "boldsymbol": "bi"}
MATRIX = {"matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"),
          "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖"), "cases": ("{", ""), "array": ("", ""),
          "aligned": ("", ""), "align": ("", ""), "align*": ("", ""), "eqnarray": ("", ""),
          "split": ("", ""), "gathered": ("", ""), "smallmatrix": ("", "")}
DELIMS = {"(": "(", ")": ")", "[": "[", "]": "]", "\\{": "{", "\\}": "}", "|": "|", "\\|": "‖", ".": "",
          "\\langle": "⟨", "\\rangle": "⟩", "\\lfloor": "⌊", "\\rfloor": "⌋", "\\lceil": "⌈", "\\rceil": "⌉",
          "\\lbrace": "{", "\\rbrace": "}", "\\vert": "|", "\\Vert": "‖", "<": "⟨", ">": "⟩", "/": "/"}

_TOKEN = re.compile(r"\\[A-Za-z]+\*?|\\.|[{}^_&]|\s+|.", re.S)


def tokenize(src: str) -> list[str]:
    return [t for t in _TOKEN.findall(src)]


class _Parser:
    def __init__(self, src: str, rpr: dict | None):
        self.toks = tokenize(src)
        self.i = 0
        self.rpr = rpr or {}
        self.depth = 0

    # ------------------------------------------------------------------ tokens
    def peek(self, skip_ws=True):
        j = self.i
        while skip_ws and j < len(self.toks) and self.toks[j].isspace():
            j += 1
        return self.toks[j] if j < len(self.toks) else None

    def next(self, skip_ws=True):
        while skip_ws and self.i < len(self.toks) and self.toks[self.i].isspace():
            self.i += 1
        if self.i >= len(self.toks):
            return None
        t = self.toks[self.i]
        self.i += 1
        return t

    # ------------------------------------------------------------------ elements
    def run(self, text: str, sty: str | None = None, plain_text: bool = False):
        r = etree.Element(M + "r")
        if sty or plain_text:
            mr = etree.SubElement(r, M + "rPr")
            if plain_text:
                etree.SubElement(mr, M + "nor")
            else:
                etree.SubElement(mr, M + "sty", {M + "val": sty})
        wr = etree.SubElement(r, W + "rPr")
        font = "Cambria Math"
        if plain_text:
            font = (self.rpr.get("fonts") or {}).get("eastAsia") or font
        etree.SubElement(wr, W + "rFonts", {W + "ascii": font, W + "hAnsi": font, W + "eastAsia": font})
        if self.rpr.get("color"):
            etree.SubElement(wr, W + "color", {W + "val": self.rpr["color"]})
        if self.rpr.get("sz"):
            etree.SubElement(wr, W + "sz", {W + "val": str(self.rpr["sz"])})
            etree.SubElement(wr, W + "szCs", {W + "val": str(self.rpr["sz"])})
        t = etree.SubElement(r, M + "t")
        t.text = text
        if text != text.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return r

    @staticmethod
    def wrap(tag: str, items: list):
        el = etree.Element(M + tag)
        for it in items:
            el.append(it)
        return el

    # ------------------------------------------------------------------ grammar
    def parse_until(self, stops: tuple) -> list:
        self.depth += 1
        if self.depth > 60:
            raise ValueError("too deep")
        out: list = []
        while True:
            t = self.peek()
            if t is None or t in stops:
                break
            if t == "\\right" or t == "\\end":
                break
            if t == "\\atop" or t == "\\over" or t == "\\choose":
                self.next()
                rest = self.parse_until(stops)
                f = etree.Element(M + "f")
                if t != "\\over":
                    fpr = etree.SubElement(f, M + "fPr")
                    etree.SubElement(fpr, M + "type", {M + "val": "noBar"})
                f.append(self.wrap("num", out))
                f.append(self.wrap("den", rest))
                out = [f]
                if t == "\\choose":
                    out = [self.delim("(", ")", [out])]
                break
            out.extend(self.parse_item())
        self.depth -= 1
        return out

    def parse_group(self) -> list:
        """One argument: a {group} or a single token."""
        t = self.peek()
        if t is None:
            return []
        if t == "{":
            self.next()
            items = self.parse_until(("}",))
            if self.peek() == "}":
                self.next()
            return items
        return self.parse_atom()

    def parse_item(self) -> list:
        base = self.parse_atom()
        sub = sup = None
        while self.peek() in ("^", "_"):
            op = self.next()
            arg = self.parse_group()
            if op == "^":
                sup = arg
            else:
                sub = arg
        if sub is None and sup is None:
            return base
        if base and base[0].tag == M + "nary" and len(base) == 1:
            nary = base[0]
            pr = nary.find(M + "naryPr")
            if sub is not None:
                nary.find(M + "sub").extend(sub)
                pr.find(M + "subHide").set(M + "val", "0")
            if sup is not None:
                nary.find(M + "sup").extend(sup)
                pr.find(M + "supHide").set(M + "val", "0")
            nary.find(M + "e").extend(self.parse_item() if self.peek() not in (None, "}", "&", "\\\\") else [])
            return base
        if base and base[0].tag == M + "func" and len(base) == 1 and sub is not None and sup is None:
            func = base[0]
            fname = func.find(M + "fName")
            name_runs = list(fname)
            for r in name_runs:
                fname.remove(r)
            low = etree.SubElement(fname, M + "limLow")
            low.append(self.wrap("e", name_runs))
            low.append(self.wrap("lim", sub))
            return base
        if base and base[0].tag == M + "func" and len(base) == 1:
            func = base[0]
            fname = func.find(M + "fName")
            name_runs = list(fname)
            for r in name_runs:
                fname.remove(r)
            fname.append(self.scripts(name_runs, sub, sup))
            return base
        if not base:
            base = [self.run("\u200b")]
        if len(base) > 1:
            return base[:-1] + [self.scripts([base[-1]], sub, sup)]
        return [self.scripts(base, sub, sup)]

    def scripts(self, base: list, sub, sup):
        if sub is not None and sup is not None:
            el = etree.Element(M + "sSubSup")
            el.append(self.wrap("e", base))
            el.append(self.wrap("sub", sub))
            el.append(self.wrap("sup", sup))
        elif sup is not None:
            el = etree.Element(M + "sSup")
            el.append(self.wrap("e", base))
            el.append(self.wrap("sup", sup))
        else:
            el = etree.Element(M + "sSub")
            el.append(self.wrap("e", base))
            el.append(self.wrap("sub", sub))
        return el

    def delim(self, beg: str, end: str, groups: list):
        d = etree.Element(M + "d")
        pr = etree.SubElement(d, M + "dPr")
        etree.SubElement(pr, M + "begChr", {M + "val": beg})
        etree.SubElement(pr, M + "endChr", {M + "val": end})
        for g in groups:
            d.append(self.wrap("e", g))
        return d

    def parse_atom(self) -> list:
        t = self.next()
        if t is None:
            return []
        if t == "{":
            items = self.parse_until(("}",))
            if self.peek() == "}":
                self.next()
            return items
        if t in ("}", "&"):
            return []
        if t == "\\\\":
            return []
        if not t.startswith("\\"):
            if t in "^_":
                return []
            return [self.run(t)]
        name = t[1:]
        if name == "frac" or name == "dfrac" or name == "tfrac":
            num, den = self.parse_group(), self.parse_group()
            f = etree.Element(M + "f")
            f.append(self.wrap("num", num))
            f.append(self.wrap("den", den))
            return [f]
        if name == "binom":
            num, den = self.parse_group(), self.parse_group()
            f = etree.Element(M + "f")
            fpr = etree.SubElement(f, M + "fPr")
            etree.SubElement(fpr, M + "type", {M + "val": "noBar"})
            f.append(self.wrap("num", num))
            f.append(self.wrap("den", den))
            return [self.delim("(", ")", [[f]])]
        if name == "sqrt":
            deg = None
            if self.peek() == "[":
                self.next()
                deg = self.parse_until(("]",))
                if self.peek() == "]":
                    self.next()
            body = self.parse_group()
            rad = etree.Element(M + "rad")
            pr = etree.SubElement(rad, M + "radPr")
            if not deg:
                etree.SubElement(pr, M + "degHide", {M + "val": "1"})
            rad.append(self.wrap("deg", deg or []))
            rad.append(self.wrap("e", body))
            return [rad]
        if name in NARY:
            nary = etree.Element(M + "nary")
            pr = etree.SubElement(nary, M + "naryPr")
            etree.SubElement(pr, M + "chr", {M + "val": NARY[name]})
            if name.startswith(("int", "iint", "iiint", "oint")):
                etree.SubElement(pr, M + "limLoc", {M + "val": "subSup"})
            etree.SubElement(pr, M + "subHide", {M + "val": "1"})
            etree.SubElement(pr, M + "supHide", {M + "val": "1"})
            etree.SubElement(nary, M + "sub")
            etree.SubElement(nary, M + "sup")
            etree.SubElement(nary, M + "e")
            return [nary]
        if name in FUNCS or name == "operatorname":
            text = name
            if name == "operatorname":
                text = "".join(_plain(self.parse_group()))
            func = etree.Element(M + "func")
            fname = etree.SubElement(func, M + "fName")
            fname.append(self.run(text, sty="p"))
            arg = self.parse_item() if self.peek() not in (None, "}", "&", "\\\\", "^", "_", "\\right") else []
            if self.peek() in ("^", "_"):
                func.append(self.wrap("e", []))
                return [func]
            func.append(self.wrap("e", arg))
            return [func]
        if name in ACCENTS:
            body = self.parse_group()
            acc = etree.Element(M + "acc")
            pr = etree.SubElement(acc, M + "accPr")
            etree.SubElement(pr, M + "chr", {M + "val": ACCENTS[name]})
            acc.append(self.wrap("e", body))
            return [acc]
        if name in ("overline", "underline"):
            body = self.parse_group()
            bar = etree.Element(M + "bar")
            pr = etree.SubElement(bar, M + "barPr")
            etree.SubElement(pr, M + "pos", {M + "val": "top" if name == "overline" else "bot"})
            bar.append(self.wrap("e", body))
            return [bar]
        if name in STYLES:
            if self.peek() == "{":
                body_tokens = self.raw_group()
                return [self.run(_strip_cmds(body_tokens), sty=STYLES[name])]
            return []
        if name in ("text", "textrm", "mbox", "hbox", "textbf", "textit"):
            body = self.raw_group(keep_ws=True)
            return [self.run(_strip_cmds(body), plain_text=True)]
        if name == "left":
            beg = self.delim_token()
            inner = self.parse_until(())
            end = ""
            if self.peek() == "\\right":
                self.next()
                end = self.delim_token()
            return [self.delim(beg, end, [inner])]
        if name == "begin":
            env = "".join(self.raw_group())
            if env not in MATRIX:
                raise ValueError("environment " + env)
            if env == "array" and self.peek() == "{":
                self.raw_group()
            rows = [[[]]]
            while True:
                t2 = self.peek()
                if t2 is None:
                    break
                if t2 == "\\end":
                    self.next()
                    self.raw_group()
                    break
                if t2 == "&":
                    self.next()
                    rows[-1].append([])
                    continue
                if t2 == "\\\\":
                    self.next()
                    rows.append([[]])
                    continue
                rows[-1][-1].extend(self.parse_until(("&", "\\\\")))
            if rows and rows[-1] == [[]] and len(rows) > 1:
                rows.pop()
            ncols = max(len(r) for r in rows)
            m = etree.Element(M + "m")
            mpr = etree.SubElement(m, M + "mPr")
            mcs = etree.SubElement(mpr, M + "mcs")
            mc = etree.SubElement(mcs, M + "mc")
            mcpr = etree.SubElement(mc, M + "mcPr")
            etree.SubElement(mcpr, M + "count", {M + "val": str(ncols)})
            etree.SubElement(mcpr, M + "mcJc", {M + "val": "left" if env in ("cases", "aligned", "align",
                                                                            "align*", "split") else "center"})
            for r in rows:
                mr = etree.SubElement(m, M + "mr")
                for c in range(ncols):
                    mr.append(self.wrap("e", r[c] if c < len(r) else []))
            beg, end = MATRIX[env]
            if beg or end:
                return [self.delim(beg, end, [[m]])]
            return [m]
        if name in ("big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr", "biggl", "biggr"):
            return [self.run(DELIMS.get(self.next() or "", ""))]
        if name in ("displaystyle", "textstyle", "scriptstyle", "limits", "nolimits", "nonumber", "notag"):
            return []
        if name in SYMBOLS:
            return [self.run(SYMBOLS[name])] if SYMBOLS[name] else []
        if len(name) == 1:
            return [self.run(name)]
        raise ValueError("command " + name)

    def delim_token(self) -> str:
        t = self.next()
        if t is None:
            return ""
        return DELIMS.get(t, t if not t.startswith("\\") else "")

    def raw_group(self, keep_ws: bool = False) -> list:
        if self.peek() != "{":
            t = self.next()
            return [t] if t else []
        self.next()
        depth, out = 1, []
        while self.i < len(self.toks):
            t = self.toks[self.i]
            self.i += 1
            if t == "{":
                depth += 1
            elif t == "}":
                depth -= 1
                if depth == 0:
                    break
            out.append(t)
        return out if keep_ws else [t for t in out if not t.isspace()]


def _strip_cmds(tokens: list) -> str:
    out = []
    for t in tokens:
        if t in ("{", "}"):
            continue
        if t.startswith("\\"):
            out.append(SYMBOLS.get(t[1:], "" if t[1:].isalpha() else t[1:]))
        else:
            out.append(t)
    return "".join(out)


def _plain(items: list) -> list:
    out = []
    for el in items:
        for t in el.iter(M + "t"):
            out.append(t.text or "")
    return out


def latex_to_omml(latex: str, rpr: dict | None = None):
    """An m:oMath element for latex. Raises ValueError for what it cannot express."""
    p = _Parser(latex, rpr)
    items = p.parse_until(())
    if p.peek() is not None:
        raise ValueError("unbalanced")
    if not items:
        raise ValueError("empty")
    math = etree.Element(M + "oMath", nsmap={"m": M_NS, "w": W_NS})
    for it in items:
        math.append(it)
    return math
