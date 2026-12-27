# -*- coding: utf-8 -*-
r"""omml_kit.py — lightweight LaTeX-like input -> native Word OMML equations.

Zero third-party dependencies beyond what DSH already bundles (lxml, python-docx).
Interpreter: the DSH bundled Python (3.12 on Windows, with lxml and python-docx),
normally at %USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe.
No third-party packages beyond that bundled runtime are required.

Quick use with python-docx:

    from docx import Document
    from omml_kit import add_rich_text, add_display_math

    doc = Document()
    p = doc.add_paragraph()
    add_rich_text(p, r"设 $z=x+iy$，则 $|z|^2=x^2+y^2$。")
    add_display_math(doc, r"\\oint_C \\frac{e^{2z}}{z^2}\\,dz=2\\pi i")

The resulting DOCX contains native OMML (<m:oMath> …), editable in Microsoft
Word, not screenshots and not plain-text superscripts.
"""
from __future__ import annotations

import re
from typing import Iterable, List, Optional, Sequence

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"


class FormulaSyntaxError(ValueError):
    """Raised when the lightweight formula input cannot be parsed."""


def _m(tag: str) -> str:
    return "{%s}%s" % (M_NS, tag)


def _clean_operator_name(raw: str) -> str:
    """Allow spacing commands inside \\operatorname{...}/\\operatorname*{...}."""
    for cmd, rep in ((",", "\u2009"), (";", "\u2005"), (":", "\u2005"), ("!", ""),
                     (" ", "\u00a0"), ("quad", "\u2003")):
        raw = raw.replace("\\" + cmd + (" " if cmd.isalpha() else ""), rep)
    return raw.replace("~", "\u00a0")


_LIMIT_DISPLAY = {"limsup": "lim sup", "liminf": "lim inf"}

# Binary operators / relations that LibreOffice rejects as red error tokens
# when they have no left or right operand (e.g. an inline exercise "$|z|=$____").
_DANGLING_OPS = set("=<>≤≥≠≈≡∼≃≅∝→←↔⇒⇔⟹⟺↦∈∉∋⊂⊆⊃⊇∪∩+−±∓×÷⋅∗")


def _math_text(elements) -> str:
    """Concatenated m:t text of a list of OMML elements."""
    return "".join(
        t.text or ""
        for e in elements
        for t in e.iter("{%s}t" % M_NS)
    )


def _complete_dangling_relations(children: List[etree._Element]) -> List[etree._Element]:
    """Add invisible zero-width operands around dangling relations for LibreOffice."""
    items = list(children)
    if not items:
        return items

    def plain(el):
        if isinstance(el.tag, str) and el.tag == _m("r"):
            return "".join(t.text or "" for t in el.findall(_m("t")))
        return None

    def is_space(el):
        txt = plain(el)
        return txt is not None and txt.strip() == ""

    first = 0
    while first < len(items) and is_space(items[first]):
        first += 1
    last = len(items) - 1
    while last >= 0 and is_space(items[last]):
        last -= 1
    changed = False
    if first <= last:
        lead = plain(items[first])
        if lead is not None and lead.strip() in _DANGLING_OPS:
            items.insert(first, mr("\u200b", upright=True))
            changed = True
            last += 1
        tail = plain(items[last])
        if tail is not None and tail.strip() in _DANGLING_OPS:
            items.insert(last + 1, mr("\u200b", upright=True))
            changed = True
    return items if changed else children


def _el(tag: str) -> etree._Element:
    return etree.Element(_m(tag))


def _sub(parent: etree._Element, tag: str) -> etree._Element:
    return etree.SubElement(parent, _m(tag))


def _val(parent: etree._Element, tag: str, value: str) -> etree._Element:
    e = _sub(parent, tag)
    e.set(_m("val"), value)
    return e


# --------------------------------------------------------------------------
# OMML atoms / structures
# --------------------------------------------------------------------------

def mr(text: str, upright: bool = False, normal_text: bool = False) -> etree._Element:
    """Math run. `upright` => plain style (sin, Re, d); `normal_text` => \\text{}."""
    r = _el("r")
    if upright or normal_text:
        rpr = _sub(r, "rPr")
        if normal_text:
            _sub(rpr, "nor")
        else:
            _val(rpr, "sty", "p")
    t = _sub(r, "t")
    t.text = text
    t.set("{%s}space" % XML_NS, "preserve")
    return r


def _append(parent: etree._Element, content) -> None:
    if content is None:
        return
    if isinstance(content, (list, tuple)):
        for item in content:
            _append(parent, item)
    elif isinstance(content, str):
        parent.append(mr(content))
    else:
        parent.append(content)


def frac(num, den, bar: bool = True) -> etree._Element:
    f = _el("f")
    if not bar:
        pr = _sub(f, "fPr")
        _val(pr, "type", "noBar")
    _append(_sub(f, "num"), num)
    _append(_sub(f, "den"), den)
    return f


def sub(base, s) -> etree._Element:
    e = _el("sSub")
    _append(_sub(e, "e"), base)
    _append(_sub(e, "sub"), s)
    return e


def sup(base, s) -> etree._Element:
    e = _el("sSup")
    _append(_sub(e, "e"), base)
    _append(_sub(e, "sup"), s)
    return e


def subsup(base, sb, sp) -> etree._Element:
    e = _el("sSubSup")
    _append(_sub(e, "e"), base)
    _append(_sub(e, "sub"), sb)
    _append(_sub(e, "sup"), sp)
    return e


def rad(body, degree=None) -> etree._Element:
    e = _el("rad")
    pr = _sub(e, "radPr")
    if degree is None:
        _val(pr, "degHide", "1")
    deg = _sub(e, "deg")
    if degree is not None:
        _append(deg, degree)
    _append(_sub(e, "e"), body)
    return e


def limlow(base, cond) -> etree._Element:
    e = _el("limLow")
    _append(_sub(e, "e"), base)
    _append(_sub(e, "lim"), cond)
    return e


def limupp(base, lim) -> etree._Element:
    e = _el("limUpp")
    _append(_sub(e, "e"), base)
    _append(_sub(e, "lim"), lim)
    return e


def func(fname, arg) -> etree._Element:
    """Function application: operator/name (often limLow) followed by its operand.

    <m:func><m:fName>…</m:fName><m:e>operand</m:e></m:func>
    """
    e = _el("func")
    _append(_sub(e, "fName"), fname)
    _append(_sub(e, "e"), arg)
    return e


def borderbox(body) -> etree._Element:
    e = _el("borderBox")
    _append(_sub(e, "e"), body)
    return e


def groupchr(body, pos: str = "bot", chr_: str = None) -> etree._Element:
    """Group character: underbrace (pos=bot, ⏟) or overbrace (pos=top, ⏞)."""
    if chr_ is None:
        chr_ = "⏞" if pos == "top" else "⏟"
    e = _el("groupChr")
    pr = _sub(e, "groupChrPr")
    _val(pr, "chr", chr_)
    _val(pr, "pos", pos)
    _val(pr, "vertJc", "top" if pos == "bot" else "bot")
    _append(_sub(e, "e"), body)
    return e


def nary(ch: str, low, high, body, loc: str = "subSup") -> etree._Element:
    e = _el("nary")
    pr = _sub(e, "naryPr")
    _val(pr, "chr", ch)
    _val(pr, "limLoc", loc)
    if not low:
        _val(pr, "subHide", "1")
    if not high:
        _val(pr, "supHide", "1")
    sb = _sub(e, "sub")
    if low:
        _append(sb, low)
    sp = _sub(e, "sup")
    if high:
        _append(sp, high)
    eb = _sub(e, "e")
    if body:
        _append(eb, body)
    return e


def delimiter(beg: str, end: str, body) -> etree._Element:
    d = _el("d")
    pr = _sub(d, "dPr")
    _val(pr, "begChr", beg)
    _val(pr, "endChr", end)
    _append(_sub(d, "e"), body)
    return d


def bar(body, pos: str = "top") -> etree._Element:
    e = _el("bar")
    pr = _sub(e, "barPr")
    _val(pr, "pos", pos)
    _append(_sub(e, "e"), body)
    return e


def accent(body, chr_: str) -> etree._Element:
    e = _el("acc")
    pr = _sub(e, "accPr")
    _val(pr, "chr", chr_)
    _append(_sub(e, "e"), body)
    return e


def eqarr(rows: Sequence[Sequence[etree._Element]]) -> etree._Element:
    e = _el("eqArr")
    for row in rows:
        _append(_sub(e, "e"), list(row))
    return e


def matrix(rows: Sequence[Sequence[Sequence[etree._Element]]]) -> etree._Element:
    m = _el("m")
    if rows:
        ncols = max(len(r) for r in rows)
        pr = _sub(m, "mPr")
        mcs = _sub(pr, "mcs")
        mc = _sub(mcs, "mc")
        mcpr = _sub(mc, "mcPr")
        c = _sub(mcpr, "count")
        c.set(_m("val"), str(ncols))
        jc = _sub(mcpr, "mcJc")
        jc.set(_m("val"), "center")
        for row in rows:
            mr_el = _sub(m, "mr")
            cells = list(row) + [[] for _ in range(ncols - len(row))]
            for cell in cells:
                _append(_sub(mr_el, "e"), list(cell))
    return m


def omath(*children) -> etree._Element:
    o = _el("oMath")
    _append(o, list(children))
    return o


def omath_para(src_or_children, jc: str = "center") -> etree._Element:
    """Display equation container <m:oMathPara>."""
    e = _el("oMathPara")
    pr = _sub(e, "oMathParaPr")
    _val(pr, "jc", jc)
    if isinstance(src_or_children, str):
        children = _complete_dangling_relations(Parser(src_or_children).parse())
    else:
        children = list(src_or_children)
    o = _sub(e, "oMath")
    _append(o, children)
    return e


# --------------------------------------------------------------------------
# Symbols understood in commands
# --------------------------------------------------------------------------

GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "omicron": "ο", "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ",
    "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "φ",
    "varphi": "ϕ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}

SYMBOLS = {
    # binary operators
    "cdot": "⋅", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗",
    "star": "⋆", "circ": "∘", "bullet": "∙", "oplus": "⊕", "ominus": "⊖",
    "otimes": "⊗", "odot": "⊙", "cup": "∪", "cap": "∩", "setminus": "∖",
    "wedge": "∧", "land": "∧", "vee": "∨", "lor": "∨",
    # relations
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠",
    "approx": "≈", "equiv": "≡", "sim": "∼", "simeq": "≃", "propto": "∝",
    "ll": "≪", "gg": "≫", "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂",
    "subseteq": "⊆", "supset": "⊃", "supseteq": "⊇", "emptyset": "∅",
    "varnothing": "∅", "mid": "∣", "parallel": "∥", "perp": "⊥",
    # arrows
    "to": "→", "rightarrow": "→", "leftarrow": "←", "leftrightarrow": "↔",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔",
    "longrightarrow": "⟶", "longleftarrow": "⟵", "mapsto": "↦",
    "uparrow": "↑", "downarrow": "↓", "implies": "⟹", "iff": "⟺",
    # misc symbols
    "infty": "∞", "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃",
    "neg": "¬", "angle": "∠", "triangle": "△", "degree": "°", "ell": "ℓ",
    "hbar": "ℏ", "aleph": "ℵ", "ldots": "…", "dots": "…", "cdots": "⋯",
    "vdots": "⋮", "ddots": "⋱", "prime": "′", "square": "□", "blacksquare": "■",
    "langle": "⟨", "rangle": "⟩", "lvert": "|", "rvert": "|", "vert": "|",
    "Vert": "‖", "lVert": "‖", "rVert": "‖", "lfloor": "⌊", "rfloor": "⌋",
    "lceil": "⌈", "rceil": "⌉", "Re": "ℜ", "Im": "ℑ", "wp": "℘",
    "gtrsim": "≳", "lesssim": "≲", "geqslant": "⩾", "leqslant": "⩽",
    "nless": "≮", "ngtr": "≯", "nleq": "≰", "ngeq": "≱", "nequiv": "≢",
    "nsubseteq": "⊈", "nsupseteq": "⊉", "subsetneqq": "⫋", "supsetneqq": "⫌",
    "varsubsetneq": "⊊", "varsupsetneq": "⊋", "trianglelefteq": "⊴",
    "trianglerighteq": "⊵", "unlhd": "⊴", "unrhd": "⊵", "triangleq": "≜",
    "cong": "≅", "asymp": "≍", "doteq": "≐", "models": "⊨", "vdash": "⊢",
    "dashv": "⊣", "top": "⊤", "bot": "⊥", "therefore": "∴", "because": "∵",
    "colon": ":", "backepsilon": "϶", "mho": "℧", "Finv": "Ⅎ",
    "Uparrow": "⇑", "Downarrow": "⇓", "Updownarrow": "⇕", "nearrow": "↗",
    "searrow": "↘", "swarrow": "↙", "nwarrow": "↖", "hookrightarrow": "↪",
    "hookleftarrow": "↩", "rightleftharpoons": "⇌", "leftrightarrows": "⇆",
    "rightrightarrows": "⇉", "longmapsto": "⟼", "leadsto": "⇝",
    "imath": "ı", "jmath": "ȷ", "varkappa": "ϰ", "digamma": "ϝ",
    "eth": "ð", "S": "§", "P": "¶", "copyright": "©", "pounds": "£",
    "Box": "□", "Diamond": "◇", "lozenge": "◊", "bigstar": "★",
    "dagger": "†", "ddagger": "‡", "checkmark": "✓", "maltese": "✠",
    "clubsuit": "♣", "diamondsuit": "♢", "heartsuit": "♡", "spadesuit": "♠",
    "flat": "♭", "natural": "♮", "sharp": "♯", "surd": "√", "measuredangle": "∡",
    "sphericalangle": "∢", "complement": "∁", "smallsetminus": "∖",
    "uplus": "⊎", "sqcup": "⊔", "sqcap": "⊓", "curlyvee": "⋎", "curlywedge": "⋏",
    "amalg": "⨿", "ltimes": "⋉", "rtimes": "⋊", "wr": "≀", "bigtriangleup": "△",
    "bigtriangledown": "▽", "lhd": "⊲", "rhd": "⊳",
    "dotplus": "∔", "Join": "⋈", "bowtie": "⋈",
    # escaped literal characters
    "{": "{", "}": "}", "|": "‖", "%": "%", "_": "_", "&": "&", "#": "#",
    "$": "$", "backslash": "∖",
}

SPACES = {
    ",": "\u2009", ":": "\u2005", ";": "\u2004", "!": "", " ": "\u00a0",
    "quad": "\u2003", "qquad": "\u2003\u2003", "enspace": "\u2002",
}

NARY = {
    "sum": ("∑", "undOvr"), "prod": ("∏", "undOvr"), "coprod": ("∐", "undOvr"),
    "int": ("∫", "subSup"), "iint": ("∬", "subSup"), "iiint": ("∭", "subSup"),
    "oint": ("∮", "subSup"), "oiint": ("∯", "subSup"), "oiiint": ("∰", "subSup"),
    "bigcup": ("⋃", "undOvr"), "bigcap": ("⋂", "undOvr"),
    "bigoplus": ("⨁", "undOvr"), "bigotimes": ("⨂", "undOvr"),
}

FUNCTIONS = [
    "arcsin", "arccos", "arctan", "arccot", "sinh", "cosh", "tanh", "coth",
    "sin", "cos", "tan", "cot", "sec", "csc", "log", "ln", "lg", "exp",
    "arg", "deg", "dim", "ker", "gcd", "det", "Pr", "mod", "bmod", "sgn",
    "erf", "erfc", "asin", "acos", "atan", "sech", "csch", "arctg", "arcctg",
    "ctg", "tg", "sh", "ch", "th", "cth", "Res", "tr", "rank", "diag",
]
LIMIT_FUNCTIONS = {"lim", "max", "min", "sup", "inf", "limsup", "liminf"}

BLACKBOARD = {"C": "ℂ", "R": "ℝ", "Z": "ℤ", "Q": "ℚ", "N": "ℕ", "P": "ℙ", "H": "ℍ"}

# Commands that end the operand of a big operator (sum/integral).
OPERAND_BOUNDARY_CMDS = {
    "le", "leq", "ge", "geq", "ne", "neq", "approx", "equiv", "sim", "simeq",
    "propto", "to", "rightarrow", "leftarrow", "leftrightarrow", "Rightarrow",
    "Leftarrow", "Leftrightarrow", "longrightarrow", "longleftarrow", "mapsto",
    "implies", "iff", "in", "notin", "ni", "subset", "subseteq", "supset",
    "supseteq", "mid", "parallel", "perp", "quad", "qquad",
    "right", "end", "\\",
}
OPERAND_BOUNDARY_CHARS = set("+-−=<>,;)]}&")


# --------------------------------------------------------------------------
# Recursive-descent parser for the lightweight formula language
# --------------------------------------------------------------------------

class Parser:
    def __init__(self, src: str, style: str = "display"):
        self.s = src
        self.i = 0
        self.n = len(src)
        # "inline": big operators use side scripts so行内公式不会撑高行距;
        # "display": sums/products stack limits; integrals always use side scripts.
        self.style = "inline" if style == "inline" else "display"

    # ---- low-level scanning ------------------------------------------------
    def error(self, msg: str) -> FormulaSyntaxError:
        lo = max(0, self.i - 18)
        hi = min(self.n, self.i + 18)
        return FormulaSyntaxError(f"{msg} at position {self.i}: …{self.s[lo:hi]}…")

    def skip_ws(self) -> None:
        while self.i < self.n and self.s[self.i] in " \t\r\n":
            self.i += 1

    def peek_command(self) -> str:
        if self.i >= self.n or self.s[self.i] != "\\":
            return ""
        j = self.i + 1
        if j >= self.n:
            return "\\"
        if self.s[j].isascii() and self.s[j].isalpha():
            k = j + 1
            while k < self.n and self.s[k].isascii() and self.s[k].isalpha():
                k += 1
            return self.s[j:k]
        if self.s[j] == "\\":
            return "\\\\"
        return self.s[j]

    def read_command(self) -> str:
        name = self.peek_command()
        if not name:
            raise self.error("Expected a command")
        if name == "\\\\":
            self.i += 2
        else:
            self.i += 1 + len(name)
        return name

    def read_raw_group(self) -> str:
        """Read a braced argument verbatim (for \\text, \\mathrm, env names)."""
        self.skip_ws()
        if self.i >= self.n or self.s[self.i] != "{":
            raise self.error("Expected '{'")
        self.i += 1
        start = self.i
        depth = 1
        while self.i < self.n:
            c = self.s[self.i]
            if c == "\\" and self.i + 1 < self.n:
                self.i += 2
                continue
            if c == "{":
                depth += 1
            elif c == "}":
                depth -= 1
                if depth == 0:
                    raw = self.s[start:self.i]
                    self.i += 1
                    return raw
            self.i += 1
        raise self.error("Missing '}'")

    # ---- grammar -----------------------------------------------------------
    def parse(self) -> List[etree._Element]:
        out = self.parse_seq(stops=())
        self.skip_ws()
        if self.i < self.n:
            raise self.error(f"Unexpected {self.s[self.i]!r}")
        return out

    def parse_seq(self, stops: Sequence[str] = ()) -> List[etree._Element]:
        out: List[etree._Element] = []
        while True:
            self.skip_ws()
            if self.i >= self.n:
                break
            c = self.s[self.i]
            if c in stops:
                break
            if c == "\\":
                name = self.peek_command()
                if name in ("right", "end"):
                    break
            if c == "&":            # stray alignment marker outside environments
                self.i += 1
                out.append(mr("\u2003", upright=True))
                continue
            if c == "\\" and self.peek_command() == "\\\\":
                self.i += 2
                out.append(mr(" ", upright=True))
                continue
            out.extend(self.parse_atom())
        return out

    def parse_arg(self) -> List[etree._Element]:
        self.skip_ws()
        if self.i >= self.n:
            raise self.error("Missing argument")
        if self.s[self.i] == "{":
            self.i += 1
            inner = self.parse_seq(stops=("}",))
            if self.i >= self.n or self.s[self.i] != "}":
                raise self.error("Missing '}'")
            self.i += 1
            return inner
        # A single token is also a valid argument: x^2, \sqrt x, \frac12, \frac ab
        if self.s[self.i].isdigit():
            ch = self.s[self.i]
            self.i += 1
            return [mr(ch)]
        return self.parse_atom(attach=False)

    def parse_atom(self, attach: bool = True) -> List[etree._Element]:
        self.skip_ws()
        if self.i >= self.n:
            raise self.error("Unexpected end of formula")
        c = self.s[self.i]

        if c == "{":
            self.i += 1
            inner = self.parse_seq(stops=("}",))
            if self.i >= self.n or self.s[self.i] != "}":
                raise self.error("Missing '}'")
            self.i += 1
            base = inner
        elif c == "(":
            self.i += 1
            inner = self.parse_seq(stops=(")",))
            if self.i >= self.n or self.s[self.i] != ")":
                raise self.error("Missing ')'")
            self.i += 1
            base = [delimiter("(", ")", inner)]
        elif c == "[":
            self.i += 1
            inner = self.parse_seq(stops=("]",))
            if self.i >= self.n or self.s[self.i] != "]":
                raise self.error("Missing ']'")
            self.i += 1
            base = [delimiter("[", "]", inner)]
        elif c == "|":
            self.i += 1
            inner = self.parse_seq(stops=("|",))
            if self.i < self.n and self.s[self.i] == "|":
                self.i += 1
                base = [delimiter("|", "|", inner)]
            else:
                # Unpaired bar: keep it as visible content rather than failing.
                base = [mr("|")] + inner
        elif c.isdigit():
            m = re.match(r"[0-9]+(?:\.[0-9]+)?", self.s[self.i:])
            txt = m.group(0)
            self.i += len(txt)
            base = [mr(txt)]
        elif c == "\\":
            base = self.parse_command()
        elif c in "^_":
            # Script with an empty base, e.g. {}^{14}C; rare but harmless.
            base = []
        else:
            self.i += 1
            if c == "-":
                c = "−"
            elif c == "*":
                c = "∗"
            elif c == "~":
                c = "\u00a0"
            base = [mr(c)]

        if attach:
            base = self.attach_scripts(base)
        return base

    def attach_scripts(self, base: List[etree._Element]) -> List[etree._Element]:
        sb: Optional[List[etree._Element]] = None
        sp: Optional[List[etree._Element]] = None
        primes = 0
        while True:
            save = self.i
            self.skip_ws()
            if self.i >= self.n:
                break
            c = self.s[self.i]
            if c == "_" and sb is None:
                self.i += 1
                sb = self.parse_arg()
            elif c == "^" and sp is None:
                self.i += 1
                sp = self.parse_arg()
            elif c == "'":
                self.i += 1
                primes += 1
            else:
                self.i = save
                break
        if primes:
            prime_txt = {1: "′", 2: "″", 3: "‴"}.get(primes, "′" * primes)
            sp = (sp or []) + [mr(prime_txt)]
        if sb is None and sp is None:
            return base
        if sb is not None and sp is not None:
            return [subsup(base, sb, sp)]
        if sb is not None:
            return [sub(base, sb)]
        return [sup(base, sp)]

    def parse_command(self) -> List[etree._Element]:
        start = self.i
        name = self.read_command()
        if name in GREEK:
            return [mr(GREEK[name])]
        if name in SPACES:
            return [mr(SPACES[name], upright=True)] if SPACES[name] else []
        if name in SYMBOLS:
            return [mr(SYMBOLS[name], upright=True)]
        if name in ("frac", "dfrac", "tfrac", "cfrac"):
            num = self.parse_arg()
            den = self.parse_arg()
            return [frac(num, den)]
        if name in ("binom", "dbinom", "tbinom"):
            top = self.parse_arg()
            bottom = self.parse_arg()
            return [delimiter("(", ")", [frac(top, bottom, bar=False)])]
        if name in ("Cnk", "Ccomb"):
            # Chinese textbook combination notation: upright C with lower n, upper k.
            n_total = self.parse_arg()
            k_chosen = self.parse_arg()
            return [subsup([mr("C", upright=True)], n_total, k_chosen)]
        if name in ("boxed", "fbox"):
            return [borderbox(self.parse_arg())]
        if name in ("overset", "stackrel"):
            upper = self.parse_arg()
            base = self.parse_arg()
            return [limupp(base, upper)]
        if name == "underset":
            lower = self.parse_arg()
            base = self.parse_arg()
            node = [limlow(base, lower)]
            # LaTeX idiom \underset{x\to a}{\lim} f(x): bind the following
            # operand through <m:func> so it keeps the correct math axis.
            if _math_text(base) in set(_LIMIT_DISPLAY.values()) | LIMIT_FUNCTIONS:
                operand = self.parse_operand()
                if operand:
                    return [func(node, operand)]
            return node
        if name == "substack":
            raw = self.read_raw_group()
            rows_raw = _split_top_level_rows(raw)
            rows = [Parser(part, style=self.style).parse() for part in rows_raw]
            if len(rows) == 1:
                return rows[0]
            return [eqarr(rows)]
        if name == "pmod":
            arg = self.parse_arg()
            return [mr("\u2003", upright=True),
                    delimiter("(", ")", [mr("mod", upright=True), mr("\u2009", upright=True)] + arg)]
        if name == "bmod":
            return [mr("\u2005", upright=True), mr("mod", upright=True), mr("\u2005", upright=True)]
        if name == "not":
            self.skip_ws()
            if self.i >= self.n:
                raise self.error("\\not must precede a relation")
            if self.s[self.i] == "\\":
                nm = self.read_command()
                sym = GREEK.get(nm, SYMBOLS.get(nm, ""))
                if not sym:
                    raise self.error(f"\\not\\{nm} is not supported")
            else:
                sym = self.s[self.i]
                self.i += 1
            not_map = {"=": "≠", "<": "≮", ">": "≯", "~": "≁", "∈": "∉", "∋": "∌",
                       "⊂": "⊄", "⊆": "⊈", "⊃": "⊅", "⊇": "⊉", "≡": "≢", "∼": "≁",
                       "≈": "≉", "≅": "≇", "∃": "∄", "∣": "∤", "∥": "∦", "≤": "≰", "≥": "≱"}
            return [mr(not_map.get(sym, sym + "\u0338"), upright=True)]
        if name == "sqrt":
            self.skip_ws()
            deg = None
            if self.i < self.n and self.s[self.i] == "[":
                self.i += 1
                deg = self.parse_seq(stops=("]",))
                if self.i >= self.n or self.s[self.i] != "]":
                    raise self.error("Missing ']' in \\sqrt[degree]")
                self.i += 1
            body = self.parse_arg()
            return [rad(body, deg)]
        if name in ("bar", "overline"):
            return [bar(self.parse_arg(), "top")]
        if name == "underline":
            return [bar(self.parse_arg(), "bot")]
        if name in ("hat", "widehat"):
            return [accent(self.parse_arg(), "\u0302")]
        if name in ("tilde", "widetilde"):
            return [accent(self.parse_arg(), "\u0303")]
        if name == "breve":
            return [accent(self.parse_arg(), "\u0306")]
        if name == "mathring":
            return [accent(self.parse_arg(), "\u030a")]
        if name == "dot":
            return [accent(self.parse_arg(), "\u02d9")]
        if name == "ddot":
            return [accent(self.parse_arg(), "\u00a8")]
        if name == "dddot":
            return [accent(self.parse_arg(), "\u20db")]
        if name in ("vec", "overrightarrow"):
            return [accent(self.parse_arg(), "\u20d7")]
        if name == "overleftarrow":
            return [accent(self.parse_arg(), "\u20d6")]
        if name == "overleftrightarrow":
            return [accent(self.parse_arg(), "\u20e1")]
        if name in ("underbrace", "overbrace"):
            body = self.parse_arg()
            is_over = name == "overbrace"
            node = groupchr(body, "top" if is_over else "bot")
            save = self.i
            self.skip_ws()
            marker = "^" if is_over else "_"
            if self.i < self.n and self.s[self.i] == marker:
                self.i += 1
                label = self.parse_arg()
                return [limupp(node, label)] if is_over else [limlow(node, label)]
            self.i = save
            return [node]
        if name in ("xrightarrow", "xleftarrow"):
            self.skip_ws()
            below = None
            if self.i < self.n and self.s[self.i] == "[":
                self.i += 1
                below = self.parse_seq(stops=("]",))
                if self.i >= self.n or self.s[self.i] != "]":
                    raise self.error("Missing ']' in extensible arrow")
                self.i += 1
            above = self.parse_arg()
            arrow = [mr("→" if name == "xrightarrow" else "←", upright=True)]
            base = sub(arrow, below) if below is not None else arrow
            return [limupp(base, above)]
        if name == "operatorname":
            self.skip_ws()
            starred = self.i < self.n and self.s[self.i] == "*"
            if starred:
                self.i += 1
            txt = _clean_operator_name(self.read_raw_group())
            base = [mr(txt, upright=True)]
            if starred:
                save = self.i
                self.skip_ws()
                node = base
                if self.i < self.n and self.s[self.i] == "_":
                    self.i += 1
                    node = [limlow(base, self.parse_arg())]
                else:
                    self.i = save
                operand = self.parse_operand()
                if operand:
                    return [func(node, operand)]
                return node
            return base
        if name in ("mathrm", "mathsf", "mathtt", "mathbf", "mathit", "mathfrak"):
            txt = self.read_raw_group()
            if name == "mathit":
                return [mr(txt)]
            if name == "mathfrak":
                frak = {"A": "𝔄", "B": "𝔅", "C": "ℭ", "D": "𝔇", "E": "𝔈", "F": "𝔉",
                        "G": "𝔊", "H": "ℌ", "I": "ℑ", "J": "𝔍", "K": "𝔎", "L": "𝔏",
                        "M": "𝔐", "N": "𝔑", "O": "𝔒", "P": "𝔓", "Q": "𝔔", "R": "ℜ",
                        "S": "𝔖", "T": "𝔗", "U": "𝔘", "V": "𝔙", "W": "𝔚", "X": "𝔛",
                        "Y": "𝔜", "Z": "ℨ"}
                return [mr("".join(frak.get(ch, ch) for ch in txt))]
            return [mr(txt, upright=True)]
        if name == "mathbb":
            txt = self.read_raw_group()
            return [mr("".join(BLACKBOARD.get(ch, ch) for ch in txt), upright=True)]
        if name in ("text", "mbox", "textrm"):
            txt = self.read_raw_group()
            return [mr(txt, normal_text=True)]
        if name == "mathcal":
            txt = self.read_raw_group()
            script = {"A": "𝒜", "B": "ℬ", "C": "𝒞", "D": "𝒟", "E": "ℰ", "F": "ℱ",
                      "G": "𝒢", "H": "ℋ", "I": "ℐ", "J": "𝒥", "K": "𝒦", "L": "ℒ",
                      "M": "ℳ", "N": "𝒩", "O": "𝒪", "P": "𝒫", "Q": "𝒬", "R": "ℛ",
                      "S": "𝒮", "T": "𝒯", "U": "𝒰", "V": "𝒱", "W": "𝒲", "X": "𝒳",
                      "Y": "𝒴", "Z": "𝒵"}
            return [mr("".join(script.get(ch, ch) for ch in txt))]
        if name in NARY:
            return self.parse_nary(name)
        if name in LIMIT_FUNCTIONS:
            base = [mr(_LIMIT_DISPLAY.get(name, name), upright=True)]
            self.skip_ws()
            if self.peek_command() in ("limits", "nolimits"):
                self.read_command()
                self.skip_ws()
            node = base
            if self.i < self.n and self.s[self.i] == "_":
                self.i += 1
                cond = self.parse_arg()
                node = [limlow(base, cond)]
            operand = self.parse_operand()
            if operand:
                return [func(node, operand)]
            return node
        if name in ("mathop", "mathrel", "mathbin", "mathord", "mathopen", "mathclose",
                    "mathpunct", "mathinner", "ensuremath"):
            return self.parse_arg()
        if name in FUNCTIONS:
            return [mr(name, upright=True)]
        if name == "left":
            beg = self.read_delimiter()
            inner = self.parse_seq(stops=())
            self.skip_ws()
            if self.peek_command() != "right":
                raise self.error("\\left without matching \\right")
            self.read_command()
            end = self.read_delimiter()
            return [delimiter(beg, end, inner)]
        if name == "right":
            raise self.error("\\right without matching \\left")
        if name in ("displaystyle", "textstyle", "scriptstyle", "limits", "nolimits",
                    "big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr"):
            return []
        if name == "begin":
            env = self.read_raw_group()
            if env in ("array", "alignat", "alignat*", "alignedat"):
                self.skip_ws()
                if self.i < self.n and self.s[self.i] == "[":
                    end = self.s.find("]", self.i + 1)
                    if end < 0:
                        raise self.error("Missing ']' after environment position")
                    self.i = end + 1
                _colspec = self.read_raw_group()  # e.g. {rcl}; consumed, not typeset
                if env == "array":
                    return self.parse_environment("array")
                return self.parse_environment("aligned")
            return self.parse_environment(env)
        if name == "end":
            raise self.error("\\end without matching \\begin")
        raise self.error(f"Unsupported command \\{name}")

    def read_delimiter(self) -> str:
        self.skip_ws()
        if self.i >= self.n:
            raise self.error("Missing delimiter")
        if self.s[self.i] == "\\":
            name = self.read_command()
            if name == ".":
                return ""
            table = {"{": "{", "}": "}", "|": "‖", "langle": "⟨", "rangle": "⟩",
                     "lvert": "|", "rvert": "|", "vert": "|", "Vert": "‖",
                     "lVert": "‖", "rVert": "‖", "lfloor": "⌊", "rfloor": "⌋",
                     "lceil": "⌈", "rceil": "⌉", "backslash": "∖"}
            if name in table:
                return table[name]
            raise self.error(f"Unsupported delimiter \\{name}")
        c = self.s[self.i]
        if c == ".":
            self.i += 1
            return ""
        self.i += 1
        return c

    def parse_nary(self, name: str) -> List[etree._Element]:
        chr_, loc = NARY[name]
        low = high = None
        forced_loc = None
        while True:
            save = self.i
            self.skip_ws()
            if self.peek_command() in ("limits", "nolimits"):
                kw = self.read_command()
                forced_loc = "undOvr" if kw == "limits" else "subSup"
            elif self.i < self.n and self.s[self.i] == "_" and low is None:
                self.i += 1
                low = self.parse_arg()
            elif self.i < self.n and self.s[self.i] == "^" and high is None:
                self.i += 1
                high = self.parse_arg()
            else:
                self.i = save
                break
        body = self.parse_operand()
        # Integrals use side scripts in both inline and display math.
        # LibreOffice ignores naryPr/limLoc="subSup" and stacks limits above and
        # below for m:nary, which makes inline integrals huge and misaligned.
        # Build a real sSub/sSup/sSubSup on the integral glyph instead; the
        # following operand stays next to it as normal sibling elements.
        integrals = {"int", "iint", "iiint", "oint", "oiint", "oiiint"}
        if forced_loc == "undOvr":
            return [nary(chr_, low, high, body, "undOvr")]
        if forced_loc == "subSup" or name in integrals or self.style == "inline":
            base = mr(chr_)
            if low is not None and high is not None:
                op = subsup([base], low, high)
            elif low is not None:
                op = sub([base], low)
            elif high is not None:
                op = sup([base], high)
            else:
                op = base
            return [op] + body
        return [nary(chr_, low, high, body, forced_loc or loc)]

    def parse_operand(self) -> List[etree._Element]:
        """Collect the natural operand following a big operator up to a boundary."""
        out: List[etree._Element] = []
        while True:
            self.skip_ws()
            if self.i >= self.n:
                break
            c = self.s[self.i]
            if c == "\\":
                name = self.peek_command()
                if name in OPERAND_BOUNDARY_CMDS or name in ("right", "end"):
                    break
            elif c in OPERAND_BOUNDARY_CHARS:
                if not out and c == "-":
                    self.i += 1
                    out.append(mr("−"))
                    continue
                break
            if c == "|" and out:
                break
            out.extend(self.parse_atom())
        return out

    def parse_environment(self, name: str) -> List[etree._Element]:
        rows: List[List[List[etree._Element]]] = []
        row: List[List[etree._Element]] = []
        cell: List[etree._Element] = []

        def end_row():
            nonlocal row, cell
            row.append(cell)
            rows.append(row)
            row, cell = [], []

        while True:
            self.skip_ws()
            if self.i >= self.n:
                raise self.error(f"Environment {name!r} is missing \\end")
            c = self.s[self.i]
            if c == "\\":
                cmd = self.peek_command()
                if cmd == "end":
                    self.read_command()
                    end_name = self.read_raw_group()
                    if end_name != name:
                        raise self.error(f"Mismatched \\end{{{end_name}}} for {name}")
                    break
                if cmd == "\\\\":
                    self.read_command()
                    end_row()
                    continue
            if c == "&":
                self.i += 1
                row.append(cell)
                cell = []
                continue
            cell.extend(self.parse_atom())
        if cell or row:
            end_row()
        # Drop a completely empty trailing row (e.g. "... \\ \end{cases}")
        while rows and len(rows[-1]) == 1 and not rows[-1][0]:
            rows.pop()

        if name in ("matrix", "pmatrix", "bmatrix", "Bmatrix", "vmatrix", "Vmatrix",
                    "smallmatrix", "array"):
            m = matrix(rows)
            wraps = {"pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"),
                     "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖")}
            if name in wraps:
                return [delimiter(wraps[name][0], wraps[name][1], [m])]
            return [m]
        if name in ("cases", "dcases", "rcases", "drcases", "aligned", "align", "align*",
                    "split", "gathered", "gather", "gather*", "multline", "multline*",
                    "eqnarray", "eqnarray*"):
            arr_rows: List[List[etree._Element]] = []
            for r in rows:
                merged: List[etree._Element] = []
                for ci, part in enumerate(r):
                    if ci:
                        merged.append(mr("\u2003", upright=True))
                    merged.extend(part)
                arr_rows.append(merged)
            arr = eqarr(arr_rows)
            if name in ("cases", "dcases"):
                return [delimiter("{", "", [arr])]
            if name in ("rcases", "drcases"):
                return [delimiter("", "}", [arr])]
            return [arr]
        raise self.error(f"Unsupported environment {name!r}")


def _split_top_level_rows(raw: str) -> List[str]:
    """Split a raw braced argument on top-level \\\\ row separators."""
    rows: List[str] = []
    cur: List[str] = []
    depth = 0
    i = 0
    while i < len(raw):
        c = raw[i]
        if c == "\\":
            if i + 1 < len(raw) and raw[i + 1] == "\\" and depth == 0:
                rows.append("".join(cur))
                cur = []
                i += 2
                continue
            cur.append(c)
            if i + 1 < len(raw):
                nxt = raw[i + 1]
                if nxt.isalpha():
                    j = i + 1
                    while j < len(raw) and raw[j].isalpha():
                        cur.append(raw[j])
                        j += 1
                    i = j
                    continue
                cur.append(nxt)
                i += 2
                continue
            i += 1
            continue
        if c == "{":
            depth += 1
        elif c == "}":
            depth -= 1
        cur.append(c)
        i += 1
    rows.append("".join(cur))
    return rows


# --------------------------------------------------------------------------
# Public API
# --------------------------------------------------------------------------

def to_omml(src: str, style: str = "display") -> etree._Element:
    """Parse lightweight LaTeX-like source and return an <m:oMath> element.

    style="inline" puts sum/product/integral limits at the side so mixed text
    keeps a normal line height; style="display" stacks sum/product limits.
    """
    return omath(_complete_dangling_relations(Parser(src, style=style).parse()))


def to_omml_para(src: str, jc: str = "center") -> etree._Element:
    """Return a display-equation <m:oMathPara> element."""
    return omath_para(src, jc=jc)


def add_math(paragraph, src: str, display: bool = False):
    """Append a native formula to an existing python-docx paragraph."""
    if display:
        paragraph._p.append(to_omml_para(src))
    else:
        paragraph._p.append(to_omml(src, style="inline"))
    return paragraph


def add_display_math(doc, src: str, space_before: float = None, space_after: float = None):
    """Add a new centred display-equation paragraph to a python-docx Document."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if space_before is not None:
        p.paragraph_format.space_before = Pt(space_before)
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    p._p.append(to_omml_para(src))
    return p


_RICH_RE = re.compile(r"(?<!\\)\$([^$]+?)(?<!\\)\$", re.S)


def iter_rich_parts(text: str):
    """Yield ('text', str) and ('math', latex_src) pieces from mixed inline text."""
    pos = 0
    for match in _RICH_RE.finditer(text):
        if match.start() > pos:
            yield "text", text[pos:match.start()]
        yield "math", match.group(1)
        pos = match.end()
    if pos < len(text):
        yield "text", text[pos:]


def add_rich_text(paragraph, text: str):
    """Append mixed text with inline `$...$` formulas to a python-docx paragraph.

    Ordinary text becomes normal runs (so the caller may still format them
    afterwards); each `$...$` becomes an inline native OMML equation.
    """
    for kind, value in iter_rich_parts(text):
        if kind == "text":
            if value:
                paragraph.add_run(value.replace("\\$", "$"))
        else:
            paragraph._p.append(to_omml(value, style="inline"))
    return paragraph


__all__ = [
    "FormulaSyntaxError", "Parser", "mr", "frac", "sub", "sup", "subsup", "rad",
    "limlow", "limupp", "func", "borderbox", "groupchr", "nary", "delimiter", "bar", "accent", "eqarr", "matrix", "omath",
    "omath_para", "to_omml", "to_omml_para", "add_math", "add_display_math",
    "add_rich_text", "iter_rich_parts", "M_NS",
]
