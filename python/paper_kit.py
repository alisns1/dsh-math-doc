# -*- coding: utf-8 -*-
"""paper_kit.py — math-paper layout layer on top of omml_kit + python-docx.

Built for native, editable Word math (OMML) and vector/searchable PDF export
through DSH's bundled LibreOffice. Intended to be run with the bundled Python.

Main features
-------------
* Chinese-style math paper front matter: title, authors, affiliation, abstract, keywords.
* Rich paragraphs mixing Chinese/English text with inline `$...$` OMML formulas.
* Numbered equations with labels and in-text references `{{eq:label}}`.
* `aligned` derivations rendered in a borderless layout table so `=` columns
  really align (each cell still contains a native OMML formula).
* Block `boxed=True` equations rendered with paragraph borders (visible in PDF).
* Theorem-like environments (定理/定义/引理/推论/命题/例/注) with counters and labels.
* Proof paragraphs ending with □.
* Figures with auto-numbered captions; simple tables; references; page footer.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Union

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from omml_kit import (
    FormulaSyntaxError,
    _split_top_level_rows,
    add_display_math,
    iter_rich_parts,
    to_omml,
)


class PaperKitError(ValueError):
    pass


# ---------------------------------------------------------------------------
# fonts / colours
# ---------------------------------------------------------------------------
INK = RGBColor(0x1A, 0x1A, 0x1A)
BODY = RGBColor(0x26, 0x26, 0x26)
PINE = RGBColor(0x1F, 0x3D, 0x3A)
ACCENT = RGBColor(0x8B, 0x4E, 0x2F)
MUTED = RGBColor(0x5F, 0x67, 0x68)
GOLD = RGBColor(0xA8, 0x7A, 0x48)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

HEI = ("Microsoft YaHei", "Microsoft YaHei")
SONG = ("Georgia", "SimSun")
KAI = ("KaiTi", "KaiTi")

THM_NAMES = {
    "theorem": "定理", "definition": "定义", "lemma": "引理", "corollary": "推论",
    "proposition": "命题", "example": "例", "remark": "注", "axiom": "公理",
    "定理": "定理", "定义": "定义", "引理": "引理", "推论": "推论",
    "命题": "命题", "例": "例", "注": "注", "公理": "公理",
}


def _font_run(run, fonts, size, color=INK, bold=False, italic=False, superscript=False):
    ascii_name, east_name = fonts
    run.font.name = ascii_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    if superscript:
        run.font.superscript = True
    rfonts = run._element.get_or_add_rPr().rFonts
    rfonts.set(qn("w:ascii"), ascii_name)
    rfonts.set(qn("w:hAnsi"), ascii_name)
    rfonts.set(qn("w:eastAsia"), east_name)
    rfonts.set(qn("w:cs"), ascii_name)


def _add_field(paragraph, instr: str, placeholder: str, fonts=SONG, size=9, color=MUTED):
    """Append a simple Word field (PAGE / NUMPAGES) to paragraph."""
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for attr, value in (("w:ascii", fonts[0]), ("w:hAnsi", fonts[0]), ("w:eastAsia", fonts[1]), ("w:cs", fonts[0])):
        rfonts.set(qn(attr), value)
    rpr.append(rfonts)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), str(color))
    rpr.append(col)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(size * 2))); rpr.append(sz)
    szcs = OxmlElement("w:szCs"); szcs.set(qn("w:val"), str(int(size * 2))); rpr.append(szcs)
    r.append(rpr)
    t = OxmlElement("w:t"); t.text = placeholder; r.append(t)
    fld.append(r)
    paragraph._p.append(fld)


def _set_cell_border(cell, **edges):
    tcpr = cell._tc.get_or_add_tcPr()
    borders = tcpr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcpr.append(borders)
    for edge, attrs in edges.items():
        tag = "w:" + edge
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        for key, value in attrs.items():
            element.set(qn("w:" + key), str(value))


def _set_cell_shading(cell, fill: str):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def _no_split(row):
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))


def _paragraph_border(paragraph, color="1F3D3A", sz="8", space="10"):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement("w:" + edge)
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), str(space))
        e.set(qn("w:color"), color)
        pbdr.append(e)
    # pBdr must precede spacing/ind/jc etc. inside pPr
    ppr.insert(0, pbdr)


def _bottom_rule(paragraph, color="B9C8C2", sz="6", space="4"):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    ppr.insert(0, pbdr)


def _unwrap_command(src: str, command: str) -> Optional[str]:
    """If src is exactly \\command{...}, return the balanced inner text."""
    s = src.strip()
    prefix = "\\" + command + "{"
    if not s.startswith(prefix) or not s.endswith("}"):
        return None
    start = len(prefix)
    depth = 1
    i = start
    while i < len(s):
        ch = s[i]
        if ch == "\\" and i + 1 < len(s):
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return s[start:i] if i == len(s) - 1 else None
        i += 1
    return None


def _split_top_level_amp(row: str) -> List[str]:
    parts, cur = [], []
    depth = 0
    i = 0
    while i < len(row):
        ch = row[i]
        if ch == "\\":
            if i + 1 < len(row) and row[i + 1] == "&":
                cur.append("\\&"); i += 2; continue
            cur.append(ch); i += 1
            if i < len(row) and row[i].isalpha():
                while i < len(row) and row[i].isalpha():
                    cur.append(row[i]); i += 1
            elif i < len(row):
                cur.append(row[i]); i += 1
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
        if ch == "&" and depth == 0:
            parts.append("".join(cur).strip())
            cur = []
        else:
            cur.append(ch)
        i += 1
    parts.append("".join(cur).strip())
    return parts


_REL_RE = re.compile(
    r"^\s*(=|\\leq?\b|\\geq?\b|\\neq?\b|\\equiv\b|\\approx\b|\\sim\b|\\simeq\b|"
    r"\\propto\b|\\to\b|\\rightarrow\b|\\longrightarrow\b|\\Rightarrow\b|"
    r"\\Leftrightarrow\b|\\iff\b|\\implies\b|\\subset\b|\\subseteq\b|\\in\b|"
    r"\\lt\b|\\gt\b|<|>)\s*"
)


class MathPaper:
    _REF_OPEN = "\ue000"
    _REF_CLOSE = "\ue001"

    def __init__(self, title: Optional[str] = None, authors: Optional[Union[str, Sequence[str]]] = None,
                 affiliation: Optional[str] = None, abstract: Optional[str] = None,
                 keywords: Optional[Union[str, Sequence[str]]] = None, *, run_footer: bool = True):
        self.doc = Document()
        self.labels = {}
        self._counters = {"equation": 0, "figure": 0, "table": 0}
        self._theorem_counters = {}
        self._configure(run_footer)
        if title is not None:
            self._front_matter(title, authors, affiliation, abstract, keywords)

    # ------------------------------------------------------------------ setup
    def _configure(self, run_footer: bool = True):
        sec = self.doc.sections[0]
        sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.5)
        sec.left_margin = sec.right_margin = Cm(2.5)
        sec.header_distance = sec.footer_distance = Cm(1.3)
        normal = self.doc.styles["Normal"]
        normal.font.name = "Georgia"
        normal.font.size = Pt(12)
        normal.font.color.rgb = BODY
        nr = normal.element.get_or_add_rPr().rFonts
        for attr, value in (("w:ascii", "Georgia"), ("w:hAnsi", "Georgia"), ("w:eastAsia", "SimSun"), ("w:cs", "Georgia")):
            nr.set(qn(attr), value)
        normal.paragraph_format.line_spacing = 1.6
        normal.paragraph_format.space_before = Pt(0)
        normal.paragraph_format.space_after = Pt(6)
        if run_footer:
            self._make_footer(sec)

    def _make_footer(self, sec):
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(0)
        fp.paragraph_format.space_after = Pt(0)
        _font_run(fp.add_run("— "), SONG, 9, GOLD)
        _add_field(fp, " PAGE ", "1", SONG, 9, GOLD)
        _font_run(fp.add_run(" —"), SONG, 9, GOLD)

    def _front_matter(self, title, authors, affiliation, abstract, keywords):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(8)
        p.paragraph_format.line_spacing = 1.3
        p.paragraph_format.keep_with_next = True
        _font_run(p.add_run(title), HEI, 21, PINE, bold=True)

        if authors:
            if isinstance(authors, str):
                authors = [authors]
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            _font_run(p.add_run("　".join(authors)), KAI, 12.5, INK)
        if affiliation:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(12)
            p.paragraph_format.keep_with_next = True
            _font_run(p.add_run(affiliation), SONG, 10, MUTED)

        if abstract:
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Cm(0.6); pf.right_indent = Cm(0.6)
            pf.space_before = Pt(4); pf.space_after = Pt(6)
            pf.line_spacing = 1.45
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            _font_run(p.add_run("摘　要："), HEI, 10.5, PINE, bold=True)
            self._fill(p, abstract, (SONG[0], SONG[1]), 10.5, BODY)
        if keywords:
            if not isinstance(keywords, str):
                keywords = "；".join(keywords)
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Cm(0.6); pf.right_indent = Cm(0.6)
            pf.space_before = Pt(0); pf.space_after = Pt(12)
            pf.line_spacing = 1.45
            _font_run(p.add_run("关键词："), HEI, 10.5, PINE, bold=True)
            _font_run(p.add_run(keywords), SONG, 10.5, BODY)
            _bottom_rule(p, color="C4D1CB", sz="6", space="8")

    # ------------------------------------------------------------- rich text
    def _resolve_refs(self, text: str) -> str:
        def repl(match):
            key = f"{match.group(1)}:{match.group(2)}"
            if key in self.labels:
                return self.labels[key]
            # forward reference: keep a private placeholder, resolve at save()
            return self._REF_OPEN + key + self._REF_CLOSE
        return re.sub(r"\{\{(eq|thm|fig|tab|sec):([A-Za-z0-9_\-]+)\}\}", repl, text)

    def _finalize_refs(self):
        pattern = re.compile(re.escape(self._REF_OPEN) + r"([^" + self._REF_CLOSE + r"]+)" + re.escape(self._REF_CLOSE))
        missing = set()

        def repl(match):
            key = match.group(1)
            if key not in self.labels:
                missing.add(key)
                return match.group(0)
            return self.labels[key]

        for t in self.doc.element.body.iter(qn("w:t")):
            if t.text and self._REF_OPEN in t.text:
                t.text = pattern.sub(repl, t.text)
        if missing:
            raise PaperKitError("未定义的交叉引用：" + ", ".join(sorted(missing)))

    def _fill(self, paragraph, text: str, fonts=SONG, size=12, color=BODY, bold=False, italic=False):
        text = self._resolve_refs(text)
        for kind, value in iter_rich_parts(text):
            if kind == "text":
                if value:
                    _font_run(paragraph.add_run(value.replace("\\$", "$")), fonts, size, color, bold=bold, italic=italic)
            else:
                paragraph._p.append(to_omml(value, style="inline"))
        return paragraph

    # ------------------------------------------------------------- paragraphs
    def paragraph(self, text: str, *, indent: float = 24.0, size: float = 12.0, align=WD_ALIGN_PARAGRAPH.LEFT,
                  space_before: float = 0.0, space_after: float = 6.0, line: float = 1.6, color=BODY,
                  fonts=SONG, keep_with_next: bool = False):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = align
        pf.first_line_indent = Pt(indent)
        pf.space_before = Pt(space_before)
        pf.space_after = Pt(space_after)
        pf.line_spacing = line
        pf.keep_with_next = keep_with_next
        return self._fill(p, text, fonts, size, color)

    def heading(self, text: str, level: int = 1, label: Optional[str] = None):
        style = "Heading 1" if level == 1 else "Heading 2"
        p = self.doc.add_paragraph(style=style)
        pf = p.paragraph_format
        pf.first_line_indent = Pt(0)
        pf.keep_with_next = True
        pf.keep_together = True
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if level == 1:
            pf.space_before = Pt(16); pf.space_after = Pt(7); size, color = 15, PINE
        else:
            pf.space_before = Pt(10); pf.space_after = Pt(4); size, color = 12.5, PINE
        pf.line_spacing = 1.25
        _font_run(p.add_run(self._resolve_refs(text)), HEI, size, color, bold=True)
        if label:
            self.labels[f"sec:{label}"] = text
        return p

    # -------------------------------------------------------------- equations
    @staticmethod
    def _cell_paragraph(cell, alignment):
        p = cell.paragraphs[0]
        pf = p.paragraph_format
        pf.alignment = alignment
        pf.first_line_indent = Pt(0)
        pf.left_indent = pf.right_indent = Pt(0)
        pf.space_before = Pt(1.5)
        pf.space_after = Pt(1.5)
        pf.line_spacing = 1.15
        return p

    def _layout_widths(self, table, widths_cm):
        table.autofit = False
        for col, width in zip(table.columns, widths_cm):
            col.width = Cm(width)
            for cell in col.cells:
                cell.width = Cm(width)

    def _numbered_from_table(self, rows: int, ncols: int, widths, number_text: Optional[str]):
        t = self.doc.add_table(rows=rows, cols=ncols)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        self._layout_widths(t, widths)
        for r in t.rows:
            _no_split(r)
            for c in r.cells:
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        return t

    def _pdf_number(self, n: int) -> str:
        return f"({n})"

    def equation(self, src: str, *, label: Optional[str] = None, numbered: bool = True,
                 boxed: bool = False, keep_with_next: bool = False, space_after: float = 7.0):
        """Add an equation.

        Supported block forms:
        * ordinary formula, optionally auto-numbered on the right;
        * ``\\begin{aligned}...\\end{aligned}`` (one top-level & per row) rendered
          as a borderless three-column layout: right-aligned LHS, centred relation,
          left-aligned RHS, plus an optional merged number column;
        * ``boxed=True`` (or a whole-formula ``\\boxed{...}``) rendered with a
          paragraph border so the frame survives LibreOffice PDF export.
        """
        tag = None
        m = re.search(r"\\tag\*?\{([^{}]*)\}\s*$", src)
        if m:
            tag = m.group(1).strip()
            src = src[:m.start()].rstrip()
        if _unwrap_command(src, "boxed") is not None:
            boxed = True
        if boxed:
            inner = _unwrap_command(src, "boxed")
            if inner is None:
                # generic \boxed{...} not covering the whole equation: keep native structure
                inner = src
            if numbered:
                raise PaperKitError("boxed 公式请用 numbered=False；论文里编号与边框分开更稳妥")
            p = self.doc.add_paragraph()
            _paragraph_border(p, color="1F3D3A", sz="8", space="10")
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Pt(0)
            pf.left_indent = Cm(2.3); pf.right_indent = Cm(2.3)
            pf.space_before = Pt(6); pf.space_after = Pt(space_after)
            pf.line_spacing = 1.25
            pf.keep_together = True
            p._p.append(to_omml(inner))
            return None

        # --- aligned / align / split -> real layout alignment -----------------
        am = re.match(r"^\s*\\begin\{(aligned|align\*?|split)\}(.*)\\end\{\1\}\s*$", src, re.S)
        if am:
            body = am.group(2)
            raw_rows = [r for r in _split_top_level_rows(body) if r.strip()]
            parsed = []
            for raw in raw_rows:
                parts = _split_top_level_amp(raw)
                if len(parts) == 1:
                    left, right = "", parts[0]
                elif len(parts) == 2:
                    left, right = parts
                else:
                    # keep the first alignment point; fold any further points into RHS with spacing
                    left, right = parts[0], "\\quad ".join(parts[1:])
                rm = _REL_RE.match(right)
                if rm:
                    rel, rhs = rm.group(1), right[rm.end():].strip()
                else:
                    rel, rhs = "", right
                parsed.append((left, rel, rhs))
            nrows = len(parsed)
            if numbered:
                self._counters["equation"] += 1
                num = tag or str(self._counters["equation"])
                number_text = self._pdf_number(int(num)) if num.isdigit() else f"({num})"
                # Two-column layout: LHS right-aligned, RHS left-aligned.  The
                # relation (=, <=, …) starts the RHS cell, so all relation
                # symbols share the same x-position and therefore truly align.
                widths = [5.8, 8.75, 1.35]
                ncols = 3
                t = self._numbered_from_table(nrows, ncols, widths, number_text)
                numcell = t.cell(0, 2)
                if nrows > 1:
                    numcell = numcell.merge(t.cell(nrows - 1, 2))
                pnum = self._cell_paragraph(numcell, WD_ALIGN_PARAGRAPH.RIGHT)
                _font_run(pnum.add_run(number_text), SONG, 10.5, INK)
                if label:
                    self.labels[f"eq:{label}"] = number_text
            else:
                widths = [6.1, 9.8]
                ncols = 2
                t = self._numbered_from_table(nrows, ncols, widths, None)
                number_text = ""
            for ri, (left, rel, rhs) in enumerate(parsed):
                p0 = self._cell_paragraph(t.cell(ri, 0), WD_ALIGN_PARAGRAPH.RIGHT)
                p1 = self._cell_paragraph(t.cell(ri, 1), WD_ALIGN_PARAGRAPH.LEFT)
                if left:
                    p0._p.append(to_omml(left))
                # LibreOffice imports a leading relation such as "=" as an
                # error token when it is the first item of an m:oMath (red
                # italic placeholder).  A zero-width operand first makes the
                # relation a valid binary operator without visible width.
                right_src = ("\u200b" + rel + " " if rel else "") + rhs
                if right_src.strip():
                    p1._p.append(to_omml(right_src))
                for c in range(2):
                    if ri < nrows - 1 or keep_with_next:
                        t.cell(ri, c).paragraphs[0].paragraph_format.keep_with_next = True
            return number_text

        # --- ordinary equation -------------------------------------------------
        if numbered:
            self._counters["equation"] += 1
            num = tag or str(self._counters["equation"])
            number_text = self._pdf_number(int(num)) if num.isdigit() else f"({num})"
            t = self._numbered_from_table(1, 3, [1.25, 13.35, 1.3], number_text)
            self._cell_paragraph(t.cell(0, 0), WD_ALIGN_PARAGRAPH.LEFT)
            p = self._cell_paragraph(t.cell(0, 1), WD_ALIGN_PARAGRAPH.CENTER)
            p._p.append(to_omml(src))
            pn = self._cell_paragraph(t.cell(0, 2), WD_ALIGN_PARAGRAPH.RIGHT)
            _font_run(pn.add_run(number_text), SONG, 10.5, INK)
            if keep_with_next:
                for c in range(3):
                    t.cell(0, c).paragraphs[0].paragraph_format.keep_with_next = True
            if label:
                self.labels[f"eq:{label}"] = number_text
            return number_text
        p = add_display_math(self.doc, src, space_before=2.0, space_after=space_after)
        p.paragraph_format.keep_together = True
        p.paragraph_format.keep_with_next = keep_with_next
        p.paragraph_format.line_spacing = 1.25
        return ""

    def eqref(self, label: str) -> str:
        return self.labels[f"eq:{label}"]

    # ------------------------------------------------------ theorem environments
    def theorem(self, kind: str, text: str, *, label: Optional[str] = None, title: Optional[str] = None):
        """Add a theorem-like paragraph. kind: theorem/definition/lemma/corollary/..."""
        if kind not in THM_NAMES:
            raise PaperKitError(f"未知定理环境：{kind}")
        display_name = THM_NAMES[kind]
        key = display_name
        self._theorem_counters[key] = self._theorem_counters.get(key, 0) + 1
        num = self._theorem_counters[key]
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = Pt(24)
        pf.space_before = Pt(7); pf.space_after = Pt(5)
        pf.line_spacing = 1.6
        pf.keep_together = True
        _font_run(p.add_run(f"{display_name} {num}"), HEI, 12, PINE, bold=True)
        if title:
            _font_run(p.add_run(f"（{title}）"), HEI, 12, PINE, bold=True)
        _font_run(p.add_run("　"), SONG, 12, BODY)
        self._fill(p, text, SONG, 12, BODY)
        if label:
            self.labels[f"thm:{label}"] = f"{display_name} {num}"
        return f"{display_name} {num}"

    def proof(self, paragraphs: Union[str, Sequence[str]], *, qed: bool = True, title: str = "证明"):
        if isinstance(paragraphs, str):
            paragraphs = [paragraphs]
        last = None
        for i, text in enumerate(paragraphs):
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.first_line_indent = Pt(24)
            pf.space_before = Pt(4 if i == 0 else 0)
            pf.space_after = Pt(5)
            pf.line_spacing = 1.6
            if i == 0:
                _font_run(p.add_run(title), HEI, 12, PINE, bold=True)
                _font_run(p.add_run("　"), SONG, 12, BODY)
            self._fill(p, text, SONG, 12, BODY)
            last = p
        if qed and last is not None:
            _font_run(last.add_run("　　□"), SONG, 12, INK)
        return last

    # ------------------------------------------------------------- figures/tables
    def figure(self, image_path: Union[str, Path], caption: str, *, label: Optional[str] = None,
               width_cm: float = 12.5, numbered: bool = True):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(8); pf.space_after = Pt(3)
        pf.keep_with_next = True
        pf.line_spacing = 1.0
        p.add_run().add_picture(str(image_path), width=Cm(width_cm))
        cp = self.doc.add_paragraph()
        cpf = cp.paragraph_format
        cpf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cpf.first_line_indent = Pt(0)
        cpf.space_before = Pt(0); cpf.space_after = Pt(10)
        cpf.line_spacing = 1.25
        if numbered:
            self._counters["figure"] += 1
            n = self._counters["figure"]
            _font_run(cp.add_run(f"图 {n}　"), SONG, 10.5, INK, bold=True)
            if label:
                self.labels[f"fig:{label}"] = f"图 {n}"
            self._fill(cp, caption, SONG, 10.5, BODY)
        else:
            self._fill(cp, caption, SONG, 10.5, BODY)
        return cp

    def table(self, rows: Sequence[Sequence[str]], *, header: bool = True, caption: Optional[str] = None,
              label: Optional[str] = None, widths_cm: Optional[Sequence[float]] = None,
              font_size: float = 10.5, first_col_left: bool = True):
        """Simple three-line academic table. Cells may contain inline $...$ formulas."""
        if caption:
            if label:
                self._counters["table"] += 1
                n = self._counters["table"]
                self.labels[f"tab:{label}"] = f"表 {n}"
                cap = f"表 {n}　{caption}"
            else:
                cap = caption
            cp = self.doc.add_paragraph()
            cpf = cp.paragraph_format
            cpf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cpf.first_line_indent = Pt(0)
            cpf.space_before = Pt(8); cpf.space_after = Pt(3)
            cpf.line_spacing = 1.25
            cpf.keep_with_next = True
            self._fill(cp, cap, SONG, 10.5, INK, bold=True)
        t = self.doc.add_table(rows=len(rows), cols=len(rows[0]))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        if widths_cm:
            self._layout_widths(t, widths_cm)
        for ri, row in enumerate(rows):
            _no_split(t.rows[ri])
            for ci, text in enumerate(row):
                cell = t.cell(ri, ci)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p = self._cell_paragraph(cell, WD_ALIGN_PARAGRAPH.LEFT if (ci == 0 and first_col_left) else WD_ALIGN_PARAGRAPH.CENTER)
                p.paragraph_format.space_before = Pt(3); p.paragraph_format.space_after = Pt(3)
                self._fill(p, text, SONG, font_size, INK, bold=(header and ri == 0))
                # three-line table borders: heavy top/bottom of header, thin bottom of table
                edges = {}
                if ri == 0:
                    edges["top"] = {"val": "single", "sz": 12, "space": 0, "color": "1A1A1A"}
                    edges["bottom"] = {"val": "single", "sz": 6, "space": 0, "color": "1A1A1A"}
                if ri == len(rows) - 1:
                    edges["bottom"] = {"val": "single", "sz": 12, "space": 0, "color": "1A1A1A"}
                if edges:
                    _set_cell_border(cell, **edges)
        # breathing space after table
        tail = self.doc.add_paragraph()
        tail.paragraph_format.space_before = Pt(0); tail.paragraph_format.space_after = Pt(0)
        tail.paragraph_format.line_spacing = 1.0
        r = tail.add_run(""); r.font.size = Pt(4)
        return t

    # ------------------------------------------------------------- back matter
    def references(self, items: Sequence[str], heading: str = "参考文献"):
        self.heading(heading, level=1)
        for i, ref in enumerate(items, 1):
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.left_indent = Pt(28); pf.first_line_indent = Pt(-28)
            pf.space_before = Pt(0); pf.space_after = Pt(3)
            pf.line_spacing = 1.35
            _font_run(p.add_run(f"[{i}]　"), SONG, 10.5, BODY)
            self._fill(p, ref, SONG, 10.5, BODY)

    def save(self, path: Union[str, Path]):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self._finalize_refs()
        self.doc.save(str(path))
        return path


__all__ = ["MathPaper", "PaperKitError"]
