# -*- coding: utf-8 -*-
"""exam_kit.py — exam-paper layout layer (native OMML formulas) built on MathPaper."""
from __future__ import annotations

import math
from typing import Optional, Sequence, Union

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from paper_kit import (
    ACCENT, BODY, GOLD, HEI, INK, KAI, MathPaper, MUTED, PINE, SONG, _bottom_rule,
    _font_run, _no_split,
)


class ExamPaper(MathPaper):
    """A clean, print-oriented exam sheet with native editable formulas."""

    def __init__(self, title: str, subtitle: Optional[str] = None, info: Optional[str] = None):
        super().__init__(run_footer=True)
        self.question_no = 0
        self._exam_header(title, subtitle, info)

    def _exam_header(self, title, subtitle, info):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(14); pf.space_after = Pt(6); pf.line_spacing = 1.25
        pf.keep_with_next = True
        _font_run(p.add_run(title), HEI, 21, PINE, bold=True)
        if subtitle:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf = p.paragraph_format
            pf.space_before = Pt(0); pf.space_after = Pt(4); pf.line_spacing = 1.2
            pf.keep_with_next = True
            _font_run(p.add_run(subtitle), KAI, 12, MUTED)
        if info:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf = p.paragraph_format
            pf.space_before = Pt(0); pf.space_after = Pt(10); pf.line_spacing = 1.2
            _font_run(p.add_run(info), SONG, 10.5, INK)
            _bottom_rule(p, color="9FB8AE", sz="8", space="7")

    def section(self, title: str):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(12); pf.space_after = Pt(5)
        pf.line_spacing = 1.3
        pf.keep_with_next = True
        pf.keep_together = True
        _font_run(p.add_run(title), HEI, 13.5, ACCENT, bold=True)
        return p

    def question(self, stem: str, *, score: Optional[float] = None, after: float = 3.0, keep_together: bool = True):
        self.question_no += 1
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
        pf.space_before = Pt(4); pf.space_after = Pt(after)
        pf.line_spacing = 1.6
        pf.keep_together = keep_together
        _font_run(p.add_run(f"{self.question_no}．"), HEI, 12, PINE, bold=True)
        self._fill(p, stem, SONG, 12, BODY)
        if score is not None:
            _font_run(p.add_run(f"（{score:g} 分）"), SONG, 10.5, MUTED)
        return p

    def choices(self, options: Sequence[str], cols: int = 4, *, first_indent_pt: float = 18.0,
                font_size: float = 11.5, gap_lines: int = 0):
        """Lay options (A/B/C/D…) in a borderless grid, keeping inline math native."""
        if not options:
            return None
        n = len(options)
        rows = math.ceil(n / cols)
        t = self.doc.add_table(rows=rows, cols=cols)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        total_cm = 15.4
        colw = total_cm / cols
        for col in t.columns:
            col.width = Cm(colw)
            for c in col.cells:
                c.width = Cm(colw)
        for idx, opt in enumerate(options):
            r, c = divmod(idx, cols)
            cell = t.cell(r, c)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.first_line_indent = Pt(0)
            pf.left_indent = Pt(first_indent_pt)
            pf.right_indent = Pt(0)
            pf.space_before = Pt(1.5); pf.space_after = Pt(1.5)
            pf.line_spacing = 1.45
            letter = chr(ord("A") + idx)
            _font_run(p.add_run(letter + "．"), SONG[0:1] + ("SimSun",), font_size, INK)
            self._fill(p, opt, SONG, font_size, INK)
        for row in t.rows:
            _no_split(row)
        if gap_lines:
            for _ in range(gap_lines):
                self.doc.add_paragraph()
        return t

    def answer_space(self, lines: int = 5, label: str = "解："):
        """Ruled answer lines for calculation questions, kept together with the stem."""
        # keep the last paragraph (the question stem) with this answer block
        if self.doc.paragraphs:
            self.doc.paragraphs[-1].paragraph_format.keep_with_next = True
        for i in range(lines):
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.first_line_indent = Pt(0)
            pf.left_indent = Pt(0 if i == 0 else 24)
            pf.space_before = Pt(12 if i == 0 else 0)
            pf.space_after = Pt(0)
            pf.line_spacing = Pt(26)
            pf.keep_together = True
            pf.keep_with_next = i < lines - 1
            if i == 0 and label:
                _font_run(p.add_run(label), HEI, 11.5, PINE, bold=True)
            _bottom_rule(p, color="C5D2CD", sz="4", space="3")
            if i < lines - 1:
                # A borderless spacer stops adjacent ruled paragraphs from being
                # merged into a single border box by Word/LibreOffice importers.
                sp = self.doc.add_paragraph()
                spf = sp.paragraph_format
                spf.space_before = Pt(0); spf.space_after = Pt(0)
                spf.line_spacing = Pt(5)
                spf.keep_with_next = True
                r = sp.add_run("\u00a0")
                r.font.size = Pt(3)
        return None


__all__ = ["ExamPaper"]
