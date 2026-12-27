# -*- coding: utf-8 -*-
"""JSON stdin/stdout bridge used by the DSH math-doc plugin (Windows).

Reads one UTF-8 JSON request from stdin, writes one UTF-8 JSON response to stdout.
Actions: paper | exam | check
"""
from __future__ import annotations

import json
import sys
import traceback
from pathlib import Path

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _need(mapping, key, where):
    if key not in mapping:
        raise ValueError(f"{where}: missing required field '{key}'")
    return mapping[key]


def _int_bool(value, default=False):
    return bool(value) if value is not None else default


def _align(value, WD_ALIGN_PARAGRAPH):
    if value is None or value == "left":
        return WD_ALIGN_PARAGRAPH.LEFT
    if value == "center":
        return WD_ALIGN_PARAGRAPH.CENTER
    if value == "right":
        return WD_ALIGN_PARAGRAPH.RIGHT
    if value in ("justify", "both"):
        return WD_ALIGN_PARAGRAPH.JUSTIFY
    raise ValueError(f"unknown alignment: {value!r}")


def _output_path(spec):
    raw = _need(spec, "output", "request")
    path = Path(str(raw)).expanduser().resolve()
    if path.suffix.lower() != ".docx":
        raise ValueError("output must end with .docx")
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def _stats(Path_, docx_cls, labels):
    doc = docx_cls(str(Path_))
    root = doc.element
    math_nodes = root.findall(".//{%s}oMath" % M_NS)
    tags = {}
    for el in math_nodes:
        for sub in el.iter():
            if isinstance(sub.tag, str) and sub.tag.startswith("{%s}" % M_NS):
                key = sub.tag.split("}")[1]
                tags[key] = tags.get(key, 0) + 1
    return {
        "docx": str(Path_),
        "bytes": Path_.stat().st_size,
        "omml_count": len(math_nodes),
        "omml_para_count": len(root.findall(".//{%s}oMathPara" % M_NS)),
        "tables": len(doc.tables),
        "paragraphs": len(doc.paragraphs),
        "formula_hashes": [tags.get(k, 0) for k in ("f", "nary", "rad", "sSup", "sSub", "m", "func", "groupChr")],
        "labels": labels,
    }


def build_paper(spec):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from paper_kit import MathPaper

    out = _output_path(spec)
    paper = MathPaper(
        title=spec.get("title"),
        authors=spec.get("authors"),
        affiliation=spec.get("affiliation"),
        abstract=spec.get("abstract"),
        keywords=spec.get("keywords"),
        run_footer=_int_bool(spec.get("footer"), True),
    )
    blocks = spec.get("blocks") or []
    if not isinstance(blocks, list):
        raise ValueError("blocks must be a list")
    for idx, block in enumerate(blocks, 1):
        where = f"blocks[{idx}]"
        try:
            if not isinstance(block, dict):
                raise ValueError("block must be an object")
            kind = str(_need(block, "type", where)).lower()
            if kind == "heading":
                paper.heading(str(_need(block, "text", where)), level=int(block.get("level", 1)), label=block.get("label"))
            elif kind == "paragraph":
                paper.paragraph(
                    str(_need(block, "text", where)),
                    indent=float(block.get("indent", 24.0)),
                    size=float(block.get("size", 12.0)),
                    align=_align(block.get("align"), WD_ALIGN_PARAGRAPH),
                    space_before=float(block.get("space_before", 0.0)),
                    space_after=float(block.get("space_after", 6.0)),
                    line=float(block.get("line", 1.6)),
                    keep_with_next=_int_bool(block.get("keep_with_next"), False),
                )
            elif kind == "equation":
                paper.equation(
                    str(_need(block, "source", where)),
                    label=block.get("label"),
                    numbered=_int_bool(block.get("numbered"), True),
                    boxed=_int_bool(block.get("boxed"), False),
                    keep_with_next=_int_bool(block.get("keep_with_next"), False),
                    space_after=float(block.get("space_after", 7.0)),
                )
            elif kind == "theorem":
                paper.theorem(
                    str(block.get("kind", "theorem")),
                    str(_need(block, "text", where)),
                    label=block.get("label"),
                    title=block.get("title"),
                )
            elif kind == "proof":
                paras = block.get("paragraphs", block.get("text"))
                if paras is None:
                    raise ValueError("proof needs 'paragraphs' (list) or 'text'")
                paper.proof(paras, qed=_int_bool(block.get("qed"), True), title=str(block.get("title", "证明")))
            elif kind == "figure":
                image = Path(str(_need(block, "image", where))).expanduser().resolve()
                if not image.is_file():
                    raise FileNotFoundError(f"figure image not found: {image}")
                paper.figure(image, str(_need(block, "caption", where)), label=block.get("label"),
                             width_cm=float(block.get("width_cm", 12.5)), numbered=_int_bool(block.get("numbered"), True))
            elif kind == "table":
                rows = _need(block, "rows", where)
                if not rows or not isinstance(rows, list) or not isinstance(rows[0], list):
                    raise ValueError("table rows must be a non-empty 2-D list")
                paper.table(rows, header=_int_bool(block.get("header"), True), caption=block.get("caption"),
                            label=block.get("label"), widths_cm=block.get("widths_cm"),
                            font_size=float(block.get("font_size", 10.5)),
                            first_col_left=_int_bool(block.get("first_col_left"), True))
            elif kind == "references":
                paper.references(list(_need(block, "items", where)), heading=str(block.get("heading", "参考文献")))
            elif kind == "page_break":
                from docx.enum.text import WD_BREAK
                paper.doc.add_page_break()
            else:
                raise ValueError(f"unknown block type {kind!r}")
        except Exception as exc:
            raise ValueError(f"{where} ({block.get('type') if isinstance(block, dict) else '?'}): {exc}") from exc
    if spec.get("references"):
        paper.references(spec["references"])
    paper.save(out)
    return _stats(out, Document, paper.labels)


def build_exam(spec):
    from docx import Document
    from exam_kit import ExamPaper

    out = _output_path(spec)
    paper = ExamPaper(
        str(_need(spec, "title", "request")),
        subtitle=spec.get("subtitle"),
        info=spec.get("info"),
    )
    sections = spec.get("sections") or []
    if not isinstance(sections, list):
        raise ValueError("sections must be a list")
    qcount = 0
    for si, section in enumerate(sections, 1):
        where_s = f"sections[{si}]"
        if not isinstance(section, dict):
            raise ValueError(f"{where_s}: section must be an object")
        paper.section(str(_need(section, "title", where_s)))
        questions = section.get("questions") or []
        if not isinstance(questions, list):
            raise ValueError(f"{where_s}.questions must be a list")
        for qi, q in enumerate(questions, 1):
            where_q = f"{where_s}.questions[{qi}]"
            try:
                if not isinstance(q, dict):
                    raise ValueError("question must be an object")
                kind = str(q.get("type", "question")).lower()
                stem = str(_need(q, "stem", where_q))
                score = q.get("score")
                if score is not None:
                    score = float(score)
                after = float(q.get("after", 3.0 if kind not in ("choice",) else 1.5))
                paper.question(stem, score=score, after=after, keep_together=_int_bool(q.get("keep_together"), True))
                qcount += 1
                if kind == "choice" or q.get("options"):
                    options = q.get("options") or []
                    if not options:
                        raise ValueError("choice question needs options")
                    paper.choices([str(x) for x in options], cols=int(q.get("cols", 4)),
                                  first_indent_pt=float(q.get("first_indent_pt", 18.0)),
                                  font_size=float(q.get("font_size", 11.5)), gap_lines=int(q.get("gap_lines", 0)))
                if kind in ("solution", "essay", "calculation") or q.get("answer_lines"):
                    lines = int(q.get("answer_lines", 5))
                    if lines > 0:
                        paper.answer_space(lines=lines, label=str(q.get("label", "解：")))
            except Exception as exc:
                raise ValueError(f"{where_q}: {exc}") from exc
    paper.save(out)
    return _stats(out, Document, paper.labels)


def check_formulas(spec):
    from docx import Document
    from docx.shared import Pt
    import omml_kit
    from omml_kit import Parser, _complete_dangling_relations, _split_top_level_rows

    sources = spec.get("formulas")
    if sources is None:
        sources = [spec.get("source", "")]
    if isinstance(sources, str):
        sources = [sources]
    results = []
    for i, src in enumerate(sources, 1):
        try:
            children = _complete_dangling_relations(Parser(str(src)).parse())
            node = omml_kit.omath(children)
            xml = omml_kit.etree.tostring(node, encoding="unicode")
            results.append({"ok": True, "source": src, "omml": xml})
        except Exception as exc:
            results.append({"ok": False, "source": src, "error": f"{type(exc).__name__}: {exc}"})
    return {"results": results, "all_ok": all(r["ok"] for r in results)}


def main():
    try:
        raw = sys.stdin.buffer.read().decode("utf-8")
        if not raw.strip():
            raise ValueError("empty request")
        spec = json.loads(raw)
        action = str(spec.get("action", "")).lower()
        if action == "paper":
            result = build_paper(spec)
        elif action == "exam":
            result = build_exam(spec)
        elif action == "check":
            result = check_formulas(spec)
        elif action == "ping":
            import docx, lxml
            result = {"python": sys.version.split()[0], "python_docx": getattr(docx, "__version__", "?"), "lxml": lxml.__version__}
        else:
            raise ValueError(f"unknown action {action!r}")
        payload = {"ok": True, **result}
        sys.stdout.buffer.write(json.dumps(payload, ensure_ascii=False).encode("utf-8"))
    except Exception as exc:
        payload = {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
        if "--debug" in sys.argv:
            payload["traceback"] = traceback.format_exc()
        sys.stdout.buffer.write(json.dumps(payload, ensure_ascii=False).encode("utf-8"))
        sys.exit(1)


if __name__ == "__main__":
    main()
