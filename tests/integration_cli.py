# -*- coding: utf-8 -*-
"""Integration test runnable with the DSH bundled Python (which may spawn helpers).

Exercises the same JSON bridge the Host plugin calls, then converts generated
DOCX files with DSH bundled Node + libreoffice-kit and renders PNG previews.
All content is synthetic; outputs go to tests/.tmp (not published).
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
CLI = ROOT / "python" / "mathdoc_cli.py"
TMP = HERE / ".tmp"
OUT = TMP / "integration"
if OUT.exists():
    shutil.rmtree(OUT)
OUT.mkdir(parents=True)


def call_cli(req):
    proc = subprocess.run([sys.executable, "-X", "utf8", str(CLI)], input=json.dumps(req, ensure_ascii=False).encode("utf-8"), capture_output=True, timeout=120)
    try:
        data = json.loads(proc.stdout.decode("utf-8"))
    except Exception:
        raise RuntimeError(f"CLI non-JSON: stdout={proc.stdout[:500]!r} stderr={proc.stderr[:500]!r}")
    return proc.returncode, data, proc.stderr.decode("utf-8", "replace")


def find_node():
    p = Path(sys.executable).resolve()
    for base in (p.parent.parent, p.parent.parent.parent):
        c = base / "node" / "bin" / "node.exe"
        if c.is_file():
            return c
    raise RuntimeError("bundled node.exe not found")


def find_lo_cli():
    raw = os.environ.get("DSH_INSTALL_DIR")
    candidates = []
    if raw:
        r = Path(raw.replace("app.asar", "app.asar.unpacked"))
        candidates += [r.parent / "libreoffice-kit" / "lib" / "cli.js", r / "node_modules" / "@deepseek-ai" / "libreoffice-kit" / "lib" / "cli.js"]
    res = Path(os.environ.get("LOCALAPPDATA", "")) / ".."
    candidates += [Path(os.environ.get("DSH_RESOURCES_PATH", "")) / "app.asar.unpacked" / "dsh" / "node_modules" / "@deepseek-ai" / "libreoffice-kit" / "lib" / "cli.js"]
    for c in candidates:
        if c.is_file():
            return c.resolve()
    raise RuntimeError("libreoffice-kit CLI not found")


NODE = find_node()
LO = find_lo_cli()


def convert_and_render(docx: Path, pdf: Path, _pages=None):
    if pdf.exists():
        pdf.unlink()
    r = subprocess.run([str(NODE), str(LO), "convert", "--input", str(docx), "--output", str(pdf)], capture_output=True, timeout=180)
    if r.returncode != 0 or not pdf.is_file():
        raise RuntimeError(f"convert failed: {r.stdout[-1000:]!r} {r.stderr[-1000:]!r}")
    info = json.loads(r.stdout.decode("utf-8").strip().splitlines()[-1])
    pages = ",".join(str(i) for i in range(1, int(info.get("pageCount") or 1) + 1))
    preview = OUT / (pdf.stem + "_preview")
    if preview.exists():
        shutil.rmtree(preview)
    rr = subprocess.run([str(NODE), str(LO), "render", "--input", str(pdf), "--output-dir", str(preview), "--pages", pages], capture_output=True, timeout=120)
    if rr.returncode != 0:
        raise RuntimeError(f"render failed: {rr.stdout[-1000:]!r} {rr.stderr[-1000:]!r}")
    return info, preview


def inspect_pdf(pdf: Path):
    b = pdf.read_bytes()
    fonts = sorted(set(re.findall(rb"/BaseFont\s*/([A-Za-z0-9+#\-_,]+)", b)))
    to_unicode = len(re.findall(rb"/ToUnicode\b", b))
    images = len(re.findall(rb"/Subtype\s*/Image\b", b))
    # text operators live inside Flate streams; check decompressed streams
    tj = 0
    for m in re.finditer(rb"stream\r?\n", b):
        end = b.find(b"endstream", m.end())
        if end < 0:
            continue
        raw = b[m.end():end].rstrip(b"\r\n")
        try:
            d = zlib.decompress(raw)
        except Exception:
            continue
        if b"BT" in d and (b"Tj" in d or b"TJ" in d):
            tj += len(re.findall(rb"Tj\b", d))
    xmp = re.search(rb"<xmp:Producer>([^<]+)<", b)
    return {"bytes": len(b), "fonts": len(fonts), "toUnicode": to_unicode, "images": images, "Tj": tj, "producer": xmp.group(1).decode("utf-8", "replace") if xmp else None}


# ---------------------------------------------------------------- ping/check
code, data, stderr = call_cli({"action": "ping"})
assert code == 0 and data["ok"] and data["python_docx"] == "1.2.0", data
assert "SyntaxWarning" not in stderr, stderr
print("ping OK:", data)

code, data, _ = call_cli({"action": "check", "formulas": [r"\frac{1-i}{\sqrt{3}+i}", r"\oint_C\frac{e^{2z}}{z^2}\,dz", r"\unknowncommand{x}"]})
assert data["results"][0]["ok"] and data["results"][1]["ok"] and not data["results"][2]["ok"]
assert "FormulaSyntaxError" in data["results"][2]["error"]
print("formula check OK")

# ---------------------------------------------------------------- paper
paper_path = OUT / "plugin-paper-smoke.docx"
paper_req = {
    "action": "paper",
    "output": str(paper_path),
    "title": "插件端到端冒烟测试：留数定理简介",
    "authors": ["示例作者"],
    "affiliation": "合成测试文档 · 非个人作业",
    "abstract": r"这是用于验证 dsh-math-doc 插件 Host 工具链的合成论文摘要，公式 $e^{i\pi}+1=0$ 为行内原生 OMML。",
    "keywords": "原生 OMML；Word；自动化测试",
    "blocks": [
        {"type": "heading", "text": "一、引言", "label": "intro"},
        {"type": "paragraph", "text": r"设复函数 $f(z)=\frac{1}{1+z^2}$。由留数定理可得式{{eq:main}}，其核心是计算 $\operatorname{Res}[f(z),i]=\frac{1}{2i}$。"},
        {"type": "equation", "source": r"\oint_C f(z)\,dz=2\pi i\sum_{k=1}^{m}\operatorname{Res}[f(z),z_k]", "label": "main"},
        {"type": "theorem", "kind": "theorem", "label": "res", "title": "留数计算公式", "text": r"若 $z_0$ 是 $f$ 的一阶极点，则 $\operatorname{Res}[f(z),z_0]=\lim_{z\to z_0}(z-z_0)f(z)$。"},
        {"type": "proof", "paragraphs": [r"由洛朗展开中 $(z-z_0)^{-1}$ 项系数唯一性直接得到。"]},
        {"type": "equation", "source": r"\begin{aligned} I&=\int_{-\infty}^{\infty}\frac{dx}{1+x^2}\\ &=2\pi i\cdot\frac{1}{2i}=\pi\end{aligned}", "label": "value"},
        {"type": "table", "caption": "合成数据表", "label": "demo", "rows": [["量", "值"], [r"$\mathrm{C}_n^k$ 示例", r"$\mathrm{C}_5^2=10$"], ["积分结果", r"$\pi$"]], "widths_cm": [7.0, 5.5]},
        {"type": "paragraph", "text": "由式{{eq:value}}与表{{tab:demo}}可见，交叉引用正常。"},
        {"type": "references", "items": ["示例文献 A. 合成数学手册[M]. 测试出版社, 2026."]},
    ],
}
code, built, stderr = call_cli(paper_req)
assert code == 0 and built["ok"], (built, stderr)
assert built["omml_count"] >= 12 and built["tables"] >= 3 and built["bytes"] > 30000, built
print("paper build OK:", {k: built[k] for k in ("bytes", "omml_count", "omml_para_count", "tables", "paragraphs")})
info, preview = convert_and_render(paper_path, paper_path.with_suffix(".pdf"), "1,2,3")
print("paper PDF:", info, inspect_pdf(paper_path.with_suffix(".pdf")))

# ---------------------------------------------------------------- exam
exam_path = OUT / "plugin-exam-smoke.docx"
exam_req = {
    "action": "exam", "output": str(exam_path), "title": "微积分小测（插件端到端测试）", "subtitle": "全部为合成测试题", "info": "满分：20 分　　姓名：____________",
    "sections": [
        {"title": "一、单项选择题（每小题 5 分，共 10 分）", "questions": [
            {"type": "choice", "stem": r"极限 $\lim_{x\to0}\frac{\sin x}{x}=$（　　）", "options": ["$0$", "$1$", "$-1$", r"$\infty$"], "cols": 4, "score": 5},
            {"type": "choice", "stem": "下列函数中是奇函数的是（　　）", "options": ["$x^2$", "$x^3$", "$|x|$", r"$\cos x$"], "cols": 4, "score": 5},
        ]},
        {"title": "二、填空题（每小题 5 分，共 5 分）", "questions": [{"type": "question", "stem": r"设 $f(x)=x^2$，则 $f'(2)=$________。", "score": 5}]},
        {"title": "三、解答题（共 5 分）", "questions": [{"type": "solution", "stem": r"计算定积分 $\int_0^1 x\,dx$，并写出简要过程。", "score": 5, "answer_lines": 5}]},
    ],
}
code, built, stderr = call_cli(exam_req)
assert code == 0 and built["ok"], (built, stderr)
assert built["omml_count"] >= 5 and built["tables"] >= 2 and built["bytes"] > 25000, built
print("exam build OK:", {k: built[k] for k in ("bytes", "omml_count", "tables", "paragraphs")})
info, preview = convert_and_render(exam_path, exam_path.with_suffix(".pdf"), "1,2")
print("exam PDF:", info, inspect_pdf(exam_path.with_suffix(".pdf")))

# ---------------------------------------------------------------- error path
code, bad, _ = call_cli({"action": "paper", "output": str(OUT / "bad.docx"), "blocks": [{"type": "equation", "source": r"\unknowncommand{x}"}]})
assert code == 1 and not bad["ok"] and "unknowncommand" in bad["error"] and "blocks[1]" in bad["error"]
assert not (OUT / "bad.docx").exists()
print("expected error OK:", bad["error"][:120])
print("INTEGRATION_CLI_OK")
print("preview roots:", OUT)
