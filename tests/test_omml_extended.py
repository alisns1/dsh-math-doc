# -*- coding: utf-8 -*-
"""Regression tests for omml_kit v2 extensions."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "python"))
from omml_kit import FormulaSyntaxError, M_NS, Parser, to_omml


def tags(el):
    return [x.tag.split("}")[1] for x in el.iter() if isinstance(x.tag, str) and x.tag.startswith("{" + M_NS + "}")]


def text(el):
    return "".join(t.text or "" for t in el.iter("{%s}t" % M_NS))


def find(el, tag):
    return el.findall(".//{%s}%s" % (M_NS, tag))


cases = []
cases.append((r"\binom{n}{k}=\frac{n!}{k!(n-k)!}", lambda o: "noBar" in [x.get("{%s}val" % M_NS) for x in find(o, "type")]))
cases.append((r"\mathrm{C}_n^k=\Cnk{n}{k}=\frac{n!}{k!(n-k)!}", lambda o: len(find(o, "sSubSup")) == 2 and sum(1 for r in find(o, "r") for t in r.findall("{%s}t" % M_NS) if t.text == "C") == 2))
cases.append((r"\sum_{k=0}^{n}\binom{n}{k}x^k=(1+x)^n", lambda o: len(find(o, "nary")) == 1 and len(find(o, "nary")[0].findall(".//{%s}f" % M_NS)) == 1))
cases.append((r"\sum_{\substack{1\le i\le m\\1\le j\le n}} a_{ij}", lambda o: len(find(o, "nary")[0].findall("./{%s}sub//{%s}eqArr" % (M_NS, M_NS))) == 1))
cases.append((r"a\overset{\text{def}}{=}b", lambda o: len(find(o, "limUpp")) == 1))
cases.append((r"\underset{x\to0}{\lim}\frac{\sin x}{x}=1", lambda o: len(find(o, "limLow")) == 1))
cases.append((r"\boxed{e^{i\pi}+1=0}", lambda o: len(find(o, "borderBox")) == 1))
cases.append((r"\underbrace{a+\cdots+a}_{n\text{ 个}}", lambda o: len(find(o, "groupChr")) == 1 and len(find(o, "limLow")) == 1))
cases.append((r"\overbrace{1+\cdots+1}^{n\text{ 项}}", lambda o: len(find(o, "groupChr")) == 1 and len(find(o, "limUpp")) == 1))
cases.append((r"f:A\xrightarrow{g}B", lambda o: len(find(o, "limUpp")) == 1 and "→" in text(o)))
cases.append((r"a\not= b,\ x\not\in A,\ p\not\equiv q", lambda o: all(s in text(o) for s in "≠∉≢")))
cases.append((r"x\equiv y\pmod m", lambda o: len(find(o, "d")) == 1 and "mod" in text(o)))
cases.append((r"\begin{array}{cc}a&b\\c&d\end{array}", lambda o: len(find(o, "m")) == 1 and len(find(o, "mr")) == 2 and len(find(o, "m")[0].findall("./{%s}mr/{%s}e" % (M_NS, M_NS))) == 4))
cases.append((r"\begin{gather}a=b\\c=d\end{gather}", lambda o: len(find(o, "eqArr")) == 1 and len(find(o, "eqArr")[0].findall("./{%s}e" % M_NS)) == 2))
cases.append((r"\operatorname*{arg\,max}_{x} f(x)", lambda o: len(find(o, "limLow")) == 1 and "arg" in text(o)))
cases.append((r"\sum\limits_{k=1}^n k", lambda o: find(o, "limLoc")[0].get("{%s}val" % M_NS) == "undOvr"))
cases.append((r"\sum\nolimits_{k=1}^n k", lambda o: len(find(o, "nary")) == 0 and len(find(o, "sSubSup")) == 1))
cases.append((r"\frac12+\frac ab+\sqrt x", lambda o: len(find(o, "f")) == 2 and len(find(o, "rad")) == 1))
cases.append((r"\mathop{\mathrm{Res}}_{z=0} f(z)", lambda o: len(find(o, "sSub")) >= 1))
cases.append((r"\left.\frac{df}{dz}\right|_{z=0}", lambda o: len(find(o, "d")) == 1 and len(find(o, "sSub")) >= 1))

bad = [r"\definitelyunknown{x}", r"\frac{1}{2", r"\left( x"]
failed = 0
for i, (src, check) in enumerate(cases, 1):
    try:
        o = to_omml(src)
        ok = bool(check(o))
        print(f"{i:02d} {'OK' if ok else 'BAD'} {src[:64]} | {text(o)[:46]}")
        if not ok:
            failed += 1
            print("   tags:", tags(o)[:40])
    except Exception as e:
        failed += 1
        print(f"{i:02d} EXC {type(e).__name__}: {e} | {src}")
for src in bad:
    try:
        to_omml(src)
        failed += 1
        print("BAD: should have raised:", src)
    except FormulaSyntaxError as e:
        print("EXPECTED ERROR:", str(e)[:88])
print("TOTAL", len(cases), "FAILED", failed)

# Inline/display placement of big-operator limits (LibreOffice-safe scripted layout)
from omml_kit import to_omml
inline_int = to_omml(r"\int_0^1 x\,dx", style="inline")
assert len(find(inline_int, "nary")) == 0 and len(find(inline_int, "sSubSup")) == 1 and "∫" in text(inline_int)
display_int = to_omml(r"\int_0^1 x\,dx")  # integrals use side scripts even in display style
assert len(find(display_int, "nary")) == 0 and len(find(display_int, "sSubSup")) == 1
inline_sum = to_omml(r"\sum_{k=1}^n k", style="inline")
assert len(find(inline_sum, "nary")) == 0 and len(find(inline_sum, "sSubSup")) == 1
display_sum = to_omml(r"\sum_{k=1}^n k")
assert len(find(display_sum, "nary")) == 1 and find(display_sum, "limLoc")[0].get("{%s}val" % M_NS) == "undOvr"
print("limit placement inline/display OK")
sys.exit(1 if failed else 0)
