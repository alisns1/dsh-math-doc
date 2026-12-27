# -*- coding: utf-8 -*-
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "python"))
from omml_kit import to_omml, M_NS

tests = [
    r"z=x+iy",
    r"(1-i)^{10}",
    r"\frac{1-i}{\sqrt{3}+i}",
    r"\oint_C\frac{e^{2z}}{z^2}\,dz=2\pi i\operatorname{Res}[f(z),0]",
    r"\sum_{n=0}^{\infty}\frac{(z+1)^n}{(n+1)2^n}",
    r"\lim_{z\to z_0}\frac{f(z)-f(z_0)}{z-z_0}=f'(z_0)",
    r"\bar z=x-iy,\qquad \overline{z^2}",
    r"|z|^2=x^2+y^2,\quad |z-z_0|<\delta",
    r"\sqrt[3]{8}=2,\quad \left(\frac{1+i}{2}\right)^2",
    r"\begin{cases}\dfrac{1}{z}, & z\neq 0 \\ 0, & z=0\end{cases}",
    r"A=\begin{pmatrix}1 & i \\ -i & 2\end{pmatrix}",
    r"\mathbb{C}=\{z:|z|<\infty\}\subseteq\mathbb{C}",
    r"f(x)=\sin^2 x+\cos^2 x=1,\quad x\in\mathbb{R}",
    r"\text{当 }z\to0\text{ 时}",
    r"\alpha+\beta=\gamma,\ \varphi(\omega)=\theta",
]
failed = 0
for i, s in enumerate(tests, 1):
    try:
        o = to_omml(s)
        tags = {}
        for el in o.iter():
            if isinstance(el.tag, str) and el.tag.startswith("{" + M_NS + "}"):
                t = el.tag.split("}")[1]
                tags[t] = tags.get(t, 0) + 1
        txt = "".join(t.text or "" for t in o.iter("{%s}t" % M_NS))
        print(f"{i:02d} OK {tags} | {txt[:90]}")
    except Exception as e:
        failed += 1
        print(f"{i:02d} FAIL {type(e).__name__}: {e}")
print("FAILED", failed)
sys.exit(1 if failed else 0)
