---
name: dsh-math-doc
description: 用 DSH 自带运行时生成原生 Word 数学论文、报告、复习卷和试卷，公式为可编辑 OMML，并导出可搜索 PDF。用户要求写数学论文/大作业/试卷/讲义或提到 OMML、原生 Word 公式时使用。
---

# dsh-math-doc 使用技能

## 何时使用

- 用户要写**数学论文、课程论文、技术报告、数学大作业** → `mathdoc_paper`
- 用户要出**试卷、复习卷、练习卷、小测** → `mathdoc_exam`
- 想确认某条 LaTeX 风格公式是否支持 → `mathdoc_check_formulas`
- 工具失败、怀疑运行时缺失 → `mathdoc_status`

不要用 Pillow 画位图试卷，也不要把公式做成截图。除非用户当次明确要求位图/固定版式。

## 工作流

1. 先完成内容本身：论文要有清晰结构、数学正确性、定义→定理→证明→例子/应用→结论；试卷题量、分值和题型要合理，答案要自行验算。
2. 把内容组织成工具参数（JSON 对象）一次性调用生成。
3. 默认同时产出 `.docx` 与同名 `.pdf`。路径用绝对路径；需要只出 Word 时传 `export_pdf: false`。
4. 工具返回原生 OMML 数量、页数等。若提示公式语法错误，修正对应 `blocks[i]` / `questions[j]` 或先用 `mathdoc_check_formulas` 定位。
5. 交付时告诉用户两个文件路径；可提示用户在 Word 中双击公式即可编辑。

## 公式速查

正文段落行内公式：`$...$`；独立公式 `equation.source` 不写外层 `$`。

常用：

```latex
\frac{1-i}{\sqrt{3}+i}
\sqrt[n]{x}
x^{2n}\quad z_0\quad z_i^{(k)}
\sum_{n=0}^{\infty}\frac{1}{n^2}
\int_{-\infty}^{\infty}\frac{dx}{1+x^2}
\oint_C\frac{e^{2z}}{z^2}\,dz
\lim_{z\to z_0}\frac{f(z)-f(z_0)}{z-z_0}
\operatorname{Res}[f(z),z_0]
\bar z,\ \overline{z^2},\ \vec v,\ \dot x,\ \ddot x
\mathrm{C}_n^k=\Cnk{n}{k}=\frac{n!}{k!(n-k)!}
\mathbb{C},\ \mathbb{R},\ \mathcal{F},\ \operatorname{Re}(z)
```

矩阵、分段、对齐：

```latex
\begin{pmatrix}a&b\\c&d\end{pmatrix}
\begin{cases}\dfrac{1}{z}, & z\neq0\\ 0, & z=0\end{cases}
\begin{aligned} I&=\int_0^\infty\frac{dx}{1+x^2}\\ &=\frac{\pi}{2}\end{aligned}
```

注意：`\\` 在 JSON/JavaScript 字符串里要正确转义（推荐原文 raw string 或 JSON 双反斜杠）。不支持 `\newcommand`、`mhchem`、`\textcolor`、交换图、复杂多列对齐等；未知命令会报 `FormulaSyntaxError` / `Unsupported command`。

行内大运算符：积分/环路积分上下限总在右侧；求和/连乘在正文行内走右侧上下标，在 display 公式中上下堆叠。块级积分也用右侧上下限，避免 LibreOffice 堆叠错位。

## `mathdoc_paper` 参数

```json
{
  "output": "C:\\absolute\\path\\paper.docx",
  "title": "论文标题",
  "authors": ["作者名"],
  "affiliation": "单位/副标题（可选）",
  "abstract": "摘要，可含 $...$",
  "keywords": "关键词1；关键词2",
  "footer": true,
  "export_pdf": true,
  "pdf_path": "可选的自定义PDF绝对路径",
  "blocks": [],
  "references": ["可选，自动追加到文末"]
}
```

`blocks` 按顺序：

- `{"type":"heading","text":"一、引言","level":1,"label":"intro"}`（`label` 可选）
- `{"type":"paragraph","text":"正文 $x^2$，由式{{eq:main}}可得…"}`
- `{"type":"equation","source":"f(z)=z^2","label":"main","numbered":true}`（默认编号）
- 不编号：`"numbered":false`
- 块级边框结论：`{"type":"equation","source":"...","boxed":true,"numbered":false}`
- 多行对齐：`source` 用 `\begin{aligned}...\end{aligned}`，每个顶层 `&` 作为对齐点（通常放 `&=`）；自动两栏布局+右侧编号。
- `{"type":"theorem","kind":"theorem","title":"可选标题","text":"...","label":"thm1"}`  
  `kind`: `theorem|definition|lemma|corollary|proposition|example|remark|axiom`；自动编号。
- `{"type":"proof","paragraphs":["第一段","第二段"],"qed":true}`（或 `text` 单段）；结尾自动 □。
- `{"type":"figure","image":"C:\\absolute\\image.png","caption":"...","label":"fig1","width_cm":12}`（图像路径必须存在；首次使用需确认渲染）
- `{"type":"table","rows":[["列1","列2"],["$\\pi$","3.14159"]],"caption":"...","label":"tab1","widths_cm":[7,8]}`；三线表，单元格可含 `$...$`。
- `{"type":"references","items":["[格式已成文的条目]"]}` 或顶层 `references`。
- `{"type":"page_break"}`

交叉引用写在普通文字中：`{{eq:label}}` → `(1)` 形式的编号；`{{thm:label}}` → `定理 1`；`{{fig:label}}`/`{{tab:label}}` → `图 1`/`表 1`。支持前向引用；引用不存在的 label 会在保存时报错。标签只用字母数字下划线连字符。

## `mathdoc_exam` 参数

```json
{
  "output": "C:\\absolute\\path\\exam.docx",
  "title": "复变函数期中模拟测试",
  "subtitle": "第1—2章（可选）",
  "info": "满分：100 分　姓名：________　学号：________",
  "export_pdf": true,
  "sections": [
    {
      "title": "一、单项选择题（每小题 4 分，共 12 分）",
      "questions": [
        {"type":"choice","stem":"题干（　　）","options":["$A$","$B$","$C$","$D$"],"cols":4,"score":4}
      ]
    },
    {
      "title": "二、填空题（每小题 4 分，共 8 分）",
      "questions": [
        {"type":"question","stem":"设 $z=1+i$，则 $|z|=$________。","score":4}
      ]
    },
    {
      "title": "三、解答题（共 8 分）",
      "questions": [
        {"type":"solution","stem":"计算 …","score":8,"answer_lines":6,"label":"解："}
      ]
    }
  ]
}
```

- 题号自动连续，不必在题干前写 `1．`。
- `choice.options` 数量任意，`cols` 常用 4（短选项）或 2（长选项）；选项内公式写 `$...$`。
- `solution/essay/calculation` 自动加带横线答题区；任何题型提供 `answer_lines` 也行。整题与答题区保持同页不拆开。
- 公式末尾的 `=`（如填空题 `$|z|=$________`）已专门修复，会正常显示黑色等号。
- 需要答案详解时另建文档（例如用 `mathdoc_paper` 写“参考答案与评分细则”），不要把答案混入作答卷。

## 质量清单

- 数学正确：计算题自己算一遍；定理条件写全；证明逻辑闭合。
- 论文正文用左对齐避免行内公式造成过大字间距（版式层已默认）。
- 不把公式放进 `\text{}` 充当数学；文本命令用于真正的文字。
- 组合数用国内正体大 C；除非用户要求国际 `\binom`。
- 不要生成或公开个人身份信息到示例/模板；写到用户指定路径。
- 若用户需要 PDF 预览，可另用 `dsoffice render` 生成页面 PNG 目视检查。
