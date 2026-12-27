# dsh-math-doc

简体中文 | [English](README.en.md)

面向大学生的 DeepSeek Harness（DSH）Windows 插件：**用自然语言让 Agent 生成数学论文、课程论文、技术报告、复习卷与试卷——交付原生可编辑公式的 Word（`.docx`）和可搜索矢量 PDF。**

- 公式不是截图：全部是 Word 原生 **OMML**（Office Math），双击即可编辑。
- PDF 不是整页位图：由 DSH 内置 LibreOffice 引擎从同一份 `.docx` 导出，文字与公式可选中、可搜索。
- 全本地离线：不需要 API Key、不上传文档、不联网渲染，不调用桌面 Word/WPS/Acrobat。

![数学论文样张（合成测试）](docs/images/paper-preview.png)

![数学试卷样张（合成测试）](docs/images/exam-preview.png)

## 环境要求

- Windows x64 桌面版 DeepSeek Harness，已在 **DSH 0.3.0-rc.2（desktop）** 验证。
- 复用 DSH 自带运行时，无需 `pip install`、无需单独安装 Python/LibreOffice：
  - 自带 Python 3.12：`python-docx 1.2.0`、`lxml 6.1.3`；
  - 自带 Node 与 `@deepseek-ai/libreoffice-kit`：负责 DOCX → PDF。
- 运行时由插件自动探测（`DSH_HOME`、`os.homedir()`、`process.execPath` 等），不写死任何机器路径。

## 安装

插件发布到 npm 后可安装：

```powershell
dsh plugin --profile desktop add dsh-math-doc
```

安装后重启 DeepSeek Harness。Host-only 插件不需要浏览器侧栏；重启后在对话中直接提需求即可，Agent 会看到 `mathdoc_*` 工具。

> 发布/安装前请确认插件市场或 npm 上的版本；源码开发版请从项目根目录直接安装或联系维护者。

## 怎么用

直接用中文提需求，例如：

- “帮我写一篇《留数定理在积分计算中的应用》课程论文，要有摘要、关键词、定理与证明、编号公式和参考文献，导出 Word 和 PDF。”
- “出一套微积分小测：4 道单选、3 道填空、2 道解答题，每题带分值，解答题留作答横线。”
- “把这篇论文里的公式都改成 Word 原生公式，不要图片。”

Agent 会调用以下工具：

| 工具 | 作用 |
|---|---|
| `mathdoc_paper` | 生成数学论文/报告/大作业：标题、作者、摘要关键词、编号公式、交叉引用、定理/证明、三线表、参考文献 |
| `mathdoc_exam` | 生成试卷/复习卷：卷头、姓名学号栏、选择题网格、填空题、解答题答题横线、页码 |
| `mathdoc_check_formulas` | 逐条校验公式能否转成原生 OMML，返回明确错误 |
| `mathdoc_status` | 检查自带 Python/Node/LibreOffice 是否可用，便于诊断 |

默认同时输出 Word 与 PDF；传 `export_pdf: false` 可只生成 Word。

### 公式写法（轻量 LaTeX 风格）

正文段落用 `$...$` 写行内公式，独立公式放在 `equation.source` 中（不带外层 `$`）：

```latex
\frac{1-i}{\sqrt{3}+i}
\oint_C \frac{e^{2z}}{z^2}\,dz = 2\pi i\,\operatorname{Res}[f(z),0]
\begin{aligned} I&=\int_{-\infty}^{\infty}\frac{dx}{1+x^2}\\ &=2\pi i\cdot\frac{1}{2i}=\pi \end{aligned}
\begin{cases} \dfrac{\bar z}{|z|^2}, & z\neq0 \\ 0, & z=0 \end{cases}
```

- 已支持：分式、根式、上下标、极限（`\lim_{z\to z_0}`）、积分/环路积分、求和/连乘、矩阵、分段函数、`aligned` 真对齐、`\boxed`（块级）、`\overbrace/\underbrace`、`\overset/\underset`、`\not= \notin`、`\pmod` 等。
- 积分、环路积分的上下限一律排在积分号右侧（行内公式不会把行高撑大）；求和/连乘在独立公式中上下堆叠，在正文行内公式中自动改为右侧上下标。
- 组合数按国内教材习惯：`\mathrm{C}_n^k`，也可简写 `\Cnk{n}{k}`。
- 不是完整 LaTeX：`\newcommand`、`mhchem`、交换图、`\textcolor` 等未支持；未知命令会明确报错，不会悄悄变成图片或红色符号。

### 论文块（`mathdoc_paper.blocks`）

| `type` | 主要字段 |
|---|---|
| `heading` | `text`, `level?`(1/2), `label?` |
| `paragraph` | `text`（可含 `$...$`、`{{eq:label}}` 等交叉引用） |
| `equation` | `source`, `label?`, `numbered?`(默认 true), `boxed?`, `keep_with_next?` |
| `theorem` | `kind`: theorem/definition/lemma/corollary/proposition/example/remark/axiom；`text`, `label?`, `title?` |
| `proof` | `paragraphs: [...]` 或 `text`, `qed?`, `title?` |
| `figure` | `image`（绝对路径）, `caption`, `label?`, `width_cm?` |
| `table` | `rows: [[...]]`, `caption?`, `label?`, `widths_cm?`, `header?` |
| `references` | `items: [...]` |
| `page_break` | 分页 |

交叉引用：`{{eq:label}}` → “式(1)” 的编号；`{{thm:label}}` → “定理 1”；`{{tab:label}}` → “表 1”；`{{fig:label}}` → “图 1”。前向引用在保存时统一解析。

### 试卷结构（`mathdoc_exam.sections`）

```json
{
  "title": "微积分小测",
  "subtitle": "第 1—2 章",
  "info": "满分：20 分　　姓名：____________",
  "sections": [
    {
      "title": "一、单项选择题（每小题 5 分，共 10 分）",
      "questions": [
        { "type": "choice", "stem": "极限 $\\lim_{x\\to0}\\frac{\\sin x}{x}=$（　　）", "options": ["$0$", "$1$", "$-1$", "$\\infty$"], "cols": 4, "score": 5 }
      ]
    },
    {
      "title": "二、解答题",
      "questions": [
        { "type": "solution", "stem": "计算 $\\int_0^1 x\\,dx$。", "score": 5, "answer_lines": 5, "label": "解：" }
      ]
    }
  ]
}
```

题号自动连续递增；`type` 可为 `choice` / `question` / `solution`（也接受 `essay`、`calculation`）。

## 实现结构

```text
dsh-math-doc/
├─ index.js               Host 入口：用 ctx.tools.register 注册 4 个 Agent 工具
├─ lib/runtime.js         动态发现 DSH 自带 Python/Node/libreoffice-kit，子进程桥接
├─ python/
│  ├─ omml_kit.py         轻量 LaTeX 风格 → Word 原生 OMML
│  ├─ paper_kit.py        MathPaper：论文版式层
│  ├─ exam_kit.py         ExamPaper：试卷版式层
│  └─ mathdoc_cli.py      JSON stdin/stdout 桥
├─ cordis.patch.yml       DSH bundle 挂载声明
├─ SKILL.md               给 Agent 的使用技能说明
├─ docs/images/           合成样张预览
└─ tests/                 回归与端到端测试（不进入 npm 包）
```

## 实测

测试内容全部为合成标题、占位作者与自生成样例，不含任何个人作业或身份信息。

- Python 桥集成测试：`tests/integration_cli.py` → `INTEGRATION_CLI_OK`
  - 合成论文：`.docx` 39,652 字节，14 个原生 `m:oMath`，3 张布局/数据表 → PDF 2 页、159,889 字节；0 个图片 XObject、16 套字体均带 ToUnicode。
  - 合成试卷：`.docx` 38,811 字节，12 个原生 `m:oMath`，2 张表 → PDF 1 页、135,733 字节；0 个图片 XObject、16 套字体均带 ToUnicode。
  - 逐页渲染 PNG 目视复核：标题、摘要、编号公式、定理证明、对齐推导、三线表、选择题、填空题、答题横线、页脚页码正常。
  - 非法命令（`\unknowncommand`）返回 `blocks[1] (equation): Unsupported command …`，不留下损坏文件。
- 解析回归：基础 15 条 + 扩展 20 条全部通过。
- 插件工具注册/参数 schema/渲染/取消：`tests/smoke.mjs`（需在允许 Node 创建子进程的 DSH 主进程或普通终端中运行）。

## 已知边界

- 仅 Windows 桌面 DSH；不适用于 DSH Web 服务器或 macOS/Linux。
- Host-only：提供 Agent 工具，不带独立侧栏 UI。
- 不调用桌面 Microsoft Word；生成的 `.docx` 使用标准 OMML，LibreOffice 仅用于转 PDF 与预览。不同 Word 版本的字形微调可能略有差异。
- `\boxed` 的可见边框仅在块级 `equation(boxed=true, numbered=false)` 生效；直接底层 `m:borderBox` 在 LibreOffice 中会丢框。
- 多行 `aligned` 采用无边框布局表实现真对齐，每个单元格仍是原生 OMML；`cases` 行距略紧。更复杂的多列对齐、化学式、交换图未支持。
- 转换器可能提示默认模板声明的 `Courier` 缺失；不影响页面时可忽略，最终渲染 `missingFonts` 为空。
- 暂未自动同时生成“作答卷 + 答案详解”双文件；答案详解可用 `mathdoc_paper` 另建文档。

## 隐私

- 不包含遥测、不联网、不上传。
- 所有输出写到调用者指定的本地绝对路径。
- 文档元数据作者由调用参数决定；示例均为占位作者。
- 公开包不包含开发者的个人文件或绝对路径。

## License

MIT
