# dsh-math-doc

[简体中文](README.md) | English

A Windows-hosted DeepSeek Harness (DSH) plugin for university students: ask the Agent in natural language and get a **math paper, course report, revision sheet or exam** as a native Word `.docx` with **editable OMML equations**, plus a **searchable vector PDF**.

- Formulas are real Office Math objects, not screenshots.
- PDFs are exported from the same DOCX by DSH's bundled LibreOffice engine; text/formulas remain vector and searchable.
- Fully local/offline: no API keys, no uploads, no desktop Word/WPS/Acrobat automation.

## Requirements

- Windows x64 desktop DSH, verified with **0.3.0-rc.2**.
- Reuses DSH bundled runtimes: Python 3.12 (`python-docx 1.2.0`, `lxml 6.1.3`), Node, `@deepseek-ai/libreoffice-kit`. No `pip install` required.
- Runtime paths are discovered dynamically (`DSH_HOME`, `os.homedir()`, `process.execPath`); nothing is hard-coded to a user directory.

## Install

```powershell
dsh plugin --profile desktop add dsh-math-doc
```

Restart DeepSeek Harness afterwards. Host-only plugin: no browser sidebar is needed.

## Agent tools

| Tool | Purpose |
|---|---|
| `mathdoc_paper` | Papers/reports: title, authors, abstract, keywords, numbered equations, cross references, theorem/proof, booktabs-style tables, references |
| `mathdoc_exam` | Exam sheets: header/name fields, choice grids, fill-in questions, solution answer lines, page numbers |
| `mathdoc_check_formulas` | Validate LaTeX-like formula sources and report unsupported commands |
| `mathdoc_status` | Diagnose bundled Python/Node/LibreOffice discovery |

Both builders accept `export_pdf: false` to skip PDF generation.

## Formula input

Inline math inside paragraphs: `$...$`. Display equation source: raw LaTeX-like text without outer `$`.

```latex
\frac{1-i}{\sqrt{3}+i}
\oint_C\frac{e^{2z}}{z^2}\,dz=2\pi i\,\operatorname{Res}[f(z),0]
\begin{aligned} I&=\int_{-\infty}^{\infty}\frac{dx}{1+x^2}\\ &=\pi \end{aligned}
```

Combination numbers follow the common Chinese convention: `\mathrm{C}_n^k` or shorthand `\Cnk{n}{k}`.

Integral/contour-integral limits are always placed at the right side of the integral sign (both inline and display), so inline formulas keep normal line height. Sums/products stack limits in display equations and switch to side scripts in inline formulas.

Not full LaTeX: custom macros, `mhchem`, commutative diagrams, `\textcolor`, etc. are unsupported and raise a clear error.

See [README.md](README.md) (Chinese) and `SKILL.md` for complete block/question schemas and examples.

## Architecture

```text
index.js                 Host entry: registers tools with ctx.tools.register (raw ToolDefinition, no external import)
lib/runtime.js           Runtime discovery + child-process bridge with timeout/cancellation
python/omml_kit.py       LaTeX-like input -> native OMML
python/paper_kit.py      MathPaper layout layer
python/exam_kit.py       ExamPaper layout layer
python/mathdoc_cli.py    JSON stdin/stdout bridge
cordis.patch.yml         Bundle patch
SKILL.md                 Agent usage guide
```

## Verification

Synthetic tests only; no personal documents are included.

- `python tests/integration_cli.py` (DSH bundled Python): `INTEGRATION_CLI_OK`.
  - Synthetic paper: 39,652-byte DOCX with 14 native `m:oMath` and 3 layout/data tables → 2-page, 159,889-byte PDF; 0 image XObjects, 16 fonts with ToUnicode.
  - Synthetic exam: 38,811-byte DOCX with 12 native `m:oMath` and 2 tables → 1-page, 135,733-byte PDF; 0 image XObjects, 16 fonts with ToUnicode.
  - Rendered pages inspected visually: title/abstract, numbered equations, theorem/proof, aligned derivation, table, choice grid, fill-in blank, answer lines and footer page numbers render correctly.
- Parser regression: 15 base + 20 extended cases pass, plus explicit inline/display limit-placement checks.
- `node tests/smoke.mjs`: Host registration/schema/cancellation checks plus real tool invocation; run outside sandboxed child processes (normal terminal or DSH host). The agent tool sandbox on the development machine forbids Node `child_process`, so the Node-side spawn path could not be exercised there; the identical JSON bridge and conversion commands were exercised directly by the Python integration test.

## Limits

- Windows desktop only; Host-only (no standalone sidebar UI).
- Uses LibreOffice for PDF export/preview, not desktop Microsoft Word. DOCX formulas are standard OMML.
- `cases` row spacing is a little tight; complex multi-column alignment and custom macros are not implemented.
- A converter warning about template-declared `Courier` is benign when the final rendered page has no missing-font issue.
- No separate answer-key document is generated automatically yet.

## Privacy

No telemetry or network access. Files are written only to caller-provided local paths. Examples use synthetic placeholder authors; published package excludes development test output and personal paths.

## License

MIT
