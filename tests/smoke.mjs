// End-to-end smoke test for dsh-math-doc core + Host tool definitions.
// Run with DSH bundled Node (v24): node tests/smoke.mjs
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { convertDocxToPdf, runMathdoc, runtimeInfo } from '../lib/runtime.js';
import plugin, { apply, inject, name } from '../index.js';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const TMP = path.join(HERE, '.tmp');
fs.rmSync(TMP, { recursive: true, force: true });
fs.mkdirSync(TMP, { recursive: true });

console.log('runtime:', JSON.stringify(runtimeInfo(), null, 2));
assert.equal(name, 'dsh-math-doc');
assert.deepEqual(inject, ['tools']);

// ---- validate Host registrations with a minimal fake ctx -------------------
const tools = new Map();
const ctx = { tools: { register(def) { tools.set(def.name, def); return () => tools.delete(def.name); } } };
apply(ctx);
assert.deepEqual([...tools.keys()].sort(), ['mathdoc_check_formulas', 'mathdoc_exam', 'mathdoc_paper', 'mathdoc_status']);
for (const def of tools.values()) {
  assert.equal(typeof def.execute, 'function');
  assert.equal(def.parameters.type, 'object');
  assert.equal(def.output.schema.type, 'string');
  const rendered = def.output.render({}, 'x');
  assert.deepEqual(rendered, [{ type: 'text', text: 'x' }]);
}
assert.equal(typeof plugin.apply, 'function');
console.log('registered tools:', [...tools.keys()].join(', '));

// ---- status + cancellation -------------------------------------------------
const status = await tools.get('mathdoc_status').execute({}, {});
assert.match(status, /Python：.*python\.exe/i);
assert.match(status, /LibreOffice CLI：.*cli\.js/i);
const ac0 = new AbortController(); ac0.abort();
await assert.rejects(() => tools.get('mathdoc_status').execute({}, { signal: ac0.signal }), /取消/);
console.log('status OK; abort check OK');

// ---- formula checker -------------------------------------------------------
const checked = await tools.get('mathdoc_check_formulas').execute({
  formulas: [String.raw`\frac{1-i}{\sqrt{3}+i}`, String.raw`\oint_C\frac{e^{2z}}{z^2}\,dz`, String.raw`\unknowncommand{x}`],
}, {});
assert.match(checked, /有公式无法解析/);
assert.match(checked, /1\. OK/);
assert.match(checked, /3\. 错误：FormulaSyntaxError/);
console.log('formula checker OK');

// ---- paper via Agent tool --------------------------------------------------
const paperPath = path.join(TMP, 'plugin-paper-smoke.docx');
const paperTool = tools.get('mathdoc_paper');
const paperMsg = await paperTool.execute({
  output: paperPath,
  title: '插件端到端冒烟测试：留数定理简介',
  authors: ['示例作者'],
  affiliation: '合成测试文档 · 非个人作业',
  abstract: '这是用于验证 dsh-math-doc 插件 Host 工具链的合成论文摘要，公式 $e^{i\\pi}+1=0$ 为行内原生 OMML。',
  keywords: '原生 OMML；Word；自动化测试',
  blocks: [
    { type: 'heading', text: '一、引言', label: 'intro' },
    { type: 'paragraph', text: '设复函数 $f(z)=\\frac{1}{1+z^2}$。由留数定理可得式{{eq:main}}，其核心是计算 $\\operatorname{Res}[f(z),i]=\\frac{1}{2i}$。' },
    { type: 'equation', source: String.raw`\oint_C f(z)\,dz=2\pi i\sum_{k=1}^{m}\operatorname{Res}[f(z),z_k]`, label: 'main' },
    { type: 'theorem', kind: 'theorem', label: 'res', title: '留数计算公式', text: '若 $z_0$ 是 $f$ 的一阶极点，则 $\\operatorname{Res}[f(z),z_0]=\\lim_{z\\to z_0}(z-z_0)f(z)$。' },
    { type: 'proof', paragraphs: ['由洛朗展开中 $(z-z_0)^{-1}$ 项系数唯一性直接得到。'] },
    { type: 'equation', source: String.raw`\begin{aligned} I&=\int_{-\infty}^{\infty}\frac{dx}{1+x^2}\\ &=2\pi i\cdot\frac{1}{2i}=\pi\end{aligned}`, label: 'value' },
    { type: 'table', caption: '合成数据表', label: 'demo', rows: [['量', '值'], ['$\\mathrm{C}_n^k$ 示例', '$\\mathrm{C}_5^2=10$'], ['积分结果', '$\\pi$']], widths_cm: [7.0, 5.5] },
    { type: 'references', items: ['示例文献 A. 合成数学手册[M]. 测试出版社, 2026.'] },
  ],
}, {});
console.log(paperMsg);
assert.match(paperMsg, /原生 OMML 公式 \d+ 个/);
assert.match(paperMsg, /PDF：.*\.pdf/);
assert.ok(fs.statSync(paperPath).size > 30000);
const paperPdf = paperPath.replace(/\.docx$/, '.pdf');
assert.ok(fs.statSync(paperPdf).size > 50000);
const paperStats = await runMathdoc({ action: 'paper', output: paperPath, title: '统计重开验证', blocks: [{ type: 'paragraph', text: '合成段落 $x^2+y^2=z^2$。' }], export_pdf: false });
// second call overwrites with a tiny valid paper for deterministic stats check
assert.equal(paperStats.omml_count, 1);
// regenerate full paper so smoke artifacts stay richer
await paperTool.execute({
  output: paperPath, title: '插件端到端冒烟测试：留数定理简介', authors: ['示例作者'], affiliation: '合成测试文档 · 非个人作业',
  abstract: '这是用于验证 dsh-math-doc 插件 Host 工具链的合成论文摘要，公式 $e^{i\\pi}+1=0$ 为行内原生 OMML。', keywords: '原生 OMML；Word；自动化测试',
  blocks: [
    { type: 'heading', text: '一、引言', label: 'intro' },
    { type: 'paragraph', text: '设复函数 $f(z)=\\frac{1}{1+z^2}$。由留数定理可得式{{eq:main}}，其核心是计算 $\\operatorname{Res}[f(z),i]=\\frac{1}{2i}$。' },
    { type: 'equation', source: String.raw`\oint_C f(z)\,dz=2\pi i\sum_{k=1}^{m}\operatorname{Res}[f(z),z_k]`, label: 'main' },
    { type: 'theorem', kind: 'theorem', label: 'res', title: '留数计算公式', text: '若 $z_0$ 是 $f$ 的一阶极点，则 $\\operatorname{Res}[f(z),z_0]=\\lim_{z\\to z_0}(z-z_0)f(z)$。' },
    { type: 'proof', paragraphs: ['由洛朗展开中 $(z-z_0)^{-1}$ 项系数唯一性直接得到。'] },
    { type: 'equation', source: String.raw`\begin{aligned} I&=\int_{-\infty}^{\infty}\frac{dx}{1+x^2}\\ &=2\pi i\cdot\frac{1}{2i}=\pi\end{aligned}`, label: 'value' },
    { type: 'table', caption: '合成数据表', label: 'demo', rows: [['量', '值'], ['$\\mathrm{C}_n^k$ 示例', '$\\mathrm{C}_5^2=10$'], ['积分结果', '$\\pi$']], widths_cm: [7.0, 5.5] },
    { type: 'references', items: ['示例文献 A. 合成数学手册[M]. 测试出版社, 2026.'] },
  ],
}, {});
console.log('paper tool OK:', paperPath, paperPdf);

// ---- exam via Agent tool ---------------------------------------------------
const examPath = path.join(TMP, 'plugin-exam-smoke.docx');
const examTool = tools.get('mathdoc_exam');
const examMsg = await examTool.execute({
  output: examPath,
  title: '微积分小测（插件端到端测试）',
  subtitle: '全部为合成测试题',
  info: '满分：20 分　　姓名：____________',
  sections: [
    {
      title: '一、单项选择题（每小题 5 分，共 10 分）',
      questions: [
        { type: 'choice', stem: String.raw`极限 $\lim_{x\to0}\frac{\sin x}{x}=$（　　）`, options: ['$0$', '$1$', '$-1$', '$\\infty$'], cols: 4, score: 5 },
        { type: 'choice', stem: String.raw`下列函数中是奇函数的是（　　）`, options: ['$x^2$', '$x^3$', '$|x|$', '$\\cos x$'], cols: 4, score: 5 },
      ],
    },
    {
      title: '二、填空题（每小题 5 分，共 5 分）',
      questions: [{ type: 'question', stem: String.raw`设 $f(x)=x^2$，则 $f'(2)=$________。`, score: 5 }],
    },
    {
      title: '三、解答题（共 5 分）',
      questions: [{ type: 'solution', stem: String.raw`计算定积分 $\int_0^1 x\,dx$，并写出简要过程。`, score: 5, answer_lines: 5 }],
    },
  ],
}, {});
console.log(examMsg);
assert.match(examMsg, /已生成数学试卷 Word/);
assert.match(examMsg, /PDF：.*\.pdf/);
assert.ok(fs.statSync(examPath).size > 30000);
const examPdf = examPath.replace(/\.docx$/, '.pdf');
assert.ok(fs.statSync(examPdf).size > 50000);
console.log('exam tool OK:', examPath, examPdf);

// ---- direct PDF converter + abort ------------------------------------------
const pdfDirect = await convertDocxToPdf(examPath, path.join(TMP, 'exam-direct.pdf'));
assert.equal(pdfDirect.backend, 'native');
assert.ok(pdfDirect.pageCount >= 1);
console.log('direct converter OK:', JSON.stringify(pdfDirect));

// ---- error path: unknown formula is reported clearly -----------------------
let failedClearly = false;
try {
  await runMathdoc({ action: 'paper', output: path.join(TMP, 'bad.docx'), blocks: [{ type: 'equation', source: String.raw`\unknowncommand{x}` }] });
} catch (e) {
  failedClearly = /unknowncommand|Unsupported command|blocks\[1\]/.test(e.message);
  console.log('expected error:', e.message.slice(0, 180));
}
assert.ok(failedClearly, 'unknown command must produce clear error');
assert.ok(!fs.existsSync(path.join(TMP, 'bad.docx')), 'failed generation should not leave a docx');

console.log('SMOKE_OK');
