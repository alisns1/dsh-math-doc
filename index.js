// dsh-math-doc — Host plugin for DeepSeek Harness (Windows desktop).
// Generates native-Word math papers/exams whose formulas are editable OMML,
// then exports searchable vector PDFs through DSH's bundled LibreOffice.
//
// Host-only: registers Agent tools. No browser/UI code, no third-party imports.
import { RuntimeError, convertDocxToPdf, runMathdoc, runtimeInfo } from './lib/runtime.js';

export const name = 'dsh-math-doc';
export const inject = ['tools'];

const TEXT_OUTPUT = {
  schema: { type: 'string' },
  render: (_args, value) => [{ type: 'text', text: String(value ?? '') }],
};

const formulaHelp = [
  'Inline math uses $...$ in paragraph text; display math goes in equation.source without $.',
  'Supported: \\frac \\dfrac \\sqrt \\sqrt[n], ^ _ , \\sum \\prod \\int \\oint and limits, \\lim_{...},',
  'Greek/symbols, \\bar \\overline \\hat \\vec, matrices, cases, aligned, \\boxed, \\overset, \\underset,',
  '\\binom (internal compatibility), domestic combination \\mathrm{C}_n^k or shorthand \\Cnk{n}{k}.',
  'Prefer domestic upright C notation in user-facing documents. Unknown commands raise a clear error.',
].join(' ');

function formatPdfNote(pdf) {
  if (!pdf) return '';
  const bits = [`PDF：${pdf.pdf}（${pdf.bytes} 字节`];
  if (pdf.pageCount != null) bits.push(`，${pdf.pageCount} 页`);
  if (pdf.backend) bits.push(`，${pdf.backend}`);
  bits.push('）');
  let s = bits.join('');
  const missing = (pdf.missingFonts || []).filter((x) => x && x !== 'Courier');
  if (missing.length) s += `\n字体提醒：转换器声明缺少 ${missing.join(', ')}；请打开预览检查，必要时改用已安装字体。`;
  return s;
}

async function buildDoc(args, action, signal) {
  if (!args || typeof args !== 'object') throw new Error('参数必须是对象。');
  const request = { ...args, action };
  delete request.export_pdf;
  delete request.pdf_path;
  const built = await runMathdoc(request, { signal });
  let pdf = null;
  if (args.export_pdf !== false) {
    pdf = await convertDocxToPdf(built.docx, args.pdf_path, { signal, overwrite: true });
  }
  return { built, pdf };
}

export function apply(ctx) {
  ctx.tools.register({
    name: 'mathdoc_paper',
    description: [
      '生成数学论文/课程论文/技术报告/数学大作业的原生 Word（.docx）并默认同时导出可搜索矢量 PDF。',
      '适用：有摘要关键词、编号公式、交叉引用、定理/定义/证明、三线表、参考文献的学术文档。',
      '输出文档使用真实 OMML 公式（Word 可编辑），不是截图；不需要手动操作 Word。',
      'Agent 应先组织好完整内容，再一次性调用本工具。output 必须是绝对 .docx 路径；默认导出同名 .pdf。',
      formulaHelp,
      '交叉引用：正文用 {{eq:label}}、{{thm:label}}、{{tab:label}}、{{fig:label}}，label 在对应块登记；支持前向引用。',
      'blocks 类型：heading{text,level?,label?}；paragraph{text,indent?,align?,...}；equation{source,label?,numbered?=true,boxed?,keep_with_next?}；',
      'theorem{kind="theorem|definition|lemma|corollary|proposition|example|remark|axiom",text,label?,title?}；proof{paragraphs:[...]或text,qed?=true}；',
      'figure{image(绝对路径),caption,label?,width_cm?}；table{rows:[[...]],caption?,label?,widths_cm?,header?}；references{items:[...]}；page_break{}。',
      '示例 equation.source: r"\\oint_C\\frac{e^{2z}}{z^2}\\,dz=2\\pi i"; 多行对齐: r"\\begin{aligned} a&=b\\\\ &=c\\end{aligned}"。',
      'boxed=true 仅支持块级且请设 numbered=false。export_pdf=false 可只生成 Word。',
    ].join('\n'),
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['output', 'blocks'],
      properties: {
        output: { type: 'string', description: '输出 .docx 的绝对路径（目录会自动创建，同名文件会被覆盖）' },
        title: { type: 'string', description: '论文标题；省略则从正文开始' },
        authors: { type: 'array', items: { type: 'string' }, description: '作者/占位名列表' },
        affiliation: { type: 'string', description: '单位或副标题行' },
        abstract: { type: 'string', description: '摘要，可含 $...$ 行内公式' },
        keywords: { type: 'string', description: '关键词，用分号分隔' },
        footer: { type: 'boolean', description: '是否显示页脚页码，默认 true' },
        blocks: {
          type: 'array',
          description: '按顺序排列的内容块；块内公式用 LaTeX 风格写法',
          items: {
            type: 'object',
            additionalProperties: true,
            required: ['type'],
            properties: {
              type: { type: 'string', enum: ['heading', 'paragraph', 'equation', 'theorem', 'proof', 'figure', 'table', 'references', 'page_break'] },
              text: { type: 'string' },
              source: { type: 'string' },
              items: { type: 'array', items: { type: 'string' } },
              label: { type: 'string' },
            },
          },
        },
        references: { type: 'array', items: { type: 'string' }, description: '可选：自动追加到文末的参考文献条目' },
        export_pdf: { type: 'boolean', description: '默认 true：同时用内置 LibreOffice 转 PDF' },
        pdf_path: { type: 'string', description: '可选：自定义 PDF 绝对路径；默认与 output 同目录同名 .pdf' },
      },
    },
    output: TEXT_OUTPUT,
    async execute(args, exec) {
      const { built, pdf } = await buildDoc(args, 'paper', exec?.signal);
      const lines = [
        `已生成数学论文 Word：${built.docx}（${built.bytes} 字节）`,
        `原生 OMML 公式 ${built.omml_count} 个（公式块 ${built.omml_para_count} 个），表格 ${built.tables} 张，普通段落 ${built.paragraphs} 段。`,
      ];
      if (pdf) lines.push(formatPdfNote(pdf));
      else lines.push('未导出 PDF（export_pdf=false）。');
      return lines.join('\n');
    },
  });

  ctx.tools.register({
    name: 'mathdoc_exam',
    description: [
      '生成数学试卷/复习卷/练习卷/小测的原生 Word（.docx）并默认同时导出可搜索矢量 PDF。',
      '适用：卷头姓名学号、选择题 A/B/C/D 网格、填空题、解答题带作答横线的试卷。题型用 $...$ 写行内公式，全部为原生 OMML。',
      'Agent 先编排完整试题，再一次调用。output 必须是绝对 .docx 路径；默认导出同名 .pdf。',
      formulaHelp,
      'sections:[{title,questions:[...]}]；question 类型：',
      'choice{type:"choice",stem,options:["...",...],cols?:4|2,score?,after?,font_size?}；普通题 {type:"question",stem,score?}；',
      '解答题 {type:"solution",stem,score?,answer_lines?:5,label?:"解："}（或 essay/calculation）；题号自动连续递增。',
      '填空题可直接写 r"设 $z=1+i$，则 $|z|=$________。"；公式末尾的 = 会自动正常显示，不会出现红色错误符。',
      '答案详解需要另建一份文档（可用 mathdoc_paper 承载解答）。',
    ].join('\n'),
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['title', 'output', 'sections'],
      properties: {
        output: { type: 'string', description: '输出 .docx 的绝对路径（同名覆盖）' },
        title: { type: 'string', description: '试卷标题' },
        subtitle: { type: 'string', description: '副标题，如考试范围/说明' },
        info: { type: 'string', description: '信息行：满分、时间、姓名/学号下划线等' },
        sections: {
          type: 'array',
          items: {
            type: 'object',
            additionalProperties: true,
            required: ['title', 'questions'],
            properties: {
              title: { type: 'string', description: '如：一、单项选择题（每小题 4 分，共 12 分）' },
              questions: { type: 'array', items: { type: 'object', additionalProperties: true, required: ['stem'] } },
            },
          },
        },
        export_pdf: { type: 'boolean', description: '默认 true：同时导出 PDF' },
        pdf_path: { type: 'string', description: '可选：自定义 PDF 绝对路径' },
      },
    },
    output: TEXT_OUTPUT,
    async execute(args, exec) {
      const { built, pdf } = await buildDoc(args, 'exam', exec?.signal);
      const lines = [
        `已生成数学试卷 Word：${built.docx}（${built.bytes} 字节）`,
        `原生 OMML 公式 ${built.omml_count} 个，排版/选项表格 ${built.tables} 张，总段落 ${built.paragraphs}。`,
      ];
      if (pdf) lines.push(formatPdfNote(pdf));
      else lines.push('未导出 PDF（export_pdf=false）。');
      return lines.join('\n');
    },
  });

  ctx.tools.register({
    name: 'mathdoc_check_formulas',
    description: '校验一组 LaTeX 风格公式能否被 mathdoc 解析为原生 OMML；返回逐条成功或具体语法错误。生成文档前可用于排查不支持的写法。',
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['formulas'],
      properties: {
        formulas: { type: 'array', items: { type: 'string' }, description: '待检查公式源码列表，不含外层 $' },
      },
    },
    output: TEXT_OUTPUT,
    async execute(args, exec) {
      const res = await runMathdoc({ action: 'check', formulas: args.formulas }, { signal: exec?.signal });
      const lines = (res.results || []).map((r, i) => r.ok ? `${i + 1}. OK` : `${i + 1}. 错误：${r.error}`);
      if (res.all_ok) return `全部 ${lines.length} 条公式可解析为原生 OMML。\n` + lines.join('\n');
      return `有公式无法解析，请修改后重试。\n` + lines.join('\n');
    },
  });

  ctx.tools.register({
    name: 'mathdoc_status',
    description: '检查 dsh-math-doc 是否能找到 DSH 自带 Python（python-docx/lxml）、Node 与 libreoffice-kit PDF 转换器；生成失败时可先调用诊断。',
    parameters: { type: 'object', additionalProperties: false, properties: {} },
    output: TEXT_OUTPUT,
    async execute(_args, exec) {
      if (exec?.signal?.aborted) throw new RuntimeError('操作已取消。');
      const info = runtimeInfo();
      const lines = [`平台：${info.platform} ${info.arch}`, `DSH_HOME：${info.dshHome}`];
      for (const [key, label] of [['python', 'Python'], ['node', 'Node'], ['libreofficeCli', 'LibreOffice CLI']]) {
        lines.push(info[key] ? `${label}：${info[key]}` : `${label}：未找到 — ${info[key + 'Error'] || '未知原因'}`);
      }
      return lines.join('\n');
    },
  });
}

export default { name, inject, apply };
