// Runtime discovery and process bridge for dsh-math-doc (Windows).
// No external npm dependencies; uses only Node.js built-ins.
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PROJECT_ROOT = path.resolve(__dirname, '..');
const PY_CLI = path.join(PROJECT_ROOT, 'python', 'mathdoc_cli.py');

export class RuntimeError extends Error {
  constructor(message, details) {
    super(message);
    this.name = 'RuntimeError';
    this.details = details || {};
  }
}

export function dshHome() {
  return process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
}

function isFile(p) {
  try { return fs.statSync(p).isFile(); } catch { return false; }
}

function existing(candidates) {
  for (const c of candidates) if (c && isFile(c)) return path.resolve(c);
  return null;
}

export function findBundledPython() {
  const env = process.env.MATH_DOC_PYTHON || process.env.DSH_PYTHON;
  if (env && isFile(env)) return path.resolve(env);
  const roots = [];
  const rdir = path.join(dshHome(), 'dsh-runtimes');
  if (fs.existsSync(rdir)) {
    try {
      for (const name of fs.readdirSync(rdir)) roots.push(path.join(rdir, name));
    } catch { /* ignore */ }
  }
  roots.push(path.join(rdir, 'dsh-primary-runtime'));
  const candidates = [];
  for (const root of roots) {
    candidates.push(path.join(root, 'dependencies', 'python', 'python.exe'));
    candidates.push(path.join(root, 'dependencies', 'python', 'bin', 'python.exe'));
  }
  const found = existing(candidates);
  if (!found) {
    throw new RuntimeError('未找到 DSH 自带的 Python（需要 Windows 桌面版 DSH 运行时）。可设置 MATH_DOC_PYTHON 指定 python.exe。', { searched: candidates, dshHome: dshHome() });
  }
  return found;
}

export function findBundledNode() {
  const env = process.env.MATH_DOC_NODE;
  if (env && isFile(env)) return path.resolve(env);
  const py = findBundledPython();
  const deps = path.resolve(path.dirname(py), '..');
  const found = existing([
    path.join(deps, 'node', 'bin', 'node.exe'),
    path.join(deps, 'node', 'node.exe'),
  ]);
  if (!found) throw new RuntimeError('未找到 DSH 自带的 Node 运行时（node.exe）。');
  return found;
}

export function findLibreOfficeCli() {
  const env = process.env.MATH_DOC_LIBREOFFICE_CLI || process.env.DSH_LIBREOFFICE_CLI;
  if (env && isFile(env)) return path.resolve(env);
  const rawBases = [
    process.env.DSH_INSTALL_DIR,
    process.resourcesPath,
    process.execPath ? path.dirname(process.execPath) : null,
    process.cwd(),
  ].filter(Boolean);
  const bases = new Set();
  for (const raw of rawBases) {
    const b = path.resolve(raw);
    bases.add(b);
    bases.add(b.replace(/app\.asar/gi, 'app.asar.unpacked'));
    bases.add(path.join(b, 'resources'));
    bases.add(path.join(b, 'resources', 'app.asar.unpacked'));
    bases.add(path.join(b, 'app.asar.unpacked'));
  }
  const candidates = [];
  for (const b of bases) {
    candidates.push(path.join(b, 'dsh', 'node_modules', '@deepseek-ai', 'libreoffice-kit', 'lib', 'cli.js'));
    candidates.push(path.join(b, 'node_modules', '@deepseek-ai', 'libreoffice-kit', 'lib', 'cli.js'));
    candidates.push(path.join(b, '@deepseek-ai', 'libreoffice-kit', 'lib', 'cli.js'));
    // If b itself is .../@deepseek-ai/dsh, look at its sibling package.
    candidates.push(path.join(path.dirname(b), 'libreoffice-kit', 'lib', 'cli.js'));
    // If b is .../app.asar.unpacked/dsh/node_modules/@deepseek-ai/dsh, the sibling candidate above hits.
  }
  const found = existing(candidates);
  if (!found) {
    throw new RuntimeError('未找到 DSH 内置的 libreoffice-kit（无法把 DOCX 转 PDF）。可设置 MATH_DOC_LIBREOFFICE_CLI 指向其 lib\\cli.js。', { searched: [...new Set(candidates)].slice(0, 20) });
  }
  return found;
}

function runChild(command, args, { input, timeoutMs = 120000, label = 'process', signal } = {}) {
  return new Promise((resolve, reject) => {
    if (signal && signal.aborted) {
      reject(new RuntimeError(`${label} 已取消。`));
      return;
    }
    let child;
    try {
      child = spawn(command, args, { stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true });
    } catch (err) {
      reject(new RuntimeError(`无法启动 ${label}: ${err.message}`));
      return;
    }
    const out = [];
    const errout = [];
    let settled = false;
    let onAbort = null;
    const cleanup = () => {
      if (onAbort && signal) signal.removeEventListener('abort', onAbort);
    };
    const timer = setTimeout(() => {
      if (settled) return;
      cleanup();
      try { child.kill(); } catch { /* ignore */ }
      settled = true;
      reject(new RuntimeError(`${label} 超时（${Math.round(timeoutMs / 1000)} 秒）。`, { partialStdout: Buffer.concat(out).toString('utf8').slice(-2000), partialStderr: Buffer.concat(errout).toString('utf8').slice(-2000) }));
    }, timeoutMs);
    child.stdout.on('data', (d) => out.push(d));
    child.stderr.on('data', (d) => errout.push(d));
    child.on('error', (err) => {
      if (settled) return;
      settled = true; clearTimeout(timer);
      cleanup();
      reject(new RuntimeError(`启动 ${label} 失败: ${err.message}`, { command, args }));
    });
    child.on('close', (code) => {
      if (settled) return;
      settled = true; clearTimeout(timer);
      cleanup();
      resolve({ code, stdout: Buffer.concat(out).toString('utf8'), stderr: Buffer.concat(errout).toString('utf8') });
    });
    if (signal) {
      onAbort = () => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        try { child.kill(); } catch { /* ignore */ }
        reject(new RuntimeError(`${label} 已取消。`));
      };
      signal.addEventListener('abort', onAbort, { once: true });
    }
    if (input !== undefined) {
      child.stdin.on('error', () => { /* process may close early; captured via exit */ });
      child.stdin.write(input);
    }
    child.stdin.end();
  });
}

/** Send one request to the bundled Python document builder. */
export async function runMathdoc(request, { timeoutMs = 120000, debug = false, signal } = {}) {
  const python = findBundledPython();
  const args = ['-X', 'utf8', PY_CLI];
  if (debug) args.push('--debug');
  const res = await runChild(python, args, { input: JSON.stringify(request), timeoutMs, label: 'mathdoc Python', signal });
  let parsed = null;
  const text = (res.stdout || '').trim();
  if (text) {
    try { parsed = JSON.parse(text); } catch {
      throw new RuntimeError('mathdoc Python 返回了无法解析的输出。', { stdout: text.slice(-2000), stderr: res.stderr.slice(-2000), code: res.code });
    }
  }
  if (!parsed) {
    throw new RuntimeError('mathdoc Python 没有返回结果。', { stdout: res.stdout.slice(-2000), stderr: res.stderr.slice(-2000), code: res.code });
  }
  if (!parsed.ok || res.code !== 0) {
    throw new RuntimeError(parsed.error || `mathdoc Python 失败（退出码 ${res.code}）`, { stdout: res.stdout.slice(-2000), stderr: res.stderr.slice(-2000), code: res.code });
  }
  return parsed;
}

/** Convert an existing DOCX to PDF using DSH bundled Node + libreoffice-kit. */
export async function convertDocxToPdf(docxPath, pdfPath, { overwrite = true, timeoutMs = 180000, signal } = {}) {
  const absDocx = path.resolve(docxPath);
  if (!isFile(absDocx)) throw new RuntimeError(`DOCX 不存在: ${absDocx}`);
  const absPdf = path.resolve(pdfPath || (absDocx.slice(0, -5) + '.pdf'));
  if (path.extname(absPdf).toLowerCase() !== '.pdf') throw new RuntimeError('PDF 输出路径必须以 .pdf 结尾。');
  if (absPdf.toLowerCase() === absDocx.toLowerCase()) throw new RuntimeError('PDF 输出路径不能与 DOCX 相同。');
  fs.mkdirSync(path.dirname(absPdf), { recursive: true });
  if (fs.existsSync(absPdf)) {
    if (!overwrite) throw new RuntimeError(`PDF 已存在: ${absPdf}`);
    fs.rmSync(absPdf, { force: true });
  }
  const node = findBundledNode();
  const cli = findLibreOfficeCli();
  const res = await runChild(node, [cli, 'convert', '--input', absDocx, '--output', absPdf], { timeoutMs, label: 'LibreOffice converter', signal });
  let info = null;
  try { info = JSON.parse(res.stdout.trim().split(/\r?\n/).pop()); } catch { /* keep raw below */ }
  if (res.code !== 0 || !isFile(absPdf)) {
    throw new RuntimeError('LibreOffice 转换失败。', { code: res.code, stdout: res.stdout.slice(-2000), stderr: res.stderr.slice(-2000) });
  }
  return { pdf: absPdf, bytes: fs.statSync(absPdf).size, backend: info?.backend || null, pageCount: info?.pageCount ?? null, missingFonts: info?.missingFonts || [] };
}

export function runtimeInfo() {
  const info = { platform: process.platform, arch: process.arch, dshHome: dshHome() };
  for (const [k, fn] of [['python', findBundledPython], ['node', findBundledNode], ['libreofficeCli', findLibreOfficeCli]]) {
    try { info[k] = fn(); } catch (e) { info[k] = null; info[k + 'Error'] = e.message; }
  }
  return info;
}
