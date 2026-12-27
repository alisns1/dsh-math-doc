// Privacy scan for files intended for publication (dsh-math-doc).
// Usage: node tests/privacy-scan.mjs
// Optional local-only extra terms: set MATH_DOC_PRIVATE_TERMS="term1,term2" (never stored in repo).
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const IGNORE_DIRS = new Set(['node_modules', '.git', '.tmp', '__pycache__']);
const TEXT_EXT = new Set(['.js', '.mjs', '.cjs', '.py', '.json', '.md', '.txt', '.yml', '.yaml', '.svg', '.html', '.gitignore']);
const files = [];
(function walk(dir) {
  for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
    if (ent.isDirectory()) {
      if (!IGNORE_DIRS.has(ent.name)) walk(path.join(dir, ent.name));
    } else if (TEXT_EXT.has(path.extname(ent.name).toLowerCase()) || ent.name === '.gitignore') {
      files.push(path.join(dir, ent.name));
    }
  }
})(ROOT);

const username = os.userInfo().username;
const home = os.homedir();
const terms = new Set();
if (username && username.length >= 3) terms.add(username);
if (home) terms.add(home);
for (const extra of (process.env.MATH_DOC_PRIVATE_TERMS || '').split(',').map((s) => s.trim()).filter(Boolean)) terms.add(extra);

const dynamicPatterns = [
  { name: 'Windows personal user path', re: /[A-Za-z]:[\\/]+Users[\\/]+(?!%|<|\$|xxxxxxxx)[^\\/\s"'`]+/gi },
  { name: 'UNC/roaming personal path', re: /[A-Za-z]:[\\/]+(?:Users|Documents and Settings)[\\/]/gi },
];
// Remove our own expected synthetic test words before scanning? They are not sensitive.
let hits = 0;
for (const file of files) {
  const text = fs.readFileSync(file, 'utf8');
  const lines = text.split(/\r?\n/);
  for (const term of terms) {
    if (!term) continue;
    const lower = term.toLowerCase();
    lines.forEach((line, i) => {
      if (line.toLowerCase().includes(lower)) {
        // docs preview filenames or dynamic variable names are fine; report everything for manual review
        console.log(`HIT term: ${path.relative(ROOT, file)}:${i + 1}: ${line.trim().slice(0, 180)}`);
        hits++;
      }
    });
  }
  for (const p of dynamicPatterns) {
    p.re.lastIndex = 0;
    let m;
    while ((m = p.re.exec(text))) {
      hits++;
      console.log(`HIT pattern (${p.name}): ${path.relative(ROOT, file)}: ${m[0]}`);
      if (hits > 40) break;
    }
  }
}
console.log(`scanned_files=${files.length} dynamic_terms=${terms.size} hits=${hits}`);
process.exit(hits ? 1 : 0);
