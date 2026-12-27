// Spawn-free Host registration / runtime discovery checks.
// Runs even inside the DSH agent tool sandbox where Node child_process is blocked.
import assert from 'node:assert/strict';
import { runtimeInfo } from '../lib/runtime.js';
import plugin, { apply, inject, name } from '../index.js';

assert.equal(name, 'dsh-math-doc');
assert.deepEqual(inject, ['tools']);
assert.equal(typeof plugin.apply, 'function');

const tools = new Map();
apply({ tools: { register(def) { tools.set(def.name, def); return () => tools.delete(def.name); } } });
assert.deepEqual([...tools.keys()].sort(), ['mathdoc_check_formulas', 'mathdoc_exam', 'mathdoc_paper', 'mathdoc_status']);
for (const def of tools.values()) {
  assert.equal(typeof def.execute, 'function');
  assert.equal(def.parameters.type, 'object');
  assert.equal(def.output.schema.type, 'string');
  assert.deepEqual(def.output.render({}, 'hello'), [{ type: 'text', text: 'hello' }]);
  assert.ok(def.description.length > 20);
}
const paper = tools.get('mathdoc_paper');
assert.ok(paper.parameters.required.includes('output') && paper.parameters.required.includes('blocks'));
const exam = tools.get('mathdoc_exam');
assert.ok(exam.parameters.required.includes('title') && exam.parameters.required.includes('sections'));
assert.ok(exam.description.includes('answer_lines'));

const info = runtimeInfo();
assert.equal(info.platform, 'win32');
assert.match(info.python, /python\.exe$/i);
assert.match(info.node, /node\.exe$/i);
assert.match(info.libreofficeCli, /cli\.js$/i);

const status = await tools.get('mathdoc_status').execute({}, {});
assert.match(status, /Python：.*python\.exe/i);
assert.match(status, /LibreOffice CLI：.*cli\.js/i);
const ac = new AbortController();
ac.abort();
await assert.rejects(() => tools.get('mathdoc_status').execute({}, { signal: ac.signal }), /取消/);
console.log('UNIT_OK tools=' + [...tools.keys()].join(','));
