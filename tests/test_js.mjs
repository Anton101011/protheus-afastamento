// node tests/test_js.mjs — 在假的浏览器环境里加载脚本，检查语言、旧状态转换和 json()
import { readFileSync } from 'node:fs';
import assert from 'node:assert';
const tpl = readFileSync(new URL('../afast_template.js', import.meta.url), 'utf8');
for (const lang of ['zh', 'en', 'pt']) {
  const store = { afast_results: JSON.stringify({ 2: { r: 2, reg: '000101', nome: 'A', status: '成功', det: 'x' }, 3: { r: 3, status: '失败', det: 'y' } }),
    afast_check: JSON.stringify({ 3: { st: '❌没录', det: 'z' } }) };
  const logs = [];
  globalThis.window = {};
  globalThis.localStorage = { getItem: (k) => store[k] ?? null, setItem: (k, v) => { store[k] = v; } };
  const realLog = console.log; console.log = (...a) => logs.push(a.join(' '));
  const js = tpl.replace('/*__DATA__*/[]', JSON.stringify([{ r: 2, lote: 1, reg: '000101', nome: 'A', aus: '004', ini: '2026-11-28', fim: '2026-12-01', dias: 4, cid: '' }, { r: 3, lote: 1, reg: '000102', nome: 'B', aus: '004', ini: '2026-11-20', fim: '2026-11-20', dias: 1, cid: '' }]))
    .replace('/*__LANG__*/zh', lang);
  new Function(js)();
  console.log = realLog;
  const o = JSON.parse(window.__a.json());
  assert.equal(o.results[2].status, 'ok'); assert.equal(o.results[3].status, 'fail'); assert.equal(o.check[3].st, 'missing');
  assert.equal(JSON.parse(store.afast_results)[2].status, 'ok');
  const want = { zh: '已加载', en: 'loaded', pt: 'carregado' }[lang];
  assert.ok(logs.some((l) => l.includes(want)), logs.join('\n'));
  const rep = window.__a.report();
  assert.ok(rep.includes({ zh: '✅ 成功', en: '✅ Done', pt: '✅ Lançado' }[lang]), rep);
  console.log('ok', lang);
}
