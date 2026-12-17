// node tests/test_ns.mjs — 多窗口：存储名带后缀；json()/summary() 只含这份脚本自己的行
import { readFileSync } from 'node:fs';
import assert from 'node:assert';
const tpl = readFileSync(new URL('../afast_template.js', import.meta.url), 'utf8');
const rec = (r) => ({ r, lote: 1, reg: String(r).padStart(6, '0'), nome: 'N' + r, aus: '004', ini: '2026-11-01', fim: '2026-11-01', dias: 1, cid: '' });
const store = { afast_results_w2: JSON.stringify({ 5: { r: 5, status: 'ok', det: 'mine' }, 99: { r: 99, status: 'fail', det: 'other batch' } }),
  afast_results: JSON.stringify({ 5: { r: 5, status: 'fail', det: 'default store must not be read' } }) };
globalThis.window = {};
globalThis.localStorage = { getItem: (k) => store[k] ?? null, setItem: (k, v) => { store[k] = v; } };
const logs = []; const realLog = console.log; console.log = (...a) => logs.push(a.join(' '));
new Function(tpl.replace('/*__DATA__*/[]', JSON.stringify([rec(5), rec(6)])).replace('/*__LANG__*/zh', 'en').replace("'/*__NS__*/'", "'_w2'"))();
const c = window.__a.summary();
console.log = realLog;
const o = JSON.parse(window.__a.json());
assert.equal(o.ns, '_w2');
assert.deepEqual(Object.keys(o.results), ['5']);                 // 第 99 行不是这份的 → 不导出
assert.equal(o.results[5].det, 'mine');                           // 读的是 _w2，不是默认存储
assert.deepEqual(c, { '✅ Done': 1 });                             // 汇总不混进别的批次
assert.ok(!logs.join('\n').includes('other batch'));
assert.ok('afast_check_w2' in store);
assert.equal(JSON.parse(store.afast_results).r, undefined);       // 默认存储没被改写
assert.equal(JSON.parse(store.afast_results)[5].det, 'default store must not be read');
console.log('ns ok');

// 第二轮重试只挑偶发失败：Confirm 没反应 / 回读不对 → 重试；弹窗 Help / 选行 br_ / CID → 不重试
const m = tpl.match(/const again = \(d\) => (.+);\r?\n/);
assert.ok(m, 'again() not found');
const again = (det, status = 'fail') => new Function('results', 'd', `return ${m[1]};`)({ 1: { status, det } }, { r: 1 });
assert.equal(again('点 Confirm 后 60 秒维护页还没关，也没看到保存成功提示'), true);
assert.equal(again('Leave Dt. 写入后显示「/ /」，不是预期的 11/27/2026'), true);
assert.equal(again('Confirm 后出现不认识的弹窗：Help: WARNING Problem: dismissal'), false);
assert.equal(again('排除紫色后剩 0 行：0192 br_pink_mdi'), false);
assert.equal(again('CID U109 直接输入也没成功'), false);
assert.equal(again('whatever', 'ok'), false);
console.log('retry filter ok');
