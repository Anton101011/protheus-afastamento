// node tests/test_overlap.mjs — 日期区间重叠判断（从模板里取 ymd 和比较式，假数据）
import { readFileSync } from 'node:fs';
import assert from 'node:assert';
const tpl = readFileSync(new URL('../afast_template.js', import.meta.url), 'utf8');
const ymdSrc = /const ymd = (.*?);   \/\//.exec(tpl)[1];
const ymd = eval(ymdSrc);
const ovSrc = /const ov = \[\.\.\.seen\].find\((.*?)\);\r?\n/.exec(tpl)[1];
const ovFn = (d) => eval(ovSrc);
const seen = new Map([['001', { aus: '004', dt: '12/04/2026', fim: '12/06/2026' }], ['002', { aus: '', dt: ' / / ', fim: ' / / ' }], ['003', { aus: '004', dt: '11/10/2026', fim: ' / / ' }]]);
const hit = (ini, fim) => [...seen].find(ovFn({ ini, fim }))?.[0];
assert.equal(ymd('12/04/2026'), '2026-12-04');
assert.equal(hit('2026-12-05', '2026-12-06'), '001');   // 截图里的情况
assert.equal(hit('2026-12-06', '2026-12-08'), '001');   // 边界当天也算重叠
assert.equal(hit('2026-12-07', '2026-12-09'), undefined);
assert.equal(hit('2026-12-01', '2026-12-03'), undefined);
assert.equal(hit('2026-11-10', '2026-11-10'), '003');   // 结束日空 → 按开始日一天
assert.equal(hit('2026-11-11', '2026-11-12'), undefined);
console.log('overlap ok');
