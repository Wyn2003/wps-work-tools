/* 内嵌计算表引擎测试（v1.8.0 五表）：公式手算样例、回弹换算与样本缓存对吻合、
   分层生成端点保证、组数可调、三种填入方式展开与空间不足拒绝。 */
'use strict';
const assert = require('assert');
const C = require('../addon/js/calc.js');
let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok - ' + name); }
const fill = (n, v) => new Array(n).fill(v);

ok('回弹换算与样本缓存值吻合（13 组 AA/AB 对）', () => {
  /* 样本 -A-04300077.xls 回弹计算表每组首测区缓存的平均回弹修正值 AA 与强度换算值 AB */
  const pairs = [[39.5, 24.3], [40.9, 26.1], [41, 26.2], [41, 26.2], [42.7, 28.4],
    [39.7, 24.5], [38.8, 23.5], [40.8, 26], [38.8, 23.5], [42.8, 28.6],
    [38.2, 22.7], [40.6, 25.7], [37.2, 21.5]];
  pairs.forEach(([rm, exp]) => assert.strictEqual(C.reboundStrength(rm), exp, 'Rm=' + rm));
  assert.strictEqual(C.reboundStrength(24), 10.1, '表首');
  assert.strictEqual(C.reboundStrength(60), 56.4, '表尾');
  assert.strictEqual(C.reboundStrength(39.2), 24, '原表笔误 25.0 已修正为 24.0');
});

ok('回弹单组：去3最大3最小、汇总公式', () => {
  /* 10 个测区原始值全为 40：Rm=40，换算查表 40.0 -> 25.0（表值） */
  const row = C.computeGroup('rebound', fill(160, 40));
  assert.deepStrictEqual(row, [25, 0, 25, 25]);
  /* 测区内含极端值应被去掉：1..16 中间 10 个为 4..13，平均 8.5 */
  const pts = []; for (let i = 1; i <= 16; i++) pts.push(i);
  const raw = []; for (let i = 0; i < 10; i++) raw.push(...pts);
  const row2 = C.computeGroup('rebound', raw);
  assert.strictEqual(row2[2], C.reboundStrength(8.5));
  assert.strictEqual(row2[3], C.roundX(row2[0] - 1.645 * row2[1], 1), '推定=平均-1.645×标准差（样板公式）');
  /* 测区少于 10 个时推定取最小值 */
  assert.deepStrictEqual(C.summarizeRebound([20, 22, 21], 1), [21, 1, 20, 20]);
});

ok('砖单组手算：H=36.5 -> I=11.47', () => {
  assert.deepStrictEqual(C.computeGroup('brick', fill(50, 36.5)), [11.47, 11.47, 11.47], '测区/最小/最大');
  /* 测位平均不同：5 个测位 H=30（I=5.75）、5 个 H=40（I=15.25） */
  const raw = [...fill(25, 30), ...fill(25, 40)];
  assert.deepStrictEqual(C.computeGroup('brick', raw), [10.5, 5.75, 15.25], '测区强度在前');
});

ok('砂浆单测区手算：P=19 三种碳化分支', () => {
  assert.deepStrictEqual(C.computeGroup('mortar', fill(60, 19), 3), [2.54, 2.54, 2.54]);
  assert.deepStrictEqual(C.computeGroup('mortar', fill(60, 19), 1), [5.13, 5.13, 5.13]);
  assert.deepStrictEqual(C.computeGroup('mortar', fill(60, 19), 2), [3.74, 3.74, 3.74]);
  /* 去最大最小：测位值 1..12，中间 10 个平均 6.5 */
  const pts = []; for (let i = 1; i <= 12; i++) pts.push(i);
  const raw = []; for (let i = 0; i < 5; i++) raw.push(...pts);
  const exp = Math.round(Math.pow(6.5, 3.6) * 6.34e-5 * 100) / 100;
  assert.deepStrictEqual(C.computeGroup('mortar', raw, 3), [exp, exp, exp]);
});

ok('生成：组数可调、端点保证、行列与格式', () => {
  const r = C.generateData('rebound', 33, 47, 5);
  assert.strictEqual(r.texts.length, 5);
  assert.strictEqual(r.texts[0].length, 4);
  assert.strictEqual(r.actualMin, 33);
  assert.strictEqual(r.actualMax, 47);
  assert.strictEqual(r.rawCount, 800);
  assert.ok(/^\d+\.\d$/.test(r.texts[0][0]) && /^\d+\.\d$/.test(r.texts[0][1]), '默认保留1位: ' + r.texts[0].join(','));
  const r2 = C.generateData('rebound', 33, 47, 5, 6, null, { decimals: 2 });
  assert.ok(r2.texts.every(row => row.every(v => /^\d+\.\d\d$/.test(v))), '保留2位: ' + r2.texts[0].join(','));
  const m = C.generateData('mortar', 16.5, 22, 12, 3);
  assert.strictEqual(m.texts.length, 12);
  assert.strictEqual(m.texts[0].length, 3, '测区强度/最小/最大');
  assert.strictEqual(m.actualMin, 17, '非整数黑框端点取四舍五入');
  assert.strictEqual(m.actualMax, 22);
  const b = C.generateData('brick', 23, 50, 1);
  assert.strictEqual(b.texts.length, 1);
  assert.throws(() => C.generateData('brick', 23, 50, 0), /测区数/);
  assert.throws(() => C.generateData('brick', 23, 50, 201), /测区数/);
  assert.throws(() => C.generateData('mortar', 16.5, 22, 3, -1), /碳化/);
  assert.throws(() => C.generateData('brick', 50, 50, 3), /最低必须小于/);
});

ok('填入规划：按行列 / 一行 / 一列展开', () => {
  const texts = [['1', '2'], ['3', '4'], ['5', '6']];
  const g = C.planFill(texts, 'grid', 3, 2);
  assert.strictEqual(g.ok, true);
  assert.deepStrictEqual(g.cells.map(c => [c.dr, c.dc, c.text]),
    [[0, 0, '1'], [0, 1, '2'], [1, 0, '3'], [1, 1, '4'], [2, 0, '5'], [2, 1, '6']]);
  const r = C.planFill(texts, 'row', 1, 6);
  assert.deepStrictEqual(r.cells.map(c => [c.dr, c.dc, c.text]),
    [[0, 0, '1'], [0, 1, '2'], [0, 2, '3'], [0, 3, '4'], [0, 4, '5'], [0, 5, '6']]);
  const c = C.planFill(texts, 'col', 6, 1);
  assert.deepStrictEqual(c.cells.map(x => [x.dr, x.dc, x.text]),
    [[0, 0, '1'], [1, 0, '2'], [2, 0, '3'], [3, 0, '4'], [4, 0, '5'], [5, 0, '6']]);
});

ok('填入规划：空间不足拒绝并说明差几格', () => {
  const texts = [['1', '2'], ['3', '4'], ['5', '6']];
  const g = C.planFill(texts, 'grid', 2, 2);
  assert.strictEqual(g.ok, false);
  assert.ok(/需要 3 行 × 2 列.*只剩 2 行 × 2 列.*未填入/.test(g.message), g.message);
  const r = C.planFill(texts, 'row', 5, 4);
  assert.strictEqual(r.ok, false);
  assert.strictEqual(r.lack, 2);
  assert.ok(/需要 6 格.*只剩 4 格.*还差 2 格/.test(r.message), r.message);
  const c = C.planFill(texts, 'col', 4, 5);
  assert.strictEqual(c.ok, false);
  assert.strictEqual(c.lack, 2);
  assert.ok(/填入一列需要 6 格/.test(c.message), c.message);
});

console.log(passed + ' calc engine tests passed');
