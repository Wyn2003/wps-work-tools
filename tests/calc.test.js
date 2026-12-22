/* 计算表模式核心逻辑测试：模板识别 / 原始区与红框范围 / 端点保证 / TSV 格式化 */
'use strict';
const assert = require('assert');
const calc = require('../addon/js/calc.js');
let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok - ' + name); }

const labels = {
  '回弹计算': { Y1: '平均值汇总', AD2: '实测最低', AD3: '实测最高' },
  '烧结砖': { N4: '实测最低数据', N5: '实测最高数据' },
  '多孔砖': { N4: '实测最低数据', N5: '实测最高数据' },
  'Sheet1': { V8: '实测最低数据', V11: '一键碳化深度' },
};
const labelAt = (sheet) => (a) => (labels[sheet] || {})[a];

ok('识别三个模板', () => {
  assert.strictEqual(calc.identify('回弹计算', labelAt('回弹计算')).template.id, 'rebound');
  assert.strictEqual(calc.identify('烧结砖', labelAt('烧结砖')).template.id, 'brick');
  assert.strictEqual(calc.identify('多孔砖', labelAt('多孔砖')).template.id, 'brick');
  assert.strictEqual(calc.identify('Sheet1', labelAt('Sheet1')).template.id, 'mortar');
});

ok('烧结普通砖不识别并提示切换', () => {
  const r = calc.identify('烧结普通砖', () => null);
  assert.strictEqual(r.template, null);
  assert.ok(/烧结砖.*多孔砖/.test(r.hint), r.hint);
});

ok('空白 Sheet1（标签全缺失）按未识别提示，不误报结构被改', () => {
  const r = calc.identify('Sheet1', () => null);
  assert.strictEqual(r.template, null);
  assert.ok(/当前工作表不是已识别的计算表/.test(r.hint), r.hint);
  assert.ok(/打开原来的计算表文件（回弹计算 \/ 烧结砖 \/ 多孔砖 \/ 砂浆第三表）/.test(r.hint), r.hint);
  assert.ok(!/结构已被改动|像“/.test(r.hint), r.hint);
  /* 工作表名命中但标签全是别的内容，同样按普通/空白表提示 */
  const r2 = calc.identify('回弹计算', () => '别的');
  assert.strictEqual(r2.template, null);
  assert.ok(/不是已识别的计算表/.test(r2.hint) && !/结构已被改动/.test(r2.hint), r2.hint);
  const r3 = calc.identify('普通表', () => null);
  assert.strictEqual(r3.template, null);
  assert.ok(/不是已识别的计算表/.test(r3.hint), r3.hint);
});

ok('部分标签命中仍警告结构可能被改并拒绝识别', () => {
  /* 第三表只命中一个标签 */
  const r = calc.identify('Sheet1', (a) => (a === 'V8' ? '实测最低数据' : null));
  assert.strictEqual(r.template, null);
  assert.ok(/关键标签对不上（可能表格结构已被改动）/.test(r.hint), r.hint);
  /* 回弹表命中两个、缺一个 */
  const r2 = calc.identify('回弹计算', (a) => ({ Y1: '平均值汇总', AD2: '实测最低' })[a]);
  assert.strictEqual(r2.template, null);
  assert.ok(/结构已被改动/.test(r2.hint), r2.hint);
});

ok('原始区格数与范围', () => {
  const [rebound, brick, mortar] = calc.TEMPLATES;
  assert.strictEqual(calc.rawCellCount(rebound), 2080);
  assert.strictEqual(rebound.rawBlocks.length, 13);
  assert.strictEqual(rebound.rawBlocks[0].addr, 'H23:W32');
  assert.strictEqual(rebound.rawBlocks[12].addr, 'H227:W236');
  assert.strictEqual(calc.rawCellCount(brick), 500);
  assert.strictEqual(brick.rawBlocks[0].addr, 'C2:G101');
  assert.strictEqual(calc.rawCellCount(mortar), 2160);
  assert.strictEqual(mortar.rawBlocks.length, 36);
  assert.strictEqual(mortar.rawBlocks[0].addr, 'C24:N28');
  assert.strictEqual(mortar.rawBlocks[35].addr, 'C304:N308');
});

ok('红框取行', () => {
  const [rebound, brick, mortar] = calc.TEMPLATES;
  assert.strictEqual(rebound.redRows.length, 13);
  assert.deepStrictEqual(rebound.redRows[0], ['Y3', 'Z3', 'AA3', 'AB3']);
  assert.deepStrictEqual(rebound.redRows[12], ['Y15', 'Z15', 'AA15', 'AB15']);
  assert.strictEqual(brick.redRows.length, 10);
  assert.deepStrictEqual(brick.redRows.map(r => r[0]),
    ['J2', 'J12', 'J22', 'J32', 'J42', 'J52', 'J62', 'J72', 'J82', 'J92']);
  assert.deepStrictEqual(brick.redRows[9], ['J92', 'K92', 'L92']);
  assert.strictEqual(mortar.redRows.length, 36);
  assert.deepStrictEqual(mortar.redRows[0], ['P2', 'Q2']);
  assert.deepStrictEqual(mortar.redRows[17], ['P19', 'Q19']);
  assert.deepStrictEqual(mortar.redRows[18], ['S2', 'T2']);
  assert.deepStrictEqual(mortar.redRows[35], ['S19', 'T19']);
});

ok('端点保证：实际最低/最高正好等于黑框', () => {
  for (let i = 0; i < 200; i++) {
    const g = calc.generateValues(33, 47, 2080);
    assert.strictEqual(g.actualMin, 33);
    assert.strictEqual(g.actualMax, 47);
    assert.ok(g.values.every(v => Number.isInteger(v) && v >= 33 && v <= 47));
  }
  /* 非整数黑框：等于四舍五入端点（表三 16.5→17） */
  for (let i = 0; i < 200; i++) {
    const g = calc.generateValues(16.5, 22, 2160);
    assert.strictEqual(g.actualMin, 17);
    assert.strictEqual(g.actualMax, 22);
  }
  /* rng 极端值也不越界、端点仍出现 */
  const g0 = calc.generateValues(23, 50, 500, () => 0);
  assert.strictEqual(g0.actualMin, 23); assert.strictEqual(g0.actualMax, 50);
  const g1 = calc.generateValues(23, 50, 500, () => 0.9999999);
  assert.strictEqual(g1.actualMin, 23); assert.strictEqual(g1.actualMax, 50);
});

ok('校验最低<最高', () => {
  assert.throws(() => calc.generateValues(47, 33, 100), /最低必须小于/);
  assert.throws(() => calc.generateValues(33, 33, 100), /最低必须小于/);
  assert.throws(() => calc.generateValues('x', 33, 100), /必须是数字/);
});

ok('splitBlocks 切分正确', () => {
  const brick = calc.TEMPLATES[1];
  const values = Array.from({ length: 500 }, (_, i) => i);
  const parts = calc.splitBlocks(brick, values);
  assert.strictEqual(parts.length, 1);
  assert.strictEqual(parts[0].grid.length, 100);
  assert.deepStrictEqual(parts[0].grid[0], [0, 1, 2, 3, 4]);
  assert.deepStrictEqual(parts[0].grid[99], [495, 496, 497, 498, 499]);
  const rebound = calc.TEMPLATES[0];
  const rp = calc.splitBlocks(rebound, Array.from({ length: 2080 }, (_, i) => i));
  assert.strictEqual(rp.length, 13);
  assert.strictEqual(rp[1].grid[0][0], 160);
});

ok('TSV 格式化：小数位/制表符/换行', () => {
  const out = calc.rowsToTSV([[39.64, 1.234, 23.7, 23.74], [40, 0.5, 24.25, 24.25]], [1, 2, 1, 1]);
  assert.strictEqual(out.bad.length, 0);
  assert.strictEqual(out.tsv, '39.6\t1.23\t23.7\t23.7\r\n40.0\t0.50\t24.3\t24.3');
});

ok('TSV 错误值/空值检出', () => {
  const out = calc.rowsToTSV([[1.2, '#DIV/0!'], [null, ''], ['#NAME?', 2.345]], [2, 2]);
  assert.strictEqual(out.bad.length, 4);
  assert.deepStrictEqual(out.bad.map(b => [b.row, b.col]), [[1, 2], [2, 1], [2, 2], [3, 1]]);
  assert.strictEqual(out.tsv.split('\r\n')[2], '\t2.35'); /* 2.345 四舍五入浮点按 toFixed */
  assert.strictEqual(calc.formatValue(-0.001, 2), '0.00');
  assert.strictEqual(calc.formatValue('3.5', 2), '3.50');
});

console.log(passed + ' calc tests passed');
