/* v1.8.0 五表重组测试：分层生成极值、样板公式口径、小数位 1/2、
   涂层判定、钢材强度两样式与牌号 HL 范围。 */
'use strict';
const assert = require('assert');
const C = require('../addon/js/calc.js');
let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok - ' + name); }

ok('分层生成：黑框极值正好出现、测区内接近', () => {
  for (let i = 0; i < 100; i++) {
    const r = C.generateData('rebound', 33, 47, 13, 6);
    assert.strictEqual(r.actualMin, 33);
    assert.strictEqual(r.actualMax, 47);
    assert.strictEqual(r.violations, 0, '校验应通过');
    /* 每测区 16 点极差远小于黑框全距 14（独立均匀时平均极差约 12） */
    let maxLeafRange = 0, sdSum = 0;
    for (let z = 0; z < 130; z++) {
      const leaf = r.rawValues.slice(z * 16, z * 16 + 16);
      maxLeafRange = Math.max(maxLeafRange, Math.max(...leaf) - Math.min(...leaf));
      const m = leaf.reduce((a, b) => a + b, 0) / 16;
      sdSum += Math.sqrt(leaf.reduce((a, b) => a + (b - m) ** 2, 0) / 16);
    }
    assert.ok(maxLeafRange <= 9, '测区极差 ' + maxLeafRange);
    assert.ok(sdSum / 130 < 2.2, '测区内平均标准差 ' + (sdSum / 130));
  }
  const b = C.generateData('brick', 23, 50, 10);
  assert.strictEqual(b.actualMin, 23); assert.strictEqual(b.actualMax, 50);
  const m = C.generateData('mortar', 16.5, 22, 12, 3);
  assert.strictEqual(m.actualMin, 17); assert.strictEqual(m.actualMax, 22);
});

ok('原 Excel 模式同一分层逻辑：模板结构极值正好出现', () => {
  C.TEMPLATES.forEach(t => {
    const total = C.rawCellCount(t);
    const g = C.generateValues(33, 47, total, null, t.structure);
    assert.strictEqual(g.values.length, total);
    assert.strictEqual(g.actualMin, 33, t.id);
    assert.strictEqual(g.actualMax, 47, t.id);
    assert.strictEqual(g.violations, 0, t.id);
  });
});

ok('样板口径：砖汇总（平均11.2/标准差1.58/变异0.14/标准值8.4/MU10）', () => {
  const zones = [14.22, 11.37, 10.93, 9.38, 10.34, 13.60, 9.55, 10.44, 11.41, 10.87];
  assert.deepStrictEqual(C.summarizeBrick(zones, 1),
    { avg: 11.2, sd: 1.58, cv: 0.14, std: 8.4, grade: 'MU10' });
});

ok('样板口径：砂浆推定=min(0.91×平均,1.18×最小)，测区<6取最小', () => {
  const zones = [2.27, 2.38, 2.45, 2.52, 2.55, 2.58, 2.62, 2.65, 2.70, 2.75, 2.80, 2.88];
  const s = C.summarizeMortar(zones, 1);
  assert.strictEqual(s.avg, 2.6);
  assert.strictEqual(s.min, 2.27);
  assert.strictEqual(s.est, 2.4);
  assert.strictEqual(C.summarizeMortar([2.27, 2.6, 2.9], 1).est, 2.27, '测区<6推定=最小');
});

ok('样板口径：混凝土推定=平均-1.645×标准差', () => {
  const strengths = [20.6, 21.5, 22.4, 23.0, 23.4, 23.8, 24.2, 24.8, 25.1, 25.2];
  const row = C.summarizeRebound(strengths, 1);
  assert.strictEqual(row[2], 20.6);
  assert.strictEqual(row[3], C.roundX(row[0] - 1.645 * row[1], 1));
  assert.ok(row[3] > row[2], '推定不再恒等于最小值');
});

ok('样板口径：里氏硬度样式B/A公式', () => {
  assert.deepStrictEqual(C.steelStyleB([348, 347, 339]), { lower: 343, upper: 493, est: 418 });
  assert.strictEqual(C.steelStyleAEst([452, 428, 435]), 503);
});

ok('涂层判定：每处≥设计85%且构件平均≥设计', () => {
  assert.strictEqual(C.coatingJudgment([100, 102, 98, 101, 99], 100, 100), true);
  assert.strictEqual(C.coatingJudgment([84, 110, 110, 110, 110], 104.8, 100), false, '一处低于85%');
  assert.strictEqual(C.coatingJudgment([95, 95, 95, 95, 95], 95, 100), false, '构件平均低于设计');
  for (let i = 0; i < 50; i++) {
    const r = C.generateData('coating', null, null, 5, null, null, { grade: 'Q355B', design: 100, decimals: 1 });
    assert.strictEqual(r.texts.length, 25);
    assert.strictEqual(r.headers.length, 6);
    assert.ok(/总体判定：合格/.test(r.summary.text), r.summary.text);
    for (let m = 0; m < 5; m++) {
      const avg = Number(r.texts[m * 5][5]);
      assert.ok(avg >= 100, '构件平均 ' + avg);
      for (let p = 0; p < 5; p++) {
        const pts = r.texts[m * 5 + p].slice(2, 5).map(Number);
        assert.ok(pts.every(v => Number.isInteger(v)));
        assert.ok(pts.reduce((a, b) => a + b, 0) / 3 >= 85, '每处平均');
      }
    }
  }
});

ok('钢材牌号合集与 HL 中心', () => {
  assert.deepStrictEqual(C.STEEL_GRADES.map(g => g.grade),
    ['Q235B', 'Q355B', 'Q355C', 'Q355D', 'Q390B', 'Q390C', 'Q390D', 'Q420B', 'Q420C', 'Q460C']);
  assert.ok(Math.abs(C.steelGrade('Q235B').hlCenter - 346) <= 1);
  assert.strictEqual(C.steelGrade('Q355B').hlCenter, 432);
  assert.throws(() => C.steelGrade('HRB400'), /未知钢材牌号/);
});

ok('钢材强度两样式：推定落在牌号抗拉范围内', () => {
  C.STEEL_GRADES.forEach(g => {
    ['A', 'B'].forEach(style => {
      for (let i = 0; i < 20; i++) {
        const r = C.generateData('steel', null, null, 5, null, null,
          { grade: g.grade, style, decimals: 1 });
        const estCol = style === 'B' ? 6 : 5;
        const ests = r.texts.map(row => row[estCol]).filter(v => v !== '').map(Number);
        assert.strictEqual(ests.length, 5);
        ests.forEach(e => assert.ok(e >= g.tensile[0] && e <= g.tensile[1],
          g.grade + ' 样式' + style + ' 推定 ' + e + ' 不在 ' + g.tensile));
        if (style === 'B') {
          r.texts.forEach(row => {
            assert.strictEqual(row[7], g.grade);
            assert.strictEqual(Number(row[5]) - Number(row[4]), 150, '上限=下限+150');
          });
        } else {
          assert.strictEqual(r.texts.length, 15);
          r.texts.forEach(row => assert.strictEqual(Number(row[4]) - Number(row[3]), 130, '最大=HLm+130'));
        }
      }
    });
  });
});

ok('小数位 1/2：五表最终结果按选择显示', () => {
  const cases = [
    ['rebound', [33, 47, 3, 6]], ['brick', [23, 50, 3]], ['mortar', [16.5, 22, 6, 3]],
    ['coating', [null, null, 2]], ['steel', [null, null, 2]],
  ];
  cases.forEach(([id, args]) => {
    const r1 = C.generateData(id, ...args, null, { decimals: 1 });
    const r2 = C.generateData(id, ...args, null, { decimals: 2 });
    const numCells = r => r.texts.flat().filter(v => /^-?\d+\.\d+$/.test(v));
    assert.ok(numCells(r1).length > 0 && numCells(r1).every(v => /^-?\d+\.\d$/.test(v)),
      id + ' 1位: ' + numCells(r1).slice(0, 4));
    assert.ok(numCells(r2).length > 0 && numCells(r2).every(v => /^-?\d+\.\d\d$/.test(v)),
      id + ' 2位: ' + numCells(r2).slice(0, 4));
    assert.ok(r1.summary && r1.summary.text.length > 0, id + ' 有汇总');
  });
});

ok('默认组数：混凝土13/砖10/砂浆12/涂层5/强度5', () => {
  assert.strictEqual(C.EMBED_TYPES.rebound.defaultGroups, 13);
  assert.strictEqual(C.EMBED_TYPES.brick.defaultGroups, 10);
  assert.strictEqual(C.EMBED_TYPES.mortar.defaultGroups, 12);
  assert.strictEqual(C.EMBED_TYPES.coating.defaultGroups, 5);
  assert.strictEqual(C.EMBED_TYPES.steel.defaultGroups, 5);
});

console.log(passed + ' calc five-table tests passed');
