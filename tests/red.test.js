/* 标红替换核心逻辑单元测试 */
'use strict';
const assert = require('assert');
const R = require('../addon/js/red.js');
let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok - ' + name); }

ok('纯红判定：只认 255', () => {
  assert.strictEqual(R.isPureRed(255), true);
  assert.strictEqual(R.isPureRed(0), false);          /* 黑 */
  assert.strictEqual(R.isPureRed(192), false);        /* 深红 0xC00000 的 BGR 值类 */
  assert.strictEqual(R.isPureRed(16711680), false);   /* 蓝 */
  assert.strictEqual(R.isPureRed(9999999), false);    /* wdUndefined */
  assert.strictEqual(R.isPureRed(null), false);
  assert.strictEqual(R.isPureRed(undefined), false);
});

ok('连续纯红成段，非红断开', () => {
  const segs = R.segmentsFromRuns([
    { text: '甲方：', start: 0, red: false },
    { text: '张', start: 3, red: true },
    { text: '三', start: 4, red: true },
    { text: '，金额', start: 5, red: false },
    { text: '100', start: 8, red: true },
    { text: '元', start: 11, red: false },
  ]);
  assert.deepStrictEqual(segs.map(s => [s.text, s.start, s.end]),
    [['张三', 3, 5], ['100', 8, 11]]);
});

ok('控制字符断开分段：段落标记/制表符/单元格标记/手动换行', () => {
  const segs = R.segmentsFromRuns([
    { text: '张三\r李四\t王五\x07赵六\x0b钱七', start: 0, red: true },
  ]);
  assert.deepStrictEqual(segs.map(s => s.text), ['张三', '李四', '王五', '赵六', '钱七']);
  assert.strictEqual(segs[1].start, 3);
  assert.strictEqual(segs[2].start, 6);
});

ok('段首尾空格不计入原文，偏移修正；纯空格段丢弃', () => {
  const segs = R.segmentsFromRuns([
    { text: '  项目 名称　', start: 10, red: true },
    { text: '，', start: 17, red: false },
    { text: '   ', start: 18, red: true },
  ]);
  assert.strictEqual(segs.length, 1);
  assert.strictEqual(segs[0].text, '项目 名称');
  assert.strictEqual(segs[0].start, 12);
  assert.strictEqual(segs[0].end, 17);
});

ok('不相邻的纯红 run 不合并（中间隔着非红或偏移跳跃）', () => {
  const segs = R.segmentsFromRuns([
    { text: '张', start: 0, red: true },
    { text: '三', start: 5, red: true }, /* 偏移不连续 */
  ]);
  assert.deepStrictEqual(segs.map(s => s.text), ['张', '三']);
});

ok('相同内容归一类，按首次出现顺序，保留每处偏移', () => {
  const classes = R.groupSegments([
    { text: '张三', start: 3, end: 5 },
    { text: '李四', start: 10, end: 12 },
    { text: '张三', start: 20, end: 22 },
    { text: '张三', start: 30, end: 32 },
    { text: '李四', start: 40, end: 42 },
  ]);
  assert.deepStrictEqual(classes.map(c => c.text), ['张三', '李四']);
  assert.strictEqual(classes[0].occurrences.length, 3);
  assert.strictEqual(classes[1].occurrences.length, 2);
  assert.deepStrictEqual(classes[0].occurrences.map(o => o.start), [3, 20, 30]);
});

ok('替换计划：留空跳过、相同跳过、jobs 从后往前', () => {
  const classes = R.groupSegments([
    { text: '张三', start: 3, end: 5 },
    { text: '李四', start: 10, end: 12 },
    { text: '张三', start: 20, end: 22 },
    { text: '王五', start: 30, end: 32 },
  ]);
  const plan = R.planReplacements(classes, ['赵六', '', '王五']);
  /* inputs 与 classes 对齐：张三->赵六，李四留空，王五->王五相同 */
  assert.strictEqual(plan.classCount, 1);
  assert.strictEqual(plan.occurrenceCount, 2);
  assert.strictEqual(plan.skippedEmpty, 1);
  assert.strictEqual(plan.skippedSame, 1);
  assert.deepStrictEqual(plan.jobs.map(j => j.start), [20, 3]);
  assert.ok(plan.jobs.every(j => j.replacement === '赵六'));
});

ok('替换文本去掉控制字符，其余原样（不做通配符解释）', () => {
  assert.strictEqual(R.sanitizeReplacement('a\r\nb\tc'), 'abc');
  assert.strictEqual(R.sanitizeReplacement('  *? [x] '), '  *? [x] ');
  assert.strictEqual(R.sanitizeReplacement(null), '');
  const classes = R.groupSegments([{ text: '旧', start: 0, end: 1 }]);
  const plan = R.planReplacements(classes, ['\r\n']);
  assert.strictEqual(plan.jobs.length, 0);
  assert.strictEqual(plan.skippedEmpty, 1);
});

ok('fmt 取段首字格式', () => {
  const segs = R.segmentsFromRuns([
    { text: '张', start: 0, red: true, fmt: { size: 14, bold: true } },
    { text: '三', start: 1, red: true, fmt: { size: 12 } },
  ]);
  assert.deepStrictEqual(segs[0].fmt, { size: 14, bold: true });
});

console.log(passed + ' red tests passed');
