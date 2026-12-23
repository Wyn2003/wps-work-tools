/* taskpane.js 文字模式表格多格选区冒烟测试：Node 桩模拟 WPS Selection.Cells。
   验证：多格逐格赋值、合并单元格去重、数量按选区格数、单格回退原行为。 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const root = path.join(__dirname, '..');

/* ---- DOM 桩 ---- */
function makeEl(id) {
  return {
    id, value: '', checked: false, disabled: false, textContent: '', className: '',
    style: {}, onclick: null, onchange: null,
    addEventListener() {}, querySelector() { return null; },
  };
}
const els = {};
const defaults = { min: '1', max: '100', decimals: '2', count: '7', step: '0.05', separator: '\n', photoW: '14', photoH: '11' };
function getEl(id) {
  if (!els[id]) { els[id] = makeEl(id); if (defaults[id] !== undefined) els[id].value = defaults[id]; }
  return els[id];
}
getEl('allowRepeat').checked = true;

/* ---- WPS Application 桩 ---- */
let cellWrites = [];   // {start, end, text} 经 doc.Range 写入
let selRangeText = null;
let undoLog = [];
function makeCell(start, end) {
  return { Range: { Start: start, End: end } };
}
const doc = {
  Range(s, e) {
    return { set Text(v) { cellWrites.push({ start: s, end: e, text: v }); } };
  },
};
let selection = null;
const Application = {
  ActiveDocument: doc,
  get Selection() { return selection; },
  PluginStorage: { getItem: () => null, setItem() {} },
  UndoRecord: {
    StartCustomRecord(name) { undoLog.push('start:' + name); },
    EndCustomRecord() { undoLog.push('end'); },
  },
  Enum: { wdWithInTable: 12, wdCollapseEnd: 0 },
};
function makeSelection(cells, inTable) {
  return {
    Information: () => inTable,
    Cells: { Count: cells.length, Item: (i) => cells[i - 1] },
    Range: { set Text(v) { selRangeText = v; } },
    Collapse() {},
  };
}

const windowStub = { Application, location: { hash: '' }, localStorage: { getItem: () => null, setItem() {} } };
const sandbox = {
  window: windowStub,
  document: { getElementById: getEl },
  console, setTimeout,
};
sandbox.window.document = sandbox.document;
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(path.join(root, 'addon/js/random.js'), 'utf8'), sandbox);
vm.runInContext(fs.readFileSync(path.join(root, 'addon/js/taskpane.js'), 'utf8'), sandbox);

const preview = () => getEl('btnPreview').onclick();
const insert = () => getEl('btnInsert').onclick();
let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok - ' + name); }

/* 1) 选中一列 7 格（数量填 7）：逐格填入，每格一个 */
ok('多格选区逐格填充7格', () => {
  cellWrites = []; selRangeText = null; undoLog = [];
  const cells = [];
  for (let i = 0; i < 7; i++) cells.push(makeCell(i * 10, i * 10 + 6));
  selection = makeSelection(cells, true);
  getEl('count').value = '7';
  preview();
  const shown = getEl('preview').textContent.split(', ');
  assert.strictEqual(shown.length, 7, '预览应显示7个: ' + getEl('preview').textContent);
  insert();
  assert.strictEqual(cellWrites.length, 7, '应逐格写入7次');
  assert.strictEqual(selRangeText, null, '不应再写入选区整体');
  assert.deepStrictEqual(cellWrites.map(w => w.start), [60, 50, 40, 30, 20, 10, 0], '应从最后一格往前写，防偏移挪动挤进同一行');
  cellWrites.forEach((w) => {
    const i = w.start / 10;
    assert.strictEqual(w.end, i * 10 + 4, '应保留段落+单元格结束标记(end-2)');
    assert.strictEqual(w.text, shown[i], '填入值应与预览一致');
    assert.ok(!/\n/.test(w.text), '每格只有一个数');
  });
  assert.ok(/已逐格填充 7 格/.test(getEl('status').textContent), getEl('status').textContent);
  assert.deepStrictEqual(undoLog, ['start:随机数逐格填充', 'end']);
});

/* 2) 数量与格数不一致：以选区格数为准并说明 */
ok('数量按选区格数生成', () => {
  cellWrites = [];
  const cells = [makeCell(0, 6), makeCell(10, 16), makeCell(20, 26)];
  selection = makeSelection(cells, true);
  getEl('count').value = '7';
  preview();
  assert.strictEqual(getEl('preview').textContent.split(', ').length, 3);
  assert.ok(/选区共 3 格，本次按选区格数生成 3 个/.test(getEl('status').textContent), getEl('status').textContent);
  insert();
  assert.strictEqual(cellWrites.length, 3);
  assert.ok(/按选区格数生成/.test(getEl('status').textContent), getEl('status').textContent);
});

/* 3) 合并单元格重复出现：去重只填一次 */
ok('合并单元格去重', () => {
  cellWrites = [];
  const cells = [makeCell(0, 16), makeCell(0, 16), makeCell(20, 26), makeCell(30, 36)];
  selection = makeSelection(cells, true);
  getEl('count').value = '3';
  insert();
  assert.strictEqual(cellWrites.length, 3, '合并格只填一次');
  assert.deepStrictEqual(cellWrites.map(w => w.start), [30, 20, 0]);
});

/* 4) 单格内光标：回退原行为（分隔符拼接插入选区） */
ok('单格回退原行为', () => {
  cellWrites = []; selRangeText = null;
  selection = makeSelection([makeCell(0, 6)], true);
  getEl('count').value = '3';
  insert();
  assert.strictEqual(cellWrites.length, 0);
  assert.strictEqual(selRangeText.split('\n').length, 3, '单格内按换行拼接: ' + selRangeText);
});

/* 5) 非表格选区：原行为 */
ok('非表格选区原行为', () => {
  cellWrites = []; selRangeText = null;
  selection = makeSelection([], false);
  getEl('count').value = '2';
  insert();
  assert.strictEqual(cellWrites.length, 0);
  assert.strictEqual(selRangeText.split('\n').length, 2);
});

console.log(passed + ' taskpane table tests passed');
