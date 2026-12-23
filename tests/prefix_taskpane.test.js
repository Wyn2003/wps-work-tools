/* 加前缀面板冒烟测试：Word 表格行 / 普通段落 / WPS 表格行，每隔 N 行加一次。 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const root = path.join(__dirname, '..');

function makeSandbox(Application) {
  const els = {};
  const defaults = { min: '1', max: '100', decimals: '2', count: '1', step: '0.05', separator: ' ', photoW: '14', photoH: '11', prefixInterval: '1' };
  function getEl(id) {
    if (!els[id]) {
      els[id] = { id, value: defaults[id] !== undefined ? defaults[id] : '', checked: false, disabled: false,
        textContent: '', className: '', style: {}, onclick: null, addEventListener() {} };
    }
    return els[id];
  }
  getEl('allowRepeat').checked = true;
  const windowStub = { Application, location: { hash: '' }, localStorage: { getItem: () => null, setItem() {} } };
  const sandbox = { window: windowStub, document: { getElementById: getEl }, console, setTimeout };
  sandbox.window.document = sandbox.document;
  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(root, 'addon/js/random.js'), 'utf8'), sandbox);
  vm.runInContext(fs.readFileSync(path.join(root, 'addon/js/taskpane.js'), 'utf8'), sandbox);
  return getEl;
}
let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok -', name); }

/* Word 表格：选 7 行 1 列，间隔 3，前缀加在第 1/4/7 行 */
ok('Word 表格每隔3行加前缀', () => {
  const inserts = [];
  const cells = [];
  for (let i = 0; i < 7; i++) cells.push({ RowIndex: i + 1, ColumnIndex: 1, Range: { Start: i * 10, End: i * 10 + 6, Text: '名称' + i } });
  const doc = { Range(s, e) { return { set Text(v) { inserts.push({ start: s, text: v }); } }; } };
  const selection = { Information: () => true,
    Cells: { Count: cells.length, Item: i => cells[i - 1] },
    Range: { Start: 0, End: 66 }, Collapse() {} };
  const Application = { ActiveDocument: doc, Selection: selection,
    PluginStorage: { getItem: () => null, setItem() {} },
    UndoRecord: { StartCustomRecord() {}, EndCustomRecord() {} }, Enum: { wdWithInTable: 12 } };
  const getEl = makeSandbox(Application);
  getEl('prefixText').value = '检测-';
  getEl('prefixInterval').value = '3';
  getEl('btnPrefixApply').onclick();
  assert.deepStrictEqual(inserts.map(x => x.start), [60, 30, 0], '从后往前插第7/4/1行');
  assert.ok(inserts.every(x => x.text === '检测-'));
  assert.ok(/已添加前缀/.test(getEl('prefixStatus').textContent), getEl('prefixStatus').textContent);
});

/* Word 段落：间隔 2，已有前缀跳过 */
ok('Word 段落加前缀且不重复', () => {
  const inserts = [];
  const texts = ['甲', '乙', '★ 丙', '丁'];
  const paras = texts.map((t, i) => ({ Range: { Start: i * 10, End: i * 10 + 5, Text: t } }));
  const doc = { Range(s) { return { set Text(v) { inserts.push({ start: s, text: v }); } }; } };
  const selection = { Information: () => false, Cells: { Count: 0, Item: () => null },
    Paragraphs: { Count: paras.length, Item: i => paras[i - 1] }, Range: { Start: 0, End: 35 }, Collapse() {} };
  const Application = { ActiveDocument: doc, Selection: selection,
    PluginStorage: { getItem: () => null, setItem() {} },
    UndoRecord: { StartCustomRecord() {}, EndCustomRecord() {} }, Enum: { wdWithInTable: 12 } };
  const getEl = makeSandbox(Application);
  getEl('prefixText').value = '★ ';
  getEl('prefixInterval').value = '2';
  getEl('btnPrefixApply').onclick();
  assert.deepStrictEqual(inserts.map(x => x.start), [0], '第1行加、第3行已有前缀跳过');
});

/* WPS 表格：选 5 行，间隔 2，第一列加前缀 */
ok('WPS 表格每隔2行加前缀', () => {
  const values = { '2,1': '甲', '3,1': '乙', '4,1': 12.5, '5,1': '丁', '6,1': '戊' };
  const sheet = { Cells: { Item: (r, c) => ({
    get Value2() { return values[r + ',' + c]; },
    set Value2(v) { values[r + ',' + c] = v; },
  }) } };
  const area = { Row: 2, Column: 1, Rows: { Count: 5 }, Worksheet: sheet };
  const selection = { Areas: { Count: 1, Item: () => area } };
  const Application = { ActiveWorkbook: {}, ActiveSheet: sheet, Selection: selection,
    PluginStorage: { getItem: () => null, setItem() {} }, Enum: {} };
  const getEl = makeSandbox(Application);
  getEl('prefixText').value = '项目：';
  getEl('prefixInterval').value = '2';
  getEl('btnPrefixApply').onclick();
  assert.strictEqual(values['2,1'], '项目：甲');
  assert.strictEqual(values['3,1'], '乙');
  assert.strictEqual(values['4,1'], '项目：12.5');
  assert.strictEqual(values['6,1'], '项目：戊');
});

console.log(passed + ' prefix taskpane tests passed');
