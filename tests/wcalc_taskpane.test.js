/* 文字侧边栏内嵌计算表面板冒烟测试：Node 桩模拟 WPS 文字文档表格与 DOM。
   验证：类型切换记忆、生成预览、按行列/一行/一列填入、空间不足拒绝、
   合并单元格拒绝、光标不在表格提示、复制 TSV。 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const root = path.join(__dirname, '..');

/* ---- DOM 桩 ---- */
function makeEl(id) {
  return {
    id: id || '', value: '', checked: false, disabled: false, textContent: '', className: '',
    style: {}, onclick: null, onchange: null, children: [], parentNode: null, colSpan: 1,
    addEventListener() {}, querySelector() { return null; },
    focus() {}, select() {}, setSelectionRange() {},
    get firstChild() { return this.children[0] || null; },
    appendChild(ch) { ch.parentNode = this; this.children.push(ch); return ch; },
    removeChild(ch) { this.children = this.children.filter(c => c !== ch); ch.parentNode = null; return ch; },
    set innerHTML(v) { if (v === '') this.children = []; this._html = v; },
    get innerHTML() { return this._html || ''; },
  };
}
const els = {};
const defaults = { min: '1', max: '100', decimals: '2', count: '1', step: '0.05', separator: ' ', photoW: '14', photoH: '11' };
function getEl(id) {
  if (!els[id]) { els[id] = makeEl(id); if (defaults[id] !== undefined) els[id].value = defaults[id]; }
  return els[id];
}
getEl('allowRepeat').checked = true;
let execCopyCount = 0;
const bodyEl = makeEl('body');

/* ---- 文档表格桩 ---- */
let table, cursorCell, inTable = true, undoCount = 0;
function makeTable(rows, cols, merged) {
  const cells = {};
  const t = {
    Rows: { Count: rows }, Columns: { Count: cols },
    Cell(r, c) {
      const key = merged && r === 1 && c === 2 ? '1,1' : r + ',' + c;
      if (!cells[key]) {
        const start = (r * 100 + c) * 10;
        cells[key] = {
          RowIndex: r, ColumnIndex: c, text: '原',
          Range: { Start: start, End: start + 5, Tables: { Item: () => t } },
        };
      }
      return cells[key];
    },
    _cells: cells,
  };
  return t;
}
const doc = {
  Name: '报告.docx', FullName: 'C:\\报告.docx',
  Content: { End: 9999 },
  Range(start, end) {
    return {
      set Text(v) {
        for (const k in table._cells) {
          if (table._cells[k].Range.Start === start) table._cells[k].text = v;
        }
      },
      get Text() { return ''; },
    };
  },
};
const Application = {
  ActiveDocument: doc,
  Selection: {
    Information: () => inTable,
    Cells: { Item: () => cursorCell, Count: 1 },
    Tables: { Item: () => table },
  },
  UndoRecord: { StartCustomRecord() { undoCount++; }, EndCustomRecord() {} },
  PluginStorage: { getItem: () => null, setItem() {} },
  Enum: {},
};
const windowStub = { Application, location: { hash: '#calc' }, localStorage: { getItem: () => null, setItem() {} } };
const sandbox = {
  window: windowStub,
  document: {
    getElementById: getEl,
    createElement: () => makeEl(''),
    body: bodyEl,
    execCommand: (cmd) => { if (cmd === 'copy') execCopyCount++; return true; },
  },
  navigator: {},
  console, setTimeout,
};
sandbox.window.document = sandbox.document;
vm.createContext(sandbox);
for (const f of ['addon/js/random.js', 'addon/js/calc.js', 'addon/js/red.js', 'addon/js/taskpane.js']) {
  vm.runInContext(fs.readFileSync(path.join(root, f), 'utf8'), sandbox);
}
const tick = () => new Promise(r => setImmediate(r));
let passed = 0;
async function ok(name, fn) { await fn(); passed++; console.log('ok - ' + name); }
function cellText(r, c) { return table.Cell(r, c).text; }

(async () => {
  await ok('文字模式打开计算表页：内嵌区显示、默认回弹参数', async () => {
    assert.strictEqual(getEl('calcWord').style.display, '');
    assert.strictEqual(getEl('calcEt').style.display, 'none');
    assert.strictEqual(getEl('paneCalc').style.display, '');
    assert.strictEqual(String(getEl('wcalcMin').value), '33');
    assert.strictEqual(String(getEl('wcalcMax').value), '47');
    assert.strictEqual(String(getEl('wcalcGroups').value), '13');
    assert.strictEqual(getEl('wcalcCarbonField').style.display, '', '混凝土碳化深度可填');
    assert.strictEqual(String(getEl('wcalcCarbon').value), '6');
    assert.ok(/附录 A 换算/.test(getEl('wcalcNote').textContent), getEl('wcalcNote').textContent);
  });

  await ok('生成回弹 2 组并预览、按行列填入文档表格', async () => {
    getEl('wcalcGroups').value = '2';
    getEl('btnWcalcGen').onclick();
    assert.ok(/已生成 混凝土回弹数据 2 行 × 4 列/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.ok(/实际最低 33、实际最高 47/.test(getEl('wcalcStatus').textContent));
    const wrap = getEl('wcalcPreviewWrap');
    assert.strictEqual(wrap.children.length, 1, '预览表应渲染');
    const tbody = wrap.children[0].children[1];
    assert.strictEqual(tbody.children.length, 2);
    table = makeTable(4, 5); cursorCell = table.Cell(2, 2); inTable = true; undoCount = 0;
    getEl('btnWcalcFill').onclick();
    assert.ok(/已填入文档表格（按行列）共 8 格/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.strictEqual(undoCount, 1, '整批一步撤销');
    assert.ok(/^\d+\.\d$/.test(cellText(2, 2)), cellText(2, 2));
    assert.ok(/^\d+\.\d$/.test(cellText(2, 3)), '默认1位小数: ' + cellText(2, 3));
    assert.strictEqual(cellText(1, 1), '原', '光标外不应改动');
    assert.strictEqual(cellText(4, 5), '原');
  });

  await ok('填入一行 / 一列展开', async () => {
    table = makeTable(3, 10); cursorCell = table.Cell(1, 3);
    getEl('wcalcModeRow').onclick();
    getEl('btnWcalcFill').onclick();
    assert.ok(/已填入文档表格（一行）共 8 格/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.ok(/^\d+\.\d$/.test(cellText(1, 3)));
    assert.ok(/^\d+\.\d$/.test(cellText(1, 10)));
    assert.strictEqual(cellText(2, 3), '原');
    table = makeTable(10, 3); cursorCell = table.Cell(2, 2);
    getEl('wcalcModeCol').onclick();
    getEl('btnWcalcFill').onclick();
    assert.ok(/已填入文档表格（一列）共 8 格/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.ok(/^\d+\.\d$/.test(cellText(9, 2)));
    assert.strictEqual(cellText(2, 3), '原');
    getEl('wcalcModeGrid').onclick();
  });

  await ok('空间不足整批拒绝、不部分填入', async () => {
    table = makeTable(2, 4); cursorCell = table.Cell(2, 2); /* 只剩 1 行 × 3 列 */
    getEl('btnWcalcFill').onclick();
    assert.ok(/需要 2 行 × 4 列.*只剩 1 行 × 3 列.*未填入/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.strictEqual(cellText(2, 2), '原');
    getEl('wcalcModeRow').onclick();
    getEl('btnWcalcFill').onclick();
    assert.ok(/填入一行需要 8 格.*还差 5 格/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.strictEqual(cellText(2, 2), '原');
    getEl('wcalcModeGrid').onclick();
  });

  await ok('合并单元格目标拒绝填入', async () => {
    table = makeTable(4, 5, true); cursorCell = table.Cell(1, 1);
    getEl('btnWcalcFill').onclick();
    assert.ok(/合并单元格.*未填入/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.strictEqual(cellText(1, 1), '原');
  });

  await ok('光标不在表格内明确提示', async () => {
    inTable = false;
    getEl('btnWcalcFill').onclick();
    assert.ok(/光标不在文档表格里/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    inTable = true;
  });

  await ok('切换砂浆：碳化显示、输入记忆、生成与复制', async () => {
    getEl('wcalcType').value = 'mortar';
    getEl('wcalcType').onchange();
    assert.strictEqual(String(getEl('wcalcMin').value), '16.5');
    assert.strictEqual(String(getEl('wcalcGroups').value), '12', '砂浆默认12测区');
    assert.strictEqual(getEl('wcalcCarbonField').style.display, '');
    getEl('wcalcGroups').value = '3';
    getEl('btnWcalcGen').onclick();
    assert.ok(/已生成 砂浆回弹数据 3 行 × 3 列/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.ok(/实际最低 17、实际最高 22/.test(getEl('wcalcStatus').textContent));
    execCopyCount = 0;
    getEl('btnWcalcCopy').onclick();
    await tick();
    assert.strictEqual(execCopyCount, 1);
    assert.ok(/已复制生成数据 3 行 × 3 列/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    /* 切回回弹应恢复上次输入（组数 2） */
    getEl('wcalcType').value = 'rebound';
    getEl('wcalcType').onchange();
    assert.strictEqual(String(getEl('wcalcGroups').value), '2');
    assert.strictEqual(getEl('wcalcCarbonField').style.display, '');
  });

  await ok('五表：涂层/钢材强度生成、汇总与小数位切换', async () => {
    getEl('wcalcType').value = 'coating';
    getEl('wcalcType').onchange();
    assert.strictEqual(getEl('wcalcBlackRow').style.display, 'none');
    assert.strictEqual(getEl('wcalcGradeRow').style.display, '');
    assert.strictEqual(getEl('wcalcDesignField').style.display, '');
    assert.strictEqual(String(getEl('wcalcDesign').value), '100');
    getEl('wcalcGroups').value = '2';
    getEl('btnWcalcGen').onclick();
    assert.ok(/已生成 钢构件涂层厚度数据 10 行 × 6 列/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.ok(/总体判定：合格/.test(getEl('wcalcSummary').textContent), getEl('wcalcSummary').textContent);
    assert.strictEqual(getEl('wcalcSummaryBtns').style.display, '');
    execCopyCount = 0;
    getEl('btnWcalcCopySummary').onclick();
    await tick();
    assert.strictEqual(execCopyCount, 1);
    assert.ok(/已复制汇总/.test(getEl('wcalcStatus').textContent));

    getEl('wcalcType').value = 'steel';
    getEl('wcalcType').onchange();
    assert.strictEqual(getEl('wcalcStyleField').style.display, '');
    getEl('wcalcDecimals').value = '2';
    getEl('wcalcDecimals').onchange();
    getEl('btnWcalcGen').onclick();
    assert.ok(/已生成 钢材强度（里氏硬度）数据 5 行 × 8 列/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    const tbody = getEl('wcalcPreviewWrap').children[0].children[1];
    const estText = tbody.children[0].children[6].textContent;
    assert.ok(/^\d+\.\d\d$/.test(estText), '推定值2位小数: ' + estText);
    assert.ok(/推定值均在抗拉强度范围内/.test(getEl('wcalcSummary').textContent));
    /* 切回混凝土应恢复组数记忆与1位小数选择保留 */
    getEl('wcalcType').value = 'rebound';
    getEl('wcalcType').onchange();
    assert.strictEqual(String(getEl('wcalcGroups').value), '2');
    assert.strictEqual(String(getEl('wcalcDecimals').value), '2');
  });

  console.log(passed + ' wcalc taskpane tests passed');
})().catch(e => { console.error(e); process.exit(1); });
