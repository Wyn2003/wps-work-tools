/* 计算表面板冒烟测试：Node 桩模拟 ET 工作表与 DOM。
   验证：识别+预填、生成写黑框/原始区（冻结数值、端点保证）、重算、红框 TSV 复制、
   仅复制、未识别拒绝、红框错误值警告不复制。 */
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
    focus() {}, select() {}, setSelectionRange() {},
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

/* ---- ET 工作表桩 ---- */
function colToNum(s) { let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function parseAddr(a) { const m = /^([A-Z]+)(\d+)$/.exec(a); return { c: colToNum(m[1]), r: Number(m[2]) }; }
class Sheet {
  constructor(name) { this.Name = name; this.cells = new Map(); }
  key(c, r) { return c + ',' + r; }
  set(addr, v) { const p = parseAddr(addr); this.cells.set(this.key(p.c, p.r), v); }
  get(addr) { const p = parseAddr(addr); return this.cells.get(this.key(p.c, p.r)); }
  Range(addr) {
    const sheet = this;
    if (addr.includes(':')) {
      const [a, b] = addr.split(':'); const p1 = parseAddr(a), p2 = parseAddr(b);
      return {
        set Value2(grid) {
          grid.forEach((row, ri) => row.forEach((v, ci) => sheet.cells.set(sheet.key(p1.c + ci, p1.r + ri), v)));
        },
        get Value2() { return sheet.cells.get(sheet.key(p1.c, p1.r)); },
      };
    }
    const p = parseAddr(addr);
    return {
      get Value2() { return sheet.cells.get(sheet.key(p.c, p.r)); },
      set Value2(v) { sheet.cells.set(sheet.key(p.c, p.r), v); },
      get Text() { const v = sheet.cells.get(sheet.key(p.c, p.r)); return v === undefined ? '' : String(v); },
    };
  }
  get Cells() {
    const sheet = this;
    return { Item: (r, c) => ({
      get Value2() { return sheet.cells.get(sheet.key(c, r)); },
      set Value2(v) { sheet.cells.set(sheet.key(c, r), v); },
    }) };
  }
}

let sheet, calcCount = 0;
const Application = {
  ActiveWorkbook: {},
  get ActiveSheet() { return sheet; },
  Calculate() { calcCount++; },
  PluginStorage: { getItem: () => null, setItem() {} },
  Enum: {},
};
const windowStub = { Application, location: { hash: '#calc' }, localStorage: { getItem: () => null, setItem() {} } };
const sandbox = {
  window: windowStub,
  document: { getElementById: getEl, execCommand: (cmd) => { if (cmd === 'copy') execCopyCount++; return true; } },
  navigator: {},
  console, setTimeout,
};
sandbox.window.document = sandbox.document;
vm.createContext(sandbox);
for (const f of ['addon/js/random.js', 'addon/js/calc.js', 'addon/js/taskpane.js']) {
  vm.runInContext(fs.readFileSync(path.join(root, f), 'utf8'), sandbox);
}
const tick = () => new Promise(r => setImmediate(r));
let passed = 0;
async function ok(name, fn) { await fn(); passed++; console.log('ok - ' + name); }

function brickSheet() {
  const s = new Sheet('烧结砖');
  s.set('N4', '实测最低数据'); s.set('N5', '实测最高数据');
  s.set('O4', 23); s.set('O5', 50);
  for (let g = 0; g < 10; g++) {
    const r = 2 + 10 * g;
    s.set('J' + r, 16.65884); s.set('K' + r, 4.33); s.set('L' + r, 10.17396);
  }
  return s;
}

(async () => {
  await ok('识别烧结砖并预填黑框', async () => {
    sheet = brickSheet();
    getEl('tabCalc').onclick();
    assert.ok(/已识别：烧结砖/.test(getEl('calcTemplate').textContent), getEl('calcTemplate').textContent);
    assert.strictEqual(String(getEl('calcMin').value), '23');
    assert.strictEqual(String(getEl('calcMax').value), '50');
    assert.strictEqual(getEl('calcCarbonRow').style.display, 'none');
    assert.strictEqual(getEl('calcMin').disabled, false, '识别成功后黑框输入应启用');
    assert.strictEqual(getEl('calcMax').disabled, false);
    assert.strictEqual(getEl('calcCarbon').disabled, true, '无碳化深度的模板应禁用碳化输入');
    assert.strictEqual(getEl('btnCalcGen').disabled, false);
  });

  await ok('生成：写黑框/冻结原始区/端点/重算/复制红框TSV', async () => {
    getEl('calcMin').value = '25'; getEl('calcMax').value = '48';
    execCopyCount = 0; calcCount = 0;
    getEl('btnCalcGen').onclick();
    await tick();
    assert.strictEqual(sheet.get('O4'), 25);
    assert.strictEqual(sheet.get('O5'), 48);
    const vals = [];
    for (let r = 2; r <= 101; r++) for (let c = 3; c <= 7; c++) vals.push(sheet.cells.get(c + ',' + r));
    assert.strictEqual(vals.length, 500);
    assert.ok(vals.every(v => Number.isInteger(v) && v >= 25 && v <= 48), '原始区应为冻结整数');
    assert.strictEqual(Math.min(...vals), 25);
    assert.strictEqual(Math.max(...vals), 48);
    assert.ok(calcCount >= 1, '应触发重算');
    const lines = getEl('calcPreview').value.split('\r\n');
    assert.strictEqual(lines.length, 10);
    assert.strictEqual(lines[0], '16.66\t4.33\t10.17');
    assert.strictEqual(execCopyCount, 1, '应复制到剪贴板');
    assert.ok(/实际最低 25、实际最高 48/.test(getEl('calcStatus').textContent), getEl('calcStatus').textContent);
    assert.ok(/10 行 × 3 列 已复制/.test(getEl('calcStatus').textContent), getEl('calcStatus').textContent);
  });

  await ok('仅复制红框不改原始区', async () => {
    const before = sheet.cells.get('3,2');
    execCopyCount = 0;
    getEl('btnCalcCopy').onclick();
    await tick();
    assert.strictEqual(sheet.cells.get('3,2'), before);
    assert.strictEqual(execCopyCount, 1);
    assert.ok(/已复制/.test(getEl('calcStatus').textContent));
  });

  await ok('红框错误值警告且不复制', async () => {
    sheet.set('K12', '#DIV/0!');
    execCopyCount = 0;
    getEl('btnCalcCopy').onclick();
    await tick();
    assert.strictEqual(execCopyCount, 0);
    assert.ok(/警告.*不要粘贴/.test(getEl('calcStatus').textContent), getEl('calcStatus').textContent);
    sheet.set('K12', 4.33);
  });

  await ok('最低>=最高拒绝生成', async () => {
    getEl('calcMin').value = '50'; getEl('calcMax').value = '50';
    getEl('btnCalcGen').onclick();
    await tick();
    assert.ok(/最低必须小于/.test(getEl('calcStatus').textContent), getEl('calcStatus').textContent);
    getEl('calcMin').value = '23'; getEl('calcMax').value = '50';
  });

  await ok('第三表：碳化深度行显示并写入 W11', async () => {
    const s = new Sheet('Sheet1');
    s.set('V8', '实测最低数据'); s.set('V11', '一键碳化深度');
    s.set('W8', 16.5); s.set('W9', 22); s.set('W11', 3);
    for (let r = 2; r <= 19; r++) { s.set('P' + r, 2.31157); s.set('Q' + r, 2.86771); s.set('S' + r, 2.40281); s.set('T' + r, 2.66636); }
    sheet = s;
    getEl('btnCalcRefresh').onclick();
    assert.ok(/砂浆类/.test(getEl('calcTemplate').textContent), getEl('calcTemplate').textContent);
    assert.strictEqual(getEl('calcCarbonRow').style.display, '');
    assert.strictEqual(getEl('calcCarbon').disabled, false, '第三表碳化输入应启用');
    assert.strictEqual(String(getEl('calcCarbon').value), '3');
    getEl('calcCarbon').value = '2.5';
    getEl('btnCalcGen').onclick();
    await tick();
    assert.strictEqual(sheet.get('W11'), 2.5);
    const vals = [];
    for (let g = 0; g < 36; g++) for (let r = 24 + 8 * g; r <= 28 + 8 * g; r++) for (let c = 3; c <= 14; c++) vals.push(sheet.cells.get(c + ',' + r));
    assert.strictEqual(vals.length, 2160);
    assert.strictEqual(Math.min(...vals), 17, '16.5 端点应为 17');
    assert.strictEqual(Math.max(...vals), 22);
    const lines = getEl('calcPreview').value.split('\r\n');
    assert.strictEqual(lines.length, 36);
    assert.strictEqual(lines[0], '2.31\t2.87');
    assert.strictEqual(lines[18], '2.40\t2.67');
  });

  await ok('空白 Sheet1 提示未识别且黑框输入清空禁用', async () => {
    /* 先塞入残留数值，模拟实机截图里的 3.1/3.5 */
    getEl('calcMin').value = '3.1'; getEl('calcMax').value = '3.5'; getEl('calcCarbon').value = '3';
    sheet = new Sheet('Sheet1'); /* 新建空白工作簿，无任何标签 */
    getEl('btnCalcRefresh').onclick();
    const hint = getEl('calcTemplate').textContent;
    assert.ok(/当前工作表不是已识别的计算表/.test(hint), hint);
    assert.ok(/打开原来的计算表文件/.test(hint), hint);
    assert.ok(!/结构已被改动|像“/.test(hint), hint);
    assert.strictEqual(getEl('calcMin').value, '', '未识别时最低输入应清空');
    assert.strictEqual(getEl('calcMax').value, '', '未识别时最高输入应清空');
    assert.strictEqual(getEl('calcCarbon').value, '', '未识别时碳化输入应清空');
    assert.strictEqual(getEl('calcMin').disabled, true);
    assert.strictEqual(getEl('calcMax').disabled, true);
    assert.strictEqual(getEl('calcCarbon').disabled, true);
    assert.strictEqual(getEl('calcCarbonRow').style.display, 'none');
    assert.strictEqual(getEl('btnCalcGen').disabled, true);
    assert.strictEqual(getEl('btnCalcCopy').disabled, true);
  });

  await ok('未识别工作表拒绝并禁用按钮', async () => {
    getEl('calcMin').value = '23'; getEl('calcMax').value = '50';
    sheet = new Sheet('烧结普通砖');
    getEl('btnCalcRefresh').onclick();
    assert.ok(/切换到“烧结砖”或“多孔砖”/.test(getEl('calcTemplate').textContent), getEl('calcTemplate').textContent);
    assert.strictEqual(getEl('calcMin').value, '', '未识别时应清空残留输入');
    assert.strictEqual(getEl('calcMin').disabled, true);
    assert.strictEqual(getEl('btnCalcGen').disabled, true);
    getEl('btnCalcGen').onclick(); /* 即使强行点也应拒绝 */
    await tick();
    assert.ok(/切换到/.test(getEl('calcStatus').textContent), getEl('calcStatus').textContent);
  });

  console.log(passed + ' calc taskpane tests passed');
})().catch(e => { console.error(e); process.exit(1); });
