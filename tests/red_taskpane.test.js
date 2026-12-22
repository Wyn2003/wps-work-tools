/* 标红替换面板冒烟测试：Node 桩模拟 WPS 文字文档与 DOM。
   验证：打开页签自动扫描、纯红判定（深红不算）、相同归类计数、表格段落、
   留空跳过、替换后保持红色与首字格式、一步撤销、文档改动后拒绝并保留输入、
   无标红提示。 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const root = path.join(__dirname, '..');

/* ---- DOM 桩 ---- */
class El {
  constructor(tag) {
    this.tagName = tag; this.id = ''; this.value = ''; this.checked = false;
    this.disabled = false; this.textContent = ''; this.className = '';
    this.style = {}; this.children = []; this.onclick = null; this.onchange = null;
    this.placeholder = ''; this.type = ''; this.colSpan = 1;
  }
  appendChild(c) { this.children.push(c); return c; }
  removeChild(c) { this.children = this.children.filter(x => x !== c); return c; }
  get firstChild() { return this.children[0] || null; }
  addEventListener() {}
  querySelector() { return null; }
  focus() {} select() {} setSelectionRange() {}
}
const els = {};
const defaults = { min: '1', max: '100', decimals: '2', count: '1', step: '0.05', separator: ' ', photoW: '14', photoH: '11' };
function getEl(id) {
  if (!els[id]) { els[id] = new El('div'); els[id].id = id; if (defaults[id] !== undefined) els[id].value = defaults[id]; }
  return els[id];
}
getEl('allowRepeat').checked = true;

/* ---- WPS 文字文档桩：字符模型，Paragraphs/Range 每次现算（模拟活对象） ---- */
class Doc {
  constructor(runs) {
    this.Name = 'test.docx'; this.FullName = 'C:\\test.docx';
    this.chars = [];
    for (const [text, color, fmt] of runs) {
      for (const ch of text) this.chars.push({ ch, color, fmt: fmt || {} });
    }
  }
  get text() { return this.chars.map(c => c.ch).join(''); }
  get Content() { return { End: this.chars.length }; }
  fontOf(slice) {
    const doc = this;
    const colors = new Set(slice.map(c => c.color));
    const first = slice[0] || { fmt: {} };
    return {
      get Color() { return colors.size === 1 ? [...colors][0] : 9999999; },
      set Color(v) { slice.forEach(c => { c.color = v; }); },
      get Name() { return first.fmt.name; }, set Name(v) { slice.forEach(c => { c.fmt.name = v; }); },
      get Size() { return first.fmt.size; }, set Size(v) { slice.forEach(c => { c.fmt.size = v; }); },
      get Bold() { return first.fmt.bold; }, set Bold(v) { slice.forEach(c => { c.fmt.bold = v; }); },
      get Italic() { return first.fmt.italic; }, set Italic(v) { slice.forEach(c => { c.fmt.italic = v; }); },
      get Underline() { return first.fmt.underline; }, set Underline(v) { slice.forEach(c => { c.fmt.underline = v; }); },
    };
  }
  Range(start, end) {
    const doc = this;
    return {
      Start: start, End: end,
      get Text() { return doc.chars.slice(start, end).map(c => c.ch).join(''); },
      set Text(v) {
        const fresh = [...v].map(ch => ({ ch, color: 0, fmt: {} }));
        doc.chars.splice(start, end - start, ...fresh);
      },
      get Font() { return doc.fontOf(doc.chars.slice(start, end)); },
      get Characters() {
        const slice = doc.chars.slice(start, end);
        return {
          Count: slice.length,
          Item: (i) => {
            const c = slice[i - 1];
            return { Text: c.ch, Start: start + i - 1, End: start + i, Font: doc.fontOf([c]) };
          },
        };
      },
    };
  }
  get Paragraphs() {
    const doc = this;
    const paras = [];
    let s = 0;
    doc.chars.forEach((c, i) => {
      if (c.ch === '\r') { paras.push([s, i + 1]); s = i + 1; }
    });
    if (s < doc.chars.length) paras.push([s, doc.chars.length]);
    return { Count: paras.length, Item: (i) => ({ Range: doc.Range(paras[i - 1][0], paras[i - 1][1]) }) };
  }
}

const doc = new Doc([
  ['甲方：', 0], ['张三', 255, { size: 14, bold: true }], ['，乙方：', 0], ['李四', 255], ['。\r', 0],
  ['表格内', 0], ['张三', 255, { size: 14, bold: true }], ['与', 0], ['王五', 192], ['\r', 0],
  ['整段标红\r', 255],
  ['普通段落。\r', 0],
]);
let undoStart = 0, undoEnd = 0;
const Application = {
  ActiveDocument: doc,
  UndoRecord: { StartCustomRecord() { undoStart++; }, EndCustomRecord() { undoEnd++; } },
  PluginStorage: { getItem: () => null, setItem() {} },
  Enum: {},
};
const windowStub = { Application, location: { hash: '#red' }, localStorage: { getItem: () => null, setItem() {} } };
const sandbox = {
  window: windowStub,
  document: { getElementById: getEl, createElement: (t) => new El(t), execCommand: () => true },
  navigator: {},
  console, setTimeout,
};
sandbox.window.document = sandbox.document;
vm.createContext(sandbox);
for (const f of ['addon/js/random.js', 'addon/js/calc.js', 'addon/js/red.js', 'addon/js/taskpane.js']) {
  vm.runInContext(fs.readFileSync(path.join(root, f), 'utf8'), sandbox);
}
let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok - ' + name); }
function redRows() {
  const list = getEl('redList');
  const table = list.children[0];
  if (!table) return [];
  const rows = [];
  for (let i = 0; i < table.children.length; i += 2) {
    rows.push({
      orig: table.children[i].children[0].textContent,
      count: table.children[i].children[1].textContent,
      input: table.children[i + 1].children[0].children[0],
    });
  }
  return rows;
}

ok('打开标红页签自动扫描：归类计数，深红不算，整段标红识别', () => {
  assert.ok(/共找到 3 类、4 处/.test(getEl('redStatus').textContent), getEl('redStatus').textContent);
  const rows = redRows();
  assert.deepStrictEqual(rows.map(r => r.orig), ['张三', '李四', '整段标红']);
  assert.deepStrictEqual(rows.map(r => r.count), ['共 2 处', '共 1 处', '共 1 处']);
  assert.strictEqual(getEl('btnRedApply').disabled, false);
});

ok('全部留空点确定：提示且不改文档', () => {
  const before = doc.text;
  getEl('btnRedApply').onclick();
  assert.ok(/还没有填写/.test(getEl('redStatus').textContent), getEl('redStatus').textContent);
  assert.strictEqual(doc.text, before);
});

ok('填一类替换：两处全换、留空跳过、保持红色与首字格式、一步撤销', () => {
  redRows()[0].input.value = '赵六子';
  getEl('btnRedApply').onclick();
  assert.ok(!doc.text.includes('张三'), doc.text);
  assert.strictEqual(doc.text.split('赵六子').length - 1, 2, doc.text);
  assert.ok(doc.text.includes('李四'), '留空的李四应保留');
  assert.ok(doc.text.includes('王五'), '深红王五不应动');
  const replaced = doc.chars.filter(c => '赵六子'.includes(c.ch));
  assert.strictEqual(replaced.length, 6);
  assert.ok(replaced.every(c => c.color === 255), '替换后应保持纯红');
  assert.ok(replaced.every(c => c.fmt.size === 14 && c.fmt.bold === true), '应保留首字字号/加粗');
  assert.strictEqual(undoStart, 1);
  assert.strictEqual(undoEnd, 1);
  assert.ok(/已替换 1 类、2 处，留空跳过 2 类/.test(getEl('redStatus').textContent), getEl('redStatus').textContent);
  /* 替换后自动重新扫描：赵六子作为新类列出 */
  assert.deepStrictEqual(redRows().map(r => r.orig), ['赵六子', '李四', '整段标红']);
});

ok('扫描后文档被改：拒绝替换，重新扫描保留已填输入后可替换', () => {
  const rows = redRows();
  rows[1].input.value = '孙七'; /* 李四 -> 孙七 */
  doc.chars.unshift({ ch: 'X', color: 0, fmt: {} }); /* 模拟用户改文档 */
  getEl('btnRedApply').onclick();
  assert.ok(/重新扫描/.test(getEl('redStatus').textContent), getEl('redStatus').textContent);
  assert.ok(doc.text.includes('李四') && !doc.text.includes('孙七'), '拒绝时不应替换');
  getEl('btnRedScan').onclick();
  const rows2 = redRows();
  const li = rows2.find(r => r.orig === '李四');
  assert.strictEqual(li.input.value, '孙七', '重新扫描应保留已填替换内容');
  getEl('btnRedApply').onclick();
  assert.ok(doc.text.includes('孙七') && !doc.text.includes('李四'), doc.text);
});

ok('无纯红文字：明确提示并禁用确定按钮', () => {
  doc.chars.forEach(c => { c.color = 0; });
  getEl('btnRedScan').onclick();
  assert.ok(/没有找到纯红色字体/.test(getEl('redStatus').textContent), getEl('redStatus').textContent);
  assert.strictEqual(getEl('btnRedApply').disabled, true);
  assert.strictEqual(redRows().length, 0);
});

console.log(passed + ' red taskpane tests passed');
