/* 报告汇总面板冒烟测试：Node 桩模拟 WPS 文字 FileDialog / 只读打开 / DOM。
   验证：页签显示、多选批量提取（含失败行）、缺项红底与编辑补填、
   删除行、导出 Excel 文件名与内容、提取当前文档、取消处理、复制 TSV。 */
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
    title: '', href: '', download: '', style: {}, onclick: null, onchange: null, oninput: null,
    children: [], parentNode: null, colSpan: 1,
    addEventListener() {}, querySelector() { return null; },
    focus() {}, select() {}, setSelectionRange() {}, click() { this._clicked = true; },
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
const bodyEl = makeEl('body');
let execCopyCount = 0;
const createdEls = [];

/* ---- 文档桩 ---- */
function makeDoc(name, fullName, text, tables) {
  return {
    Name: name, FullName: fullName, closed: false,
    Content: { Text: text },
    Tables: {
      Count: tables.length,
      Item: i => ({
        Rows: {
          Count: tables[i - 1].length,
          Item: r => ({
            Cells: {
              Count: tables[i - 1][r - 1].length,
              Item: c => ({ Range: { Text: tables[i - 1][r - 1][c - 1] + '\r\a' } }),
            },
          }),
        },
      }),
    },
    Close() { this.closed = true; },
  };
}
const docA = makeDoc('甲报告.docx', 'C:\\报告\\甲报告.docx',
  '工程名称：甲项目鉴定报告 工程地点：甲市甲路1号 鉴定项目：房屋危险性鉴定 委托单位（个人）：张三 报告日期：2026年10月21日',
  [[['委托单位', '张三'], ['检查日期', '2026年10月19日']]]);
const currentDoc = makeDoc('当前报告.docx', 'C:\\报告\\当前报告.docx',
  '项目名称：当前项目 委托单位：某某公司 检测日期：2026-09-01 报告日期：2026-09-05', []);
let openPaths = [];
const Application = {
  ActiveDocument: currentDoc,
  Documents: {
    Count: 1,
    Item: () => currentDoc,
    Open(p) {
      openPaths.push(p);
      if (/损坏/.test(p)) throw new Error('文件已损坏，无法打开');
      if (/甲报告/.test(p)) return docA;
      return makeDoc(path.basename(p), p, '工程名称：乙项目 委托单位：李四 检测日期：2026/8/1 报告日期：2026/8/3', []);
    },
  },
  FileDialog() {
    return {
      Title: '', AllowMultiSelect: false,
      Filters: { Clear() {}, Add() {} },
      Show: () => -1,
      SelectedItems: {
        Count: 2,
        Item: i => ['C:\\报告\\甲报告.docx', 'C:\\报告\\损坏报告.docx'][i - 1],
      },
    };
  },
  PluginStorage: { getItem: () => null, setItem() {} },
  Enum: {},
};

/* ---- Blob / URL 桩 ---- */
let lastBlob = null, lastUrl = null;
class BlobStub { constructor(parts, opts) { this.parts = parts; this.type = opts && opts.type; lastBlob = this; } }
const URLStub = {
  createObjectURL(b) { lastUrl = 'blob:mock'; return lastUrl; },
  revokeObjectURL() {},
};

const windowStub = { Application, location: { hash: '#report' }, localStorage: { getItem: () => null, setItem() {} } };
const sandbox = {
  window: windowStub,
  document: {
    getElementById: getEl,
    createElement: tag => { const el = makeEl(''); el.tagName = tag; createdEls.push(el); return el; },
    body: bodyEl,
    execCommand: cmd => { if (cmd === 'copy') execCopyCount++; return true; },
  },
  navigator: {},
  Blob: BlobStub,
  URL: URLStub,
  console, setTimeout,
};
sandbox.window.document = sandbox.document;
vm.createContext(sandbox);
for (const f of ['addon/js/random.js', 'addon/js/calc.js', 'addon/js/red.js', 'addon/js/report.js', 'addon/js/taskpane.js']) {
  vm.runInContext(fs.readFileSync(path.join(root, f), 'utf8'), sandbox);
}
const tick = () => new Promise(r => setTimeout(r, 5));
let passed = 0;
async function ok(name, fn) { await fn(); passed++; console.log('ok - ' + name); }
function reportRows() {
  const wrap = getEl('reportWrap');
  if (!wrap.children.length) return [];
  const tbody = wrap.children[0].children[1];
  return tbody.children.map(tr => tr.children.slice(1, 9).map(td => td.children[0]));
}

(async () => {
  await ok('文字模式打开报告汇总页签', async () => {
    assert.strictEqual(getEl('paneReport').style.display, '');
    assert.strictEqual(getEl('tabReport').className, 'on');
  });

  await ok('多选批量提取：成功一行 + 失败一行，原文件只读关闭', async () => {
    getEl('btnReportPick').onclick();
    await tick(); await tick(); await tick();
    const rows = reportRows();
    assert.strictEqual(rows.length, 2);
    assert.strictEqual(rows[0][0].value, '甲报告');
    assert.strictEqual(rows[0][1].value, '甲项目鉴定报告');
    assert.strictEqual(rows[0][2].value, '甲市甲路1号');
    assert.strictEqual(rows[0][3].value, '房屋危险性鉴定');
    assert.strictEqual(rows[0][4].value, '张三');
    assert.strictEqual(rows[0][5].value, '');
    assert.strictEqual(rows[0][5].className, 'miss', '缺项应红底');
    assert.strictEqual(rows[0][6].value, '2026-10-19');
    assert.strictEqual(rows[0][7].value, '2026-10-21');
    assert.strictEqual(rows[1][0].value, '损坏报告');
    assert.ok(/失败 1 份/.test(getEl('reportStatus').textContent), getEl('reportStatus').textContent);
    assert.strictEqual(docA.closed, true, '提取后应关闭只读打开的文档');
    assert.strictEqual(currentDoc.closed, false, '用户正在编辑的文档不能关');
  });

  await ok('编辑补填缺项后红底消失，导出 Excel 用编辑后值', async () => {
    const rows = reportRows();
    rows[0][5].value = '王五';
    rows[0][5].oninput();
    assert.strictEqual(rows[0][5].className, '');
    getEl('btnReportExport').onclick();
    assert.ok(lastBlob, '应生成 Blob');
    assert.ok(/spreadsheetml/.test(lastBlob.type));
    const bytes = lastBlob.parts[0];
    assert.strictEqual(bytes[0], 0x50); assert.strictEqual(bytes[1], 0x4B);
    const anchor = createdEls.filter(e => e.tagName === 'a').pop();
    assert.ok(/^报告汇总-\d{8}\.xlsx$/.test(anchor.download), anchor.download);
    assert.strictEqual(anchor._clicked, true);
    assert.ok(/已导出 Excel/.test(getEl('reportStatus').textContent), getEl('reportStatus').textContent);
    /* xlsx 内含补填的委托人 */
    assert.ok(Buffer.from(bytes).toString('utf8').includes('王五'));
  });

  await ok('删除失败行、提取当前文档追加一行、复制 TSV', async () => {
    const wrap = getEl('reportWrap');
    const tbody = wrap.children[0].children[1];
    const delBtn = tbody.children[1].children[9].children[0];
    delBtn.onclick();
    assert.strictEqual(reportRows().length, 1);
    getEl('btnReportCurrent').onclick();
    const rows = reportRows();
    assert.strictEqual(rows.length, 2);
    assert.strictEqual(rows[1][0].value, '当前报告');
    assert.strictEqual(rows[1][1].value, '当前项目');
    assert.strictEqual(rows[1][6].value, '2026-09-01');
    execCopyCount = 0;
    getEl('btnReportCopy').onclick();
    await tick();
    assert.strictEqual(execCopyCount, 1);
    assert.ok(/已复制汇总表 2 行/.test(getEl('reportStatus').textContent), getEl('reportStatus').textContent);
  });

  await ok('清空重来', async () => {
    getEl('btnReportClear').onclick();
    assert.strictEqual(reportRows().length, 0);
    assert.ok(/已清空/.test(getEl('reportStatus').textContent));
  });

  console.log(passed + ' report taskpane tests passed');
})().catch(e => { console.error(e); process.exit(1); });
