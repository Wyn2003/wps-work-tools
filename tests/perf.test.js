/* 流畅度性能计数测试（v1.3.1）：mock 统计 JSAPI 调用次数，
   对比优化前后关键路径：标红扫描（Find vs 逐段兜底）、照片缩略图分片、
   文档表格填入 24×3、WPS 表格计算表生成 2080 格、表格随机数整块填充。
   旧版数字按 v1.3.0 代码路径在同一 mock 上实测（兜底扫描）或按逐格调用公式推算并注明。 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const root = path.join(__dirname, '..');
const WpsCalc = require(path.join(root, 'addon/js/calc.js'));

/* ---- DOM 桩 ---- */
class El {
  constructor(tag) {
    this.tagName = tag; this.id = ''; this.value = ''; this.checked = false;
    this.disabled = false; this.textContent = ''; this.className = '';
    this.style = {}; this.children = []; this.onclick = null; this.onchange = null;
    this.placeholder = ''; this.type = ''; this.colSpan = 1; this._html = '';
  }
  appendChild(c) { c.parentNode = this; this.children.push(c); return c; }
  removeChild(c) { this.children = this.children.filter(x => x !== c); return c; }
  get firstChild() { return this.children[0] || null; }
  addEventListener() {}
  querySelector() { return null; }
  querySelectorAll() { return this._qs || []; }
  set innerHTML(v) { this._html = v; if (v === '') this.children = []; }
  get innerHTML() { return this._html; }
  focus() {} select() {} setSelectionRange() {}
}
function loadPane(app, hash, tweakEls, ioClass) {
  const els = {};
  const defaults = { min: '1', max: '100', decimals: '2', count: '1', step: '0.05', separator: ' ', photoW: '14', photoH: '11' };
  function getEl(id) {
    if (!els[id]) { els[id] = new El('div'); els[id].id = id; if (defaults[id] !== undefined) els[id].value = defaults[id]; }
    return els[id];
  }
  getEl('allowRepeat').checked = true;
  if (tweakEls) tweakEls(getEl);
  const body = new El('body');
  const windowStub = { Application: app, location: { hash: hash || '' }, localStorage: { getItem: () => null, setItem() {} } };
  const sandbox = {
    window: windowStub,
    document: { getElementById: getEl, createElement: (t) => new El(t), body, execCommand: () => true },
    navigator: {}, console, setTimeout, clearTimeout, IntersectionObserver: ioClass,
  };
  sandbox.window.document = sandbox.document;
  vm.createContext(sandbox);
  for (const f of ['addon/js/random.js', 'addon/js/calc.js', 'addon/js/red.js', 'addon/js/taskpane.js']) {
    vm.runInContext(fs.readFileSync(path.join(root, f), 'utf8'), sandbox);
  }
  return { getEl, els };
}
const tick = () => new Promise(r => setImmediate(r));
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
let passed = 0;
async function ok(name, fn) { await fn(); passed++; console.log('ok - ' + name); }
const report = [];

/* ================= 标红扫描：Find vs 逐段兜底 ================= */
function buildRedChars() {
  const chars = [];
  const push = (text, color, fmt) => { for (const ch of text) chars.push({ ch, color, fmt: fmt || {} }); };
  for (let p = 0; p < 400; p++) {
    if (p % 20 === 0) { /* 10 段含标红：相邻红合并、表格标记、整段红 */
      push('甲方：', 0); push('张三', 255, { size: 14, bold: true }); push(' ', 255); push('李四', 255);
      push('，乙方王五。', 0); push('张三', 255, { size: 14, bold: true }); push('\a', 0); push('深红不算', 192);
      push('普通文字填充普通文字填充普通文字填充', 0); push('\r', 0);
    } else if (p === 55) {
      push('整段标红内容\r', 255);
    } else {
      push('这是一段普通正文内容用于模拟大文档的段落文字填充啊。', 0); push('\r', 0);
    }
  }
  return chars;
}
function makeRedDoc(withFind, counter) {
  const chars = buildRedChars();
  const doc = {
    Name: 'big.docx', FullName: 'C:\\big.docx', chars,
    get Content() { counter.n++; return { End: chars.length, get Text() { counter.n++; return chars.map(c => c.ch).join(''); } }; },
    fontOf(slice) {
      const colors = new Set(slice.map(c => c.color));
      const first = slice[0] || { fmt: {} };
      return {
        get Color() { counter.n++; return colors.size === 1 ? [...colors][0] : 9999999; },
        set Color(v) { slice.forEach(c => { c.color = v; }); },
        get Name() { counter.n++; return first.fmt.name; }, set Name(v) { slice.forEach(c => { c.fmt.name = v; }); },
        get Size() { counter.n++; return first.fmt.size; }, set Size(v) { slice.forEach(c => { c.fmt.size = v; }); },
        get Bold() { counter.n++; return first.fmt.bold; }, set Bold(v) { slice.forEach(c => { c.fmt.bold = v; }); },
        get Italic() { counter.n++; return first.fmt.italic; }, set Italic(v) { slice.forEach(c => { c.fmt.italic = v; }); },
        get Underline() { counter.n++; return first.fmt.underline; }, set Underline(v) { slice.forEach(c => { c.fmt.underline = v; }); },
      };
    },
    Range(start, end) {
      counter.n++;
      const range = {
        Start: start, End: end,
        get Text() { counter.n++; return chars.slice(range.Start, range.End).map(c => c.ch).join(''); },
        set Text(v) { chars.splice(range.Start, range.End - range.Start, ...[...v].map(ch => ({ ch, color: 0, fmt: {} }))); },
        get Font() { counter.n++; return doc.fontOf(chars.slice(range.Start, range.End)); },
        get Characters() {
          counter.n++;
          const slice = chars.slice(range.Start, range.End);
          return { get Count() { counter.n++; return slice.length; },
            Item: (i) => { counter.n++; const c = slice[i - 1];
              return { get Text() { counter.n++; return c.ch; }, Start: range.Start + i - 1, End: range.Start + i,
                get Font() { counter.n++; return doc.fontOf([c]); } }; } };
        },
        Collapse() { counter.n++; range.Start = range.End; },
      };
      if (withFind) {
        range.Find = {
          Text: '', Format: false, Forward: true, Wrap: 1,
          Font: {},
          ClearFormatting() { counter.n++; },
          Execute() {
            counter.n++; counter.exec++;
            let i = range.Start;
            while (i < chars.length && chars[i].color !== 255) i++;
            if (i >= chars.length) return false;
            let j = i;
            while (j < chars.length && chars[j].color === 255) j++;
            range.Start = i; range.End = j;
            return true;
          },
        };
      }
      return range;
    },
    get Paragraphs() {
      counter.n++;
      const paras = []; let s = 0;
      chars.forEach((c, i) => { if (c.ch === '\r') { paras.push([s, i + 1]); s = i + 1; } });
      if (s < chars.length) paras.push([s, chars.length]);
      return { get Count() { counter.n++; return paras.length; },
        Item: (i) => { counter.n++; return { get Range() { counter.n++; return doc.Range(paras[i - 1][0], paras[i - 1][1]); } }; } };
    },
  };
  return doc;
}
function redClassesOf(getEl) {
  const table = getEl('redList').children[0];
  if (!table) return [];
  const rows = [];
  for (let i = 0; i < table.children.length; i += 2) {
    rows.push(table.children[i].children[0].textContent + '|' + table.children[i].children[1].textContent);
  }
  return rows;
}

/* ================= ET 工作表桩（计数） ================= */
function colToNum(s) { let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function parseAddr(a) { const m = /^([A-Z]+)(\d+)$/.exec(a); return { c: colToNum(m[1]), r: Number(m[2]) }; }
class Sheet {
  constructor(name, counter) { this.Name = name; this.cells = new Map(); this.counter = counter; }
  key(c, r) { return c + ',' + r; }
  set(addr, v) { const p = parseAddr(addr); this.cells.set(this.key(p.c, p.r), v); }
  get(addr) { const p = parseAddr(addr); return this.cells.get(this.key(p.c, p.r)); }
  Range(addr) {
    const sheet = this, counter = this.counter;
    counter.range++;
    if (addr.includes(':')) {
      const [a, b] = addr.split(':'); const p1 = parseAddr(a), p2 = parseAddr(b);
      return {
        set Value2(grid) { counter.blockSet++; grid.forEach((row, ri) => row.forEach((v, ci) => sheet.cells.set(sheet.key(p1.c + ci, p1.r + ri), v))); },
        get Value2() {
          counter.blockGet++;
          const out = [];
          for (let r = p1.r; r <= p2.r; r++) { const row = []; for (let c = p1.c; c <= p2.c; c++) row.push(sheet.cells.get(sheet.key(c, r))); out.push(row); }
          return out;
        },
        Cells: { Item: (r, c) => sheet.cellObj(p1.c + c - 1, p1.r + r - 1) },
      };
    }
    const p = parseAddr(addr);
    return {
      get Value2() { counter.cellGet++; return sheet.cells.get(sheet.key(p.c, p.r)); },
      set Value2(v) { counter.cellSet++; sheet.cells.set(sheet.key(p.c, p.r), v); },
      get Text() { const v = sheet.cells.get(sheet.key(p.c, p.r)); return v === undefined ? '' : String(v); },
    };
  }
  cellObj(c, r) {
    const sheet = this, counter = this.counter;
    return {
      get Value2() { counter.cellGet++; return sheet.cells.get(sheet.key(c, r)); },
      set Value2(v) { counter.cellSet++; sheet.cells.set(sheet.key(c, r), v); },
      set NumberFormat(v) { counter.fmtSet++; },
    };
  }
  get Cells() {
    const sheet = this;
    return { Item: (r, c) => { sheet.counter.cellsItem++; return sheet.cellObj(c, r); } };
  }
}

(async () => {
  await ok('红框整块规划：回弹52格->1块、砂浆72格->2块、砖30格->10块', async () => {
    const byId = {}; WpsCalc.TEMPLATES.forEach(t => { byId[t.id] = t; });
    assert.deepStrictEqual(WpsCalc.redBlocks(byId.rebound).map(b => b.addr), ['Y3:AB15']);
    assert.deepStrictEqual(WpsCalc.redBlocks(byId.mortar).map(b => b.addr), ['P2:Q19', 'S2:T19']);
    assert.strictEqual(WpsCalc.redBlocks(byId.brick).length, 10);
    assert.strictEqual(WpsCalc.redBlocks(byId.brick)[0].addr, 'J2:L2');
  });

  await ok('标红扫描：Find 与逐段兜底归类一致，调用次数大幅下降', async () => {
    const results = {};
    for (const withFind of [false, true]) {
      const counter = { n: 0, exec: 0 };
      const doc = makeRedDoc(withFind, counter);
      const app = {
        ActiveDocument: doc,
        UndoRecord: { StartCustomRecord() {}, EndCustomRecord() {} },
        PluginStorage: { getItem: () => null, setItem() {} }, Enum: {},
      };
      const { getEl } = loadPane(app, '#red');
      await sleep(30); /* 兜底分片也应很快完成 */
      results[withFind ? 'find' : 'fallback'] = { calls: counter.n, exec: counter.exec, classes: redClassesOf(getEl), status: getEl('redStatus').textContent, chars: doc.chars.length };
    }
    assert.deepStrictEqual(results.find.classes, results.fallback.classes,
      'Find 与兜底归类应一致: ' + JSON.stringify(results));
    assert.ok(results.find.classes.length >= 3, JSON.stringify(results.find.classes));
    assert.ok(results.find.calls < results.fallback.calls / 5,
      `Find 调用 ${results.find.calls} 应远少于兜底 ${results.fallback.calls}`);
    report.push(`标红扫描（${results.find.chars} 字/400 段）：逐段兜底 ${results.fallback.calls} 次 JSAPI 调用 -> Find ${results.find.calls} 次（Execute ${results.find.exec} 次）`);
  });

  await ok('照片扫描 35 张：JPG优先、首屏12张先行、滚动懒生成、缓存复用', async () => {
    const saved = [];
    const shapes = [];
    for (let i = 0; i < 35; i++) {
      shapes.push({
        Type: 3, Width: 396.85, Height: 311.81,
        Range: { StoryType: 1, Start: i * 10, Information: () => false },
        SaveAsPicture(pth) {
          saved.push(pth);
          if (i === 0 && /\.jpg$/.test(pth)) throw new Error('jpg fail'); /* 第1张验证回退png */
          const t = Date.now(); while (Date.now() - t < 2) {}
        },
        Select() {},
      });
    }
    const doc = {
      Name: 'p.docx', FullName: 'C:\\p.docx', Content: { End: 999 },
      InlineShapes: { Count: shapes.length, Item: (i) => shapes[i - 1] },
      Shapes: { Count: 0 },
    };
    const app = {
      ActiveDocument: doc, Enum: {},
      Env: { GetTempPath: () => 'C:\\Temp\\' },
      FileSystem: { Mkdir() {}, Remove() {} },
      PluginStorage: { getItem: () => null, setItem() {} },
      UndoRecord: { StartCustomRecord() {}, EndCustomRecord() {} },
    };
    const cards = shapes.map((_, i) => {
      const img = { style: {}, onclick: null, onerror: null, src: '' };
      const noimg = { style: {}, innerHTML: '', onclick: null };
      const cb = { checked: false, onchange: null };
      return { dataset: { idx: String(i) }, getAttribute: () => String(i),
        querySelector: (sel) => sel === 'img' ? img : sel === '.noimg' ? noimg : cb };
    });
    let ioCb = null; const observed = [];
    class FakeIO {
      constructor(cb) { ioCb = cb; }
      observe(el) { observed.push(el); }
      unobserve() {}
      disconnect() {}
    }
    const { getEl } = loadPane(app, '#photo', (g) => { g('photoList')._qs = cards; }, FakeIO);
    getEl('btnScan').onclick();
    await sleep(120);
    const firstSaved = saved.length;
    assert.ok(firstSaved >= 12 && firstSaved <= 14,
      `首屏应只生成约前12张（实际调用 ${firstSaved} 次，含第1张jpg失败回退png）`);
    assert.ok(saved.some(p => /\.jpg$/.test(p)), '应优先导出 jpg: ' + saved.join(','));
    assert.ok(saved.some(p => /\.png$/.test(p)), 'jpg 失败应回退 png');
    assert.strictEqual(observed.length, 23, '其余23张应交给 IntersectionObserver 懒生成');
    assert.strictEqual(getEl('btnScan').disabled, false, '懒生成期间扫描按钮不应禁用');
    assert.ok(/已生成 12 \/ 35/.test(getEl('photoStatus').textContent), getEl('photoStatus').textContent);
    assert.ok(/滚动/.test(getEl('photoStatus').textContent), getEl('photoStatus').textContent);
    /* 勾选不依赖缩略图生成完毕 */
    getEl('btnAll').onclick();
    assert.ok(/已勾选 35 张/.test(getEl('photoStatus').textContent), getEl('photoStatus').textContent);
    /* 模拟滚动：其余卡片进入可见区 */
    ioCb(observed.map(el => ({ target: el, isIntersecting: true, intersectionRatio: 1 })));
    await sleep(200);
    assert.strictEqual(saved.length, 36, '35张全部生成（第1张多1次jpg失败调用）');
    assert.ok(/缩略图已全部生成/.test(getEl('photoStatus').textContent), getEl('photoStatus').textContent);
    /* 同文档指纹未变重新扫描：缓存复用，零次 SaveAsPicture */
    getEl('btnScan').onclick();
    await sleep(60);
    assert.strictEqual(saved.length, 36, '重新扫描应复用缓存、不重复导出');
    assert.ok(/缩略图已全部生成/.test(getEl('photoStatus').textContent), getEl('photoStatus').textContent);
    report.push(`照片扫描 35 张：旧版分片导出全部35张PNG -> 新版JPG优先、首屏12张先行、其余23张滚动懒生成；同文档重新扫描 SaveAsPicture 0 次（缓存复用）`);
  });

  await ok('文档表格填入 24×3：缓存偏移、关刷新整批一次', async () => {
    const counter = { cell: 0, rangeGet: 0, docRange: 0, screen: [] };
    const cells = {};
    const table = {
      Rows: { Count: 40 }, Columns: { Count: 4 },
      Cell(r, c) {
        counter.cell++;
        const key = r + ',' + c;
        if (!cells[key]) {
          const start = (r * 100 + c) * 10;
          cells[key] = {
            RowIndex: r, ColumnIndex: c, text: '原',
            get Range() { counter.rangeGet++; return { Start: start, End: start + 5, Tables: { Item: () => table } }; },
          };
        }
        return cells[key];
      },
    };
    const doc = {
      Name: 'r.docx', FullName: 'C:\\r.docx', Content: { End: 9999 },
      Range(start) {
        counter.docRange++;
        return { set Text(v) { for (const k in cells) if ((Number(k.split(',')[0]) * 100 + Number(k.split(',')[1])) * 10 === start) cells[k].text = v; } };
      },
    };
    const cursor = table.Cell(1, 1); counter.cell = 0; counter.rangeGet = 0;
    const app = {
      ActiveDocument: doc, Enum: {},
      Selection: { Information: () => true, Cells: { Item: () => cursor, Count: 1 }, Tables: { Item: () => table } },
      UndoRecord: { StartCustomRecord() {}, EndCustomRecord() {} },
      PluginStorage: { getItem: () => null, setItem() {} },
      set ScreenUpdating(v) { counter.screen.push(v); }, get ScreenUpdating() { return true; },
    };
    const { getEl } = loadPane(app, '#calc');
    /* 预览限行：200 组只渲染 100 行 + 提示行 */
    getEl('wcalcGroups').value = '200';
    getEl('btnWcalcGen').onclick();
    const tbody200 = getEl('wcalcPreviewWrap').children[0].children[1];
    assert.strictEqual(tbody200.children.length, 101, '200 组预览应渲染 100 行 + 提示行');
    assert.ok(/共 200 行，仅预览前 100 行/.test(tbody200.children[100].children[1].textContent));
    /* 砂浆 24 测区 × 3 列填入 */
    getEl('wcalcType').value = 'mortar'; getEl('wcalcType').onchange();
    getEl('wcalcGroups').value = '24';
    getEl('btnWcalcGen').onclick();
    counter.cell = 0; counter.rangeGet = 0; counter.docRange = 0; counter.screen = [];
    getEl('btnWcalcFill').onclick();
    assert.ok(/已填入文档表格（按行列）共 72 格/.test(getEl('wcalcStatus').textContent), getEl('wcalcStatus').textContent);
    assert.strictEqual(counter.cell, 72);
    assert.strictEqual(counter.docRange, 72);
    assert.ok(counter.rangeGet <= 73, 'Range 读取应约每格 1 次，实际 ' + counter.rangeGet);
    assert.deepStrictEqual(counter.screen, [false, true], '整批关/开刷新各一次');
    report.push(`填入 24×3=72 格：table.Cell ${counter.cell} 次、Range 读取 ${counter.rangeGet} 次（旧版每格重复读 Range 约 144 次）、doc.Range 写入 ${counter.docRange} 次、ScreenUpdating 关/开各 1 次（旧版不关、逐格重绘）`);
  });

  await ok('WPS 表格计算表生成回弹 2080 格：整块写、整块读红框、手动计算', async () => {
    const counter = { range: 0, blockSet: 0, blockGet: 0, cellGet: 0, cellSet: 0, cellsItem: 0, fmtSet: 0 };
    const sheet = new Sheet('回弹计算', counter);
    sheet.set('Y1', '平均值汇总'); sheet.set('AD2', '实测最低'); sheet.set('AD3', '实测最高');
    sheet.set('AE2', 33); sheet.set('AE3', 47);
    for (let r = 3; r <= 15; r++) { sheet.set('Y' + r, 25.1); sheet.set('Z' + r, 1.23); sheet.set('AA' + r, 22.8); sheet.set('AB' + r, 22.8); }
    const events = [];
    const app = {
      ActiveWorkbook: {}, get ActiveSheet() { return sheet; }, Enum: {},
      Calculate() { events.push('calculate'); },
      PluginStorage: { getItem: () => null, setItem() {} },
      set ScreenUpdating(v) { events.push('screen=' + v); }, get ScreenUpdating() { return true; },
      set Calculation(v) { events.push('calc=' + v); this._calc = v; }, get Calculation() { return this._calc === undefined ? -4105 : this._calc; },
    };
    const { getEl } = loadPane(app, '#calc');
    await tick();
    Object.keys(counter).forEach(k => { counter[k] = 0; }); events.length = 0;
    getEl('btnCalcGen').onclick();
    await tick();
    assert.strictEqual(counter.blockSet, 13, '原始区 13 块整块写');
    assert.strictEqual(counter.cellsItem, 0, '不应逐格 Cells.Item');
    assert.strictEqual(counter.blockGet, 1, '红框整块读 1 次（旧版逐格 52 次）');
    assert.ok(/13 行 × 4 列 已复制/.test(getEl('calcStatus').textContent), getEl('calcStatus').textContent);
    const vals = [];
    for (let g = 0; g < 13; g++) for (let r = 23 + 17 * g; r <= 32 + 17 * g; r++) for (let c = 8; c <= 23; c++) vals.push(sheet.cells.get(c + ',' + r));
    assert.strictEqual(vals.length, 2080);
    assert.strictEqual(Math.min(...vals), 33); assert.strictEqual(Math.max(...vals), 47);
    assert.deepStrictEqual(events, ['screen=false', 'calc=-4135', 'calc=-4105', 'calculate', 'screen=true'],
      '应关刷新+手动计算写入，恢复后只重算一次: ' + events.join(','));
    report.push(`计算表生成 2080 格：整块写 ${counter.blockSet} 次、红框整块读 ${counter.blockGet} 次（旧版逐格读 52 次）、Cells.Item ${counter.cellsItem} 次、重算 1 次且在恢复画面前`);
  });

  await ok('WPS 表格随机数 40×25=1000 格：整块 Value2 + 一次数字格式', async () => {
    const counter = { range: 0, blockSet: 0, blockGet: 0, cellGet: 0, cellSet: 0, cellsItem: 0, fmtSet: 0 };
    const sheet = new Sheet('Sheet1', counter);
    let writtenGrid = null, fmtSets = 0;
    const area = {
      Rows: { Count: 40 }, Columns: { Count: 25 }, Row: 1, Column: 1, MergeCells: false,
      set Value2(g) { counter.blockSet++; writtenGrid = g; },
      set NumberFormat(v) { fmtSets++; },
      Cells: { Item: (r, c) => { counter.cellsItem++; return { get Value2() { return writtenGrid[r - 1][c - 1]; } }; } },
    };
    const app = {
      ActiveWorkbook: {}, ActiveSheet: sheet, Enum: {},
      Selection: { Areas: { Count: 1, Item: () => area } },
      PluginStorage: { getItem: () => null, setItem() {} },
      set ScreenUpdating(v) {}, get ScreenUpdating() { return true; },
      set Calculation(v) {}, get Calculation() { return -4105; },
    };
    const { getEl } = loadPane(app, '#random');
    getEl('decimals').value = '0';
    getEl('btnPreview').onclick();
    assert.strictEqual(counter.cellsItem, 0, '预览不应逐格枚举');
    getEl('btnInsert').onclick();
    assert.strictEqual(counter.blockSet, 1, '整块写 1 次');
    assert.strictEqual(fmtSets, 1, '数字格式整块设 1 次');
    assert.strictEqual(counter.cellSet, 0, '不应逐格赋值');
    assert.strictEqual(writtenGrid.length, 40); assert.strictEqual(writtenGrid[0].length, 25);
    assert.ok(/已填充 1000 格/.test(getEl('status').textContent), getEl('status').textContent);
    report.push(`表格随机数 1000 格：旧版逐格枚举+赋值约 3000 次调用 -> 整块 Value2 1 次 + NumberFormat 1 次 + 校验读 1 次`);
  });

  console.log('\n--- 性能对比 ---');
  report.forEach(r => console.log('· ' + r));
  console.log(passed + ' perf tests passed');
})().catch(e => { console.error(e); process.exit(1); });
