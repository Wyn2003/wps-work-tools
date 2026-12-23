/* AI助手面板冒烟测试：Node 桩模拟 DOM / WPS 文档 / fetch。
   验证：填密钥→获取模型列表→默认选 Flash→测试连接、401 提示不含密钥、
   流式对话（思考折叠/用量/操作按钮）、替换选中/插入/复制、停止生成、
   润色快捷指令带选中文字。测试密钥为假造字符串。 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const root = path.join(__dirname, '..');
const FAKE_KEY = 'sk-' + 'test'.repeat(6);

/* ---- DOM 桩 ---- */
function makeEl(id) {
  return {
    id: id || '', tagName: '', value: '', checked: false, disabled: false,
    textContent: '', className: '', title: '', type: 'text', style: {},
    onclick: null, onchange: null, children: [], parentNode: null,
    scrollTop: 0, scrollHeight: 999,
    addEventListener() {}, querySelector() { return null; },
    focus() {}, select() {}, setSelectionRange() {},
    click() { if (this.onclick) this.onclick(); },
    appendChild(ch) { ch.parentNode = this; this.children.push(ch); return ch; },
    removeChild(ch) { this.children = this.children.filter(c => c !== ch); ch.parentNode = null; return ch; },
    set innerHTML(v) { if (v === '') this.children = []; this._html = v; },
    get innerHTML() { return this._html || ''; },
  };
}
const els = {};
const defaults = {
  min: '1', max: '100', decimals: '2', count: '1', step: '0.05', separator: ' ',
  photoW: '14', photoH: '11', aiBase: 'https://api.deepseek.com',
};
function getEl(id) {
  if (!els[id]) { els[id] = makeEl(id); if (defaults[id] !== undefined) els[id].value = defaults[id]; }
  return els[id];
}
getEl('allowRepeat').checked = true;
getEl('aiKey').type = 'password';
const bodyEl = makeEl('body');
let execCopyCount = 0;

/* ---- 文档桩 ---- */
let selText = '这段文字写得不太通顺需要润色一下。';
let undoLog = [];
const selection = {
  Range: {
    get Text() { return selText; },
    set Text(v) { selText = v; },
  },
  Collapse() {},
};
const doc = { Name: '报告.docx', FullName: 'C:\\报告.docx', Content: { Text: '报告全文内容：工程名称为示例锅炉房，结论合格。' } };
const storage = {};
const Application = {
  ActiveDocument: doc,
  Selection: selection,
  PluginStorage: {
    getItem: k => (k in storage ? storage[k] : null),
    setItem: (k, v) => { storage[k] = v; },
  },
  UndoRecord: {
    StartCustomRecord(n) { undoLog.push('start:' + n); },
    EndCustomRecord() { undoLog.push('end'); },
  },
  Enum: { wdCollapseEnd: 0 },
};

/* ---- fetch 桩 ---- */
let fetchCalls = [];
let streamMode = 'normal'; /* normal | slow */
function sseChunk(obj) { return 'data: ' + JSON.stringify(obj) + '\n'; }
function streamResponse(chunks, delayMs) {
  let i = 0;
  return {
    ok: true, status: 200,
    text: () => Promise.resolve(chunks.join('')),
    body: {
      getReader() {
        return {
          read() {
            if (i >= chunks.length) return Promise.resolve({ done: true });
            const v = new TextEncoder().encode(chunks[i++]);
            if (delayMs) return new Promise(r => setTimeout(() => r({ done: false, value: v }), delayMs));
            return Promise.resolve({ done: false, value: v });
          },
          cancel() { i = chunks.length; return Promise.resolve(); },
        };
      },
    },
  };
}
function fetchMock(url, opts) {
  opts = opts || {};
  fetchCalls.push({ url, method: opts.method || 'GET', headers: opts.headers || {}, body: opts.body || '' });
  const auth = (opts.headers && opts.headers.Authorization) || '';
  if (auth.indexOf('badkey') >= 0) {
    return Promise.resolve({
      ok: false, status: 401,
      text: () => Promise.resolve('{"error":{"message":"Authentication Fails"}}'),
    });
  }
  if (/\/models$/.test(url)) {
    return Promise.resolve({
      ok: true, status: 200,
      text: () => Promise.resolve(JSON.stringify({
        data: [{ id: 'deepseek-v4-pro' }, { id: 'deepseek-v4-flash' }],
      })),
    });
  }
  const body = JSON.parse(opts.body || '{}');
  if (!body.stream) {
    return Promise.resolve({
      ok: true, status: 200,
      text: () => Promise.resolve(JSON.stringify({
        choices: [{ message: { content: '连接成功' } }],
        usage: { prompt_tokens: 5, completion_tokens: 2, total_tokens: 7 },
      })),
    });
  }
  if (streamMode === 'slow') {
    return Promise.resolve(streamResponse([
      sseChunk({ choices: [{ delta: { content: '第一段' } }] }),
      sseChunk({ choices: [{ delta: { content: '第二段' } }] }),
      'data: [DONE]\n',
    ], 25));
  }
  const wire =
    sseChunk({ choices: [{ delta: { reasoning_content: '先想想' } }] }) +
    sseChunk({ choices: [{ delta: { content: '```\n润色后的' } }] }) +
    sseChunk({ choices: [{ delta: { content: '正文。\n```' }, finish_reason: 'stop' }],
      usage: { prompt_tokens: 100, completion_tokens: 20, total_tokens: 120 } }) +
    'data: [DONE]\n';
  /* 在中间切一刀验证跨片解析 */
  return Promise.resolve(streamResponse([wire.slice(0, 50), wire.slice(50)]));
}

const windowStub = {
  Application, location: { hash: '#ai' },
  localStorage: { getItem: () => null, setItem() {} },
};
const sandbox = {
  window: windowStub,
  document: {
    getElementById: getEl,
    createElement: tag => { const el = makeEl(''); el.tagName = tag; return el; },
    body: bodyEl,
    execCommand: cmd => { if (cmd === 'copy') execCopyCount++; return true; },
  },
  navigator: {},
  console, setTimeout, Promise, TextEncoder, TextDecoder, AbortController,
  fetch: fetchMock,
};
sandbox.window.document = sandbox.document;
vm.createContext(sandbox);
for (const f of ['addon/js/random.js', 'addon/js/calc.js', 'addon/js/red.js',
  'addon/js/report.js', 'addon/js/ai.js', 'addon/js/taskpane.js']) {
  vm.runInContext(fs.readFileSync(path.join(root, f), 'utf8'), sandbox);
}
const tick = (ms) => new Promise(r => setTimeout(r, ms || 10));
let passed = 0;
function ok(name, cond) { assert.ok(cond, name); passed++; console.log('ok -', name); }
function chatBubbles() {
  return getEl('aiChat').children.map(w => {
    const bubble = w.children.find(c => c.className === 'bubble');
    const acts = w.children.find(c => c.className === 'acts');
    const usage = w.children.find(c => c.className === 'usage');
    const think = w.children.find(c => c.className === 'think');
    return { wrap: w, bubble, acts, usage, think };
  });
}

(async () => {
  ok('AI 页签打开且面板显示', getEl('paneAi').style.display === '');
  getEl('btnAiGoSettings').onclick();
  ok('AI 页“去设置”跳到独立设置页', getEl('paneSettings').style.display === '' && getEl('paneAi').style.display === 'none');
  getEl('tabAi').onclick();
  ok('设置页切回 AI 页', getEl('paneAi').style.display === '');

  /* 填密钥 → 获取模型 */
  getEl('aiKey').value = FAKE_KEY;
  getEl('btnAiModels').onclick();
  await tick(20);
  const modelCall = fetchCalls.find(c => /\/models$/.test(c.url));
  ok('获取模型调用 GET /models 且带 Bearer 密钥',
    modelCall && modelCall.method === 'GET' && modelCall.headers.Authorization === 'Bearer ' + FAKE_KEY);
  ok('模型下拉含 Pro/Flash 且默认选 Flash',
    getEl('aiModel').children.length === 2 && getEl('aiModel').value === 'deepseek-v4-flash');
  ok('状态栏提示可选 Pro/Flash 且不含密钥',
    /可用模型/.test(getEl('settingsStatus').textContent) && getEl('settingsStatus').textContent.indexOf(FAKE_KEY) < 0);
  ok('AI 页显示当前模型', /deepseek-v4-flash/.test(getEl('aiModelInfo').textContent));
  ok('密钥已存本机存储', (storage['WpsWorkTools_ai_v1'] || '').indexOf(FAKE_KEY) >= 0);

  /* 测试连接 */
  getEl('btnAiTest').onclick();
  await tick(20);
  ok('测试连接成功提示含模型与用量', /连接成功/.test(getEl('settingsStatus').textContent) &&
    /deepseek-v4-flash/.test(getEl('settingsStatus').textContent));

  /* 401：密钥无效提示且不回显密钥 */
  getEl('aiKey').value = 'sk-badkey-' + 'x'.repeat(10);
  getEl('btnAiModels').onclick();
  await tick(20);
  ok('401 提示密钥无效且不含密钥明文', /密钥无效/.test(getEl('settingsStatus').textContent) &&
    getEl('settingsStatus').textContent.indexOf('badkey') < 0);
  getEl('aiKey').value = FAKE_KEY;

  /* 润色快捷指令：带选中文字，流式回复 */
  fetchCalls = [];
  getEl('aiQuickPolish').onclick();
  await tick(30);
  const chatCall = fetchCalls.find(c => /chat\/completions$/.test(c.url));
  const sentBody = JSON.parse(chatCall.body);
  const lastMsg = sentBody.messages[sentBody.messages.length - 1].content;
  ok('润色请求带选中文字与指令且流式', sentBody.stream === true &&
    lastMsg.indexOf('【选中的文字】') >= 0 && lastMsg.indexOf('这段文字写得不太通顺') >= 0);
  let msgs = chatBubbles();
  let aiMsg = msgs[msgs.length - 1];
  ok('流式正文完整显示', aiMsg.bubble.textContent.indexOf('润色后的正文') >= 0);
  ok('思考过程折叠区有内容', aiMsg.think && aiMsg.think.style.display === '' &&
    aiMsg.think.children[1].textContent === '先想想');
  ok('显示 token 用量', aiMsg.usage && /120 tokens/.test(aiMsg.usage.textContent));
  ok('回复带替换/插入/复制按钮', aiMsg.acts && aiMsg.acts.children.length === 3);

  /* 替换选中文字：去掉代码围栏、一步撤销 */
  aiMsg.acts.children[0].onclick();
  ok('替换选中文字写入清洗后正文', selText === '润色后的正文。');
  ok('替换走 UndoRecord 一步撤销', undoLog.join('|').indexOf('start:AI替换选中文字') >= 0);

  /* 插入到光标处 + 复制 */
  selText = '';
  aiMsg.acts.children[1].onclick();
  ok('插入到光标处写入正文', selText === '润色后的正文。');
  aiMsg.acts.children[2].onclick();
  await tick(10);
  ok('复制按钮走剪贴板', execCopyCount >= 1);

  /* 停止生成：慢流中途停止，保留已生成部分 */
  streamMode = 'slow';
  getEl('aiInput').value = '继续分析';
  getEl('btnAiSend').onclick();
  await tick(35);
  getEl('btnAiStop').onclick();
  await tick(80);
  msgs = chatBubbles();
  aiMsg = msgs[msgs.length - 1];
  ok('停止生成保留已生成部分并出按钮',
    aiMsg.bubble.textContent.indexOf('第一段') >= 0 && !!aiMsg.acts);
  ok('停止后发送按钮恢复可用', getEl('btnAiSend').disabled === false);
  streamMode = 'normal';

  /* 清除密钥 */
  getEl('btnAiKeyClear').onclick();
  ok('清除密钥后输入框与存储为空', getEl('aiKey').value === '' &&
    (storage['WpsWorkTools_ai_v1'] || '').indexOf(FAKE_KEY) < 0);

  console.log('ai_taskpane.test.js 全部通过（' + passed + ' 项）');
})().catch(e => { console.error(e); process.exit(1); });
