/* AI助手纯函数测试：模型列表/默认选择、请求构造、SSE 分片解析、
   错误分类、回复清洗、上下文截断、密钥脱敏。 */
'use strict';
const assert = require('assert');
const Ai = require('../addon/js/ai.js');
let passed = 0;
function t(name, fn) { fn(); passed++; console.log('ok -', name); }

t('接口地址归一化与 URL 构造', () => {
  assert.strictEqual(Ai.normalizeBase(''), 'https://api.deepseek.com');
  assert.strictEqual(Ai.normalizeBase('https://api.deepseek.com/'), 'https://api.deepseek.com');
  assert.strictEqual(Ai.normalizeBase('https://api.deepseek.com/chat/completions'), 'https://api.deepseek.com');
  assert.strictEqual(Ai.modelsUrl('https://api.deepseek.com'), 'https://api.deepseek.com/models');
  assert.strictEqual(Ai.chatUrl('https://api.deepseek.com/v1/'), 'https://api.deepseek.com/v1/chat/completions');
});

t('模型列表解析与默认选择（Flash 优先、保留已选）', () => {
  const ids = Ai.parseModels({ data: [{ id: 'deepseek-v4-pro' }, { id: 'deepseek-v4-flash' }, { id: 'deepseek-v4-flash' }] });
  assert.deepStrictEqual(ids, ['deepseek-v4-pro', 'deepseek-v4-flash']);
  assert.strictEqual(Ai.pickDefaultModel(ids, ''), 'deepseek-v4-flash');
  assert.strictEqual(Ai.pickDefaultModel(ids, 'deepseek-v4-pro'), 'deepseek-v4-pro');
  assert.strictEqual(Ai.pickDefaultModel(['x-flash-2', 'y-pro'], ''), 'x-flash-2');
  assert.strictEqual(Ai.pickDefaultModel([], 'm'), 'm');
  assert.deepStrictEqual(Ai.parseModels(null), []);
  assert.deepStrictEqual(Ai.parseModels({ data: 'x' }), []);
});

t('用户消息组装与上下文截断', () => {
  assert.strictEqual(Ai.composeUserMessage('分析', '正文', 'full'), '分析\n\n【文档全文】\n正文');
  assert.strictEqual(Ai.composeUserMessage('润色', '一段', 'sel'), '润色\n\n【选中的文字】\n一段');
  assert.strictEqual(Ai.composeUserMessage('你好', '正文', 'none'), '你好');
  const c = Ai.truncateContext('字'.repeat(70000));
  assert.strictEqual(c.truncated, true);
  assert.strictEqual(c.text.length, 60000);
  assert.strictEqual(c.originalLength, 70000);
  assert.strictEqual(Ai.truncateContext('短').truncated, false);
});

t('请求构造（系统提示+历史+流式用量）', () => {
  const msgs = Ai.buildMessages(
    [{ role: 'user', content: '问1' }, { role: 'assistant', content: '答1' }, { role: 'x', content: '忽略' }],
    '问2');
  assert.strictEqual(msgs.length, 4);
  assert.strictEqual(msgs[0].role, 'system');
  assert.strictEqual(msgs[3].content, '问2');
  const body = Ai.buildChatBody({ model: 'deepseek-v4-flash', messages: msgs, stream: true });
  assert.strictEqual(body.stream, true);
  assert.deepStrictEqual(body.stream_options, { include_usage: true });
  const body2 = Ai.buildChatBody({ model: 'm', messages: msgs, stream: false, maxTokens: 16 });
  assert.strictEqual(body2.max_tokens, 16);
  assert.strictEqual(body2.stream_options, undefined);
});

t('SSE 分片解析（跨片断行、思考/正文/用量/DONE）', () => {
  const events = [];
  const p = Ai.createSseParser(e => events.push(e));
  const wire =
    'data: {"choices":[{"delta":{"reasoning_content":"想一"}}]}\n' +
    'data: {"choices":[{"delta":{"content":"你"}}]}\n\n' +
    'data: {"choices":[{"delta":{"content":"好"},"finish_reason":"stop"}],"usage":{"prompt_tokens":10,"completion_tokens":2,"total_tokens":12}}\n' +
    'data: [DONE]\n';
  /* 故意在 JSON 中间切分 */
  p.push(wire.slice(0, 37));
  p.push(wire.slice(37, 90));
  p.push(wire.slice(90));
  p.flush();
  const content = events.filter(e => e.type === 'delta').map(e => e.content).join('');
  const reasoning = events.filter(e => e.type === 'delta').map(e => e.reasoning).join('');
  assert.strictEqual(content, '你好');
  assert.strictEqual(reasoning, '想一');
  assert.strictEqual(events.filter(e => e.type === 'usage')[0].usage.total_tokens, 12);
  assert.strictEqual(events[events.length - 1].type, 'done');
  assert.strictEqual(Ai.usageText({ prompt_tokens: 10, completion_tokens: 2, total_tokens: 12 }),
    '本次用量：共 12 tokens（输入 10 + 输出 2）');
});

t('错误分类中文提示（401/402/429/400/5xx/网络）', () => {
  assert.ok(/密钥无效/.test(Ai.classifyError(401, '{"error":{"message":"bad key"}}').message));
  assert.ok(/余额不足/.test(Ai.classifyError(402, '').message));
  assert.ok(/限流/.test(Ai.classifyError(429, '').message));
  assert.ok(/模型名/.test(Ai.classifyError(400, '').message));
  assert.ok(/服务器/.test(Ai.classifyError(503, '').message));
  const net = Ai.classifyError(0, '', new TypeError('Failed to fetch'));
  assert.strictEqual(net.kind, 'network');
  assert.ok(/连不上接口/.test(net.message) && /截图/.test(net.message));
  assert.strictEqual(Ai.classifyError(0, '', { name: 'AbortError', message: 'aborted' }).kind, 'abort');
});

t('回复清洗与密钥脱敏', () => {
  assert.strictEqual(Ai.cleanReply('```\n润色后正文\n```'), '润色后正文');
  assert.strictEqual(Ai.cleanReply('  普通回复  '), '普通回复');
  assert.strictEqual(Ai.cleanReply('正文\n```代码```\n结尾'), '正文\n```代码```\n结尾');
  const fakeKey = 'sk-' + 'a'.repeat(24);
  const red = Ai.redact('错误里混入 ' + fakeKey + ' 与 ' + fakeKey, fakeKey);
  assert.ok(red.indexOf(fakeKey) < 0 && red.indexOf('***') >= 0);
});

t('快捷指令齐全且范围正确', () => {
  assert.strictEqual(Ai.QUICK_ACTIONS.analyze.scope, 'full');
  assert.strictEqual(Ai.QUICK_ACTIONS.summary.scope, 'full');
  assert.strictEqual(Ai.QUICK_ACTIONS.proofread.scope, 'full');
  assert.strictEqual(Ai.QUICK_ACTIONS.polish.scope, 'sel');
  assert.ok(/只输出润色后的正文/.test(Ai.QUICK_ACTIONS.polish.instruction));
});

console.log('ai.test.js 全部通过（' + passed + ' 项）');
