/* AI助手核心逻辑：纯函数，浏览器与 Node 测试共用。
   首发 DeepSeek（OpenAI 兼容接口）：用户在插件内填密钥，插件查询该密钥
   可用模型列表，用户自己选 Pro/Flash，测试连接后带全文/选中文字对话。
   本模块不保存、不打印密钥；错误信息经 redact 脱敏后再展示。 */
(function (global) {
  'use strict';

  var DEFAULT_BASE = 'https://api.deepseek.com';
  var CONTEXT_LIMIT = 60000; /* 全文上下文上限（字），超出截断并提示 */

  var SYSTEM_PROMPT = '你是嵌在 WPS 文字里的中文写作助手，帮用户分析、总结、校对和润色文档。' +
    '回答用简体中文，条理清楚。用户要求改写/润色时，只输出改写后的正文，不要解释、不要加引号或代码围栏。';

  /* 快捷指令：scope 为自动带入的文档范围 full=全文 sel=选中文字 */
  var QUICK_ACTIONS = {
    analyze: {
      label: '分析全文', scope: 'full',
      instruction: '请分析这篇文档：概括主要内容与结论，指出结构、逻辑、数据或表述上的问题，并给出修改建议。'
    },
    summary: {
      label: '总结要点', scope: 'full',
      instruction: '请总结这篇文档的要点，用条目列出关键信息、重要数据和结论，不要遗漏限定条件。'
    },
    proofread: {
      label: '检查错别字病句', scope: 'full',
      instruction: '请检查这篇文档的错别字、标点误用和病句，逐条列出“原文 → 改法 → 原因”；没有问题的地方不要硬凑，最后说明共发现几处。'
    },
    polish: {
      label: '润色选中文字', scope: 'sel',
      instruction: '请润色下面选中的文字：保持原意和专业术语不变，语句更通顺、正式、简洁。只输出润色后的正文，不要解释。'
    }
  };

  function normalizeBase(base) {
    var b = String(base == null ? '' : base).trim();
    if (!b) b = DEFAULT_BASE;
    b = b.replace(/\/+$/, '');
    /* 用户若填了完整 chat 地址，收回到接口根地址 */
    b = b.replace(/\/chat\/completions$/, '');
    return b;
  }
  function modelsUrl(base) { return normalizeBase(base) + '/models'; }
  function chatUrl(base) { return normalizeBase(base) + '/chat/completions'; }

  /* GET /models 返回 {data:[{id:...}]}，也容忍直接数组 */
  function parseModels(json) {
    var list = [];
    var data = null;
    if (json && Array.isArray(json.data)) data = json.data;
    else if (Array.isArray(json)) data = json;
    if (!data) return list;
    data.forEach(function (m) {
      var id = typeof m === 'string' ? m : (m && m.id);
      if (id && list.indexOf(String(id)) < 0) list.push(String(id));
    });
    return list;
  }

  /* 默认模型：保留用户已选（若仍在列表）；否则优先 deepseek-v4-flash，
     其次含 flash 的，其次 deepseek-chat，最后列表第一个。选哪个最终由用户定。 */
  function pickDefaultModel(ids, current) {
    if (!ids || !ids.length) return current || '';
    if (current && ids.indexOf(current) >= 0) return current;
    if (ids.indexOf('deepseek-v4-flash') >= 0) return 'deepseek-v4-flash';
    for (var i = 0; i < ids.length; i++) if (/flash/i.test(ids[i])) return ids[i];
    if (ids.indexOf('deepseek-chat') >= 0) return 'deepseek-chat';
    return ids[0];
  }

  function truncateContext(text, limit) {
    var t = String(text == null ? '' : text);
    var lim = limit || CONTEXT_LIMIT;
    if (t.length <= lim) return { text: t, truncated: false, originalLength: t.length };
    return { text: t.slice(0, lim), truncated: true, originalLength: t.length };
  }

  /* 组装发给模型的用户消息：指令 + 文档上下文（有则附） */
  function composeUserMessage(instruction, contextText, scope) {
    var ins = String(instruction == null ? '' : instruction).trim();
    var ctx = String(contextText == null ? '' : contextText).trim();
    if (!ctx || scope === 'none') return ins;
    var label = scope === 'sel' ? '【选中的文字】' : '【文档全文】';
    return ins + '\n\n' + label + '\n' + ctx;
  }

  function buildMessages(history, userContent) {
    var msgs = [{ role: 'system', content: SYSTEM_PROMPT }];
    (history || []).forEach(function (m) {
      if (m && (m.role === 'user' || m.role === 'assistant') && m.content) {
        msgs.push({ role: m.role, content: String(m.content) });
      }
    });
    msgs.push({ role: 'user', content: String(userContent == null ? '' : userContent) });
    return msgs;
  }

  function buildChatBody(opts) {
    opts = opts || {};
    var body = {
      model: String(opts.model || ''),
      messages: opts.messages || [],
      stream: !!opts.stream
    };
    if (opts.maxTokens) body.max_tokens = opts.maxTokens;
    if (opts.stream) body.stream_options = { include_usage: true };
    return body;
  }

  /* SSE 流式解析：push 任意分片字符串，逐条回调事件
     {type:'delta',content,reasoning} / {type:'usage',usage} / {type:'done'} */
  function createSseParser(onEvent) {
    var buf = '';
    function handleLine(line) {
      line = line.replace(/\r$/, '');
      if (!line || line.charAt(0) === ':') return;
      if (line.indexOf('data:') !== 0) return;
      var data = line.slice(5).trim();
      if (!data) return;
      if (data === '[DONE]') { onEvent({ type: 'done' }); return; }
      var json;
      try { json = JSON.parse(data); } catch (e) { return; }
      var ev = extractDelta(json);
      if (ev.content || ev.reasoning) {
        onEvent({ type: 'delta', content: ev.content, reasoning: ev.reasoning });
      }
      if (ev.usage) onEvent({ type: 'usage', usage: ev.usage });
      if (ev.finish) onEvent({ type: 'finish', finish: ev.finish });
    }
    return {
      push: function (chunk) {
        buf += String(chunk == null ? '' : chunk);
        var idx;
        while ((idx = buf.indexOf('\n')) >= 0) {
          handleLine(buf.slice(0, idx));
          buf = buf.slice(idx + 1);
        }
      },
      flush: function () {
        if (buf) { handleLine(buf); buf = ''; }
      }
    };
  }

  function extractDelta(json) {
    var out = { content: '', reasoning: '', usage: null, finish: '' };
    if (!json) return out;
    if (json.usage) out.usage = json.usage;
    var choice = json.choices && json.choices[0];
    if (!choice) return out;
    var delta = choice.delta || choice.message || {};
    if (delta.content) out.content = String(delta.content);
    if (delta.reasoning_content) out.reasoning = String(delta.reasoning_content);
    if (choice.finish_reason) out.finish = String(choice.finish_reason);
    return out;
  }

  /* 非流式响应取正文 */
  function extractReply(json) {
    var ev = extractDelta(json);
    return { content: ev.content, reasoning: ev.reasoning, usage: ev.usage };
  }

  /* 错误分类：给出中文原因与下一步；绝不包含密钥 */
  function classifyError(status, bodyText, err) {
    var detail = '';
    try {
      var j = typeof bodyText === 'string' && bodyText ? JSON.parse(bodyText) : bodyText;
      if (j && j.error && j.error.message) detail = String(j.error.message);
      else if (j && j.message) detail = String(j.message);
    } catch (e) { detail = String(bodyText || '').slice(0, 200); }
    if (status === 401 || status === 403) {
      return { kind: 'auth', message: '密钥无效或无权限（HTTP ' + status + '）：请检查 API 密钥是否填对、是否已在 DeepSeek 平台启用。' + (detail ? '（' + detail + '）' : '') };
    }
    if (status === 402) {
      return { kind: 'balance', message: 'DeepSeek 账户余额不足（HTTP 402）：请到 DeepSeek 平台充值后再试。' };
    }
    if (status === 429) {
      return { kind: 'rate', message: '请求太频繁被限流（HTTP 429）：稍等一会儿再试，或换 Flash 模型。' };
    }
    if (status === 400) {
      return { kind: 'bad', message: '请求参数有问题（HTTP 400），常见原因是模型名不对：请点“获取可用模型”重新选一个。' + (detail ? '（' + detail + '）' : '') };
    }
    if (status >= 500) {
      return { kind: 'server', message: 'DeepSeek 服务器暂时出错（HTTP ' + status + '）：稍后再试。' + (detail ? '（' + detail + '）' : '') };
    }
    if (status) {
      return { kind: 'http', message: '接口返回错误（HTTP ' + status + '）' + (detail ? '：' + detail : '') + '。' };
    }
    var name = err && err.name ? String(err.name) : '';
    var msg = err && err.message ? String(err.message) : String(err || '');
    if (name === 'AbortError') return { kind: 'abort', message: '已停止生成。' };
    return {
      kind: 'network',
      message: '连不上接口：可能是没网络、接口地址填错，或 WPS 拦截了插件联网。' +
        '请检查网络与接口地址后重试；若一直连不上，把这条提示截图发给开发者。' +
        (msg ? '（诊断：' + name + ' ' + msg + '）' : '')
    };
  }

  /* 展示前脱敏：把文本里出现的密钥替换掉 */
  function redact(text, key) {
    var t = String(text == null ? '' : text);
    if (key && String(key).length >= 6) t = t.split(String(key)).join('***');
    return t.replace(/sk-[A-Za-z0-9_-]{8,}/g, 'sk-***');
  }

  /* 回复写回文档前清洗：整段被代码围栏包住时去掉围栏，首尾空行去掉 */
  function cleanReply(text) {
    var t = String(text == null ? '' : text).trim();
    var m = t.match(/^```[^\n]*\n([\s\S]*?)\n?```$/);
    if (m) t = m[1].trim();
    return t;
  }

  function usageText(usage) {
    if (!usage) return '';
    var p = usage.prompt_tokens, c = usage.completion_tokens, tot = usage.total_tokens;
    if (tot == null && p != null && c != null) tot = p + c;
    if (tot == null) return '';
    var s = '本次用量：共 ' + tot + ' tokens';
    if (p != null && c != null) s += '（输入 ' + p + ' + 输出 ' + c + '）';
    return s;
  }

  var api = {
    DEFAULT_BASE: DEFAULT_BASE,
    CONTEXT_LIMIT: CONTEXT_LIMIT,
    SYSTEM_PROMPT: SYSTEM_PROMPT,
    QUICK_ACTIONS: QUICK_ACTIONS,
    normalizeBase: normalizeBase,
    modelsUrl: modelsUrl,
    chatUrl: chatUrl,
    parseModels: parseModels,
    pickDefaultModel: pickDefaultModel,
    truncateContext: truncateContext,
    composeUserMessage: composeUserMessage,
    buildMessages: buildMessages,
    buildChatBody: buildChatBody,
    createSseParser: createSseParser,
    extractDelta: extractDelta,
    extractReply: extractReply,
    classifyError: classifyError,
    redact: redact,
    cleanReply: cleanReply,
    usageText: usageText
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.WpsAi = api;
})(typeof window !== 'undefined' ? window : globalThis);
