/* 标红替换核心逻辑：纯函数，浏览器与 Node 测试共用。
   只认纯红字体（FF0000，WPS/Word Font.Color 的 wdColorRed = 255）；
   连续纯红字符成一段，段落标记/单元格标记/制表符等控制字符断开分段；
   相同内容归为一类（按首次出现顺序），用户填替换内容后一键替换全部，
   输入框留空跳过该类，替换后新文字保持红色。 */
(function (global) {
  'use strict';

  var RED_COLOR = 255;        /* wdColorRed，纯红 FF0000 */
  var UNDEFINED_COLOR = 9999999; /* wdUndefined：范围内颜色不一致 */

  function isPureRed(color) {
    return Number(color) === RED_COLOR;
  }

  /* 控制字符（段落标记 \r、手动换行 \v、分页 \f、制表符 \t、
     单元格标记 \a、图片/域等占位符）断开分段，不并入原文 */
  function isControlChar(ch) {
    if (!ch) return true;
    var code = ch.charCodeAt(0);
    return code < 32 || code === 127;
  }

  function isTrimSpace(ch) {
    return ch === ' ' || ch === '　'; /* 半角/全角空格 */
  }

  /* runs: [{text, start, red, fmt}]，按文档顺序、互不重叠。
     相邻纯红 run 合并成段；段首尾空格不计入原文（偏移同步修正）；
     返回 segments: [{text, start, end, fmt}]，fmt 取段首字格式。 */
  function segmentsFromRuns(runs) {
    var segments = [];
    var cur = null; /* {text, start, fmt} */
    function flush() {
      if (!cur) return;
      var text = cur.text, start = cur.start;
      var lead = 0;
      while (lead < text.length && isTrimSpace(text.charAt(lead))) lead++;
      var trail = text.length;
      while (trail > lead && isTrimSpace(text.charAt(trail - 1))) trail--;
      if (trail > lead) {
        segments.push({
          text: text.slice(lead, trail),
          start: start + lead,
          end: start + trail,
          fmt: cur.fmt || null
        });
      }
      cur = null;
    }
    (runs || []).forEach(function (run) {
      if (!run || !run.text) return;
      if (!run.red) { flush(); return; }
      for (var i = 0; i < run.text.length; i++) {
        var ch = run.text.charAt(i);
        if (isControlChar(ch)) { flush(); continue; }
        if (cur && cur.start + cur.text.length === run.start + i) {
          cur.text += ch;
        } else {
          flush();
          cur = { text: ch, start: run.start + i, fmt: run.fmt || null };
        }
      }
    });
    flush();
    return segments;
  }

  /* 相同内容归一类，按首次出现顺序；occurrences 保留每处偏移与首字格式 */
  function groupSegments(segments) {
    var classes = [], byText = {};
    (segments || []).forEach(function (seg) {
      var cls = byText[seg.text];
      if (!cls) {
        cls = { text: seg.text, occurrences: [] };
        byText[seg.text] = cls;
        classes.push(cls);
      }
      cls.occurrences.push({ start: seg.start, end: seg.end, fmt: seg.fmt || null });
    });
    return classes;
  }

  /* 替换文本为纯文本：去掉控制字符（换行/制表符等），其余原样保留 */
  function sanitizeReplacement(raw) {
    if (raw === null || raw === undefined) return '';
    var s = String(raw), out = '';
    for (var i = 0; i < s.length; i++) {
      if (!isControlChar(s.charAt(i))) out += s.charAt(i);
    }
    return out;
  }

  /* classes + inputs（与 classes 对齐的替换输入）-> 替换计划。
     留空跳过；与原文相同视为无操作跳过；jobs 按 start 从后往前排，
     替换时不影响前面各处的偏移。 */
  function planReplacements(classes, inputs) {
    var jobs = [], classCount = 0, skippedEmpty = 0, skippedSame = 0;
    (classes || []).forEach(function (cls, idx) {
      var replacement = sanitizeReplacement(inputs ? inputs[idx] : '');
      if (replacement === '') { skippedEmpty++; return; }
      if (replacement === cls.text) { skippedSame++; return; }
      classCount++;
      cls.occurrences.forEach(function (occ) {
        jobs.push({
          text: cls.text, replacement: replacement,
          start: occ.start, end: occ.end, fmt: occ.fmt || null
        });
      });
    });
    jobs.sort(function (a, b) { return b.start - a.start; });
    return {
      jobs: jobs,
      classCount: classCount,
      occurrenceCount: jobs.length,
      skippedEmpty: skippedEmpty,
      skippedSame: skippedSame
    };
  }

  var api = {
    RED_COLOR: RED_COLOR,
    UNDEFINED_COLOR: UNDEFINED_COLOR,
    isPureRed: isPureRed,
    isControlChar: isControlChar,
    segmentsFromRuns: segmentsFromRuns,
    groupSegments: groupSegments,
    sanitizeReplacement: sanitizeReplacement,
    planReplacements: planReplacements
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.WpsRed = api;
})(typeof window !== 'undefined' ? window : globalThis);
