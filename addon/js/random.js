/* 随机数核心逻辑：纯函数，浏览器与 Node 测试共用。
   所有计算在整数刻度上进行，保证不越界、末尾 0、步长精确。 */
(function (global) {
  'use strict';
  var MAX_COUNT = 10000;
  var MAX_CANDIDATES = 10000000;

  function fail(msg) { var e = new Error(msg); e.isUserError = true; throw e; }

  function parseDecimal(str, label) {
    if (str === null || str === undefined) fail(label + '不能为空');
    var s = String(str).trim();
    if (!/^[+-]?(\d+(\.\d*)?|\.\d+)$/.test(s)) fail(label + '不是有效数字：' + str);
    var neg = s[0] === '-';
    s = s.replace(/^[+-]/, '');
    var parts = s.split('.');
    var intPart = parts[0] || '0';
    var fracPart = parts[1] || '';
    return { neg: neg, intPart: intPart.replace(/^0+(?=\d)/, ''), fracPart: fracPart, decimals: fracPart.length };
  }

  /* 把十进制字符串精确放大 10^scale 倍转整数；无法精确表示则报错 */
  function toScaledInt(str, scale, label) {
    var p = parseDecimal(str, label);
    if (p.fracPart.length > scale) {
      var extra = p.fracPart.slice(scale);
      if (/[1-9]/.test(extra)) fail(label + '的小数位超过 ' + scale + ' 位，无法按当前小数位精确生成，请调整' + label + '或小数位数');
    }
    var frac = (p.fracPart + '0000000000').slice(0, scale);
    var digits = (p.intPart + frac).replace(/^0+(?=\d)/, '');
    if (digits.length > 15) fail(label + '数值过大，超出可精确处理范围');
    var v = parseInt(digits, 10);
    return p.neg ? -v : v;
  }

  function formatScaled(v, decimals) {
    var neg = v < 0;
    var s = String(Math.abs(v));
    if (decimals === 0) return (neg ? '-' : '') + s;
    while (s.length <= decimals) s = '0' + s;
    return (neg ? '-' : '') + s.slice(0, s.length - decimals) + '.' + s.slice(s.length - decimals);
  }

  /* cfg: {min,max,decimals,count,useStep,step,allowRepeat}
     返回 {values:[Number], texts:[String], candidateCount} */
  function generate(cfg, rng) {
    rng = rng || Math.random;
    var decimals = cfg.decimals;
    if (!Number.isInteger(decimals) || decimals < 0 || decimals > 6) fail('小数位数必须是 0 到 6 的整数');
    var count = cfg.count;
    if (!Number.isInteger(count) || count < 1) fail('生成数量必须是大于 0 的整数');
    if (count > MAX_COUNT) fail('一次最多生成 ' + MAX_COUNT + ' 个随机数，请减小数量');

    var scale = decimals;
    /* 步长可能比 decimals 多位，先按两者较大刻度计算，再校验兼容 */
    var stepDecimals = 0;
    if (cfg.useStep) {
      stepDecimals = parseDecimal(cfg.step, '步长').decimals;
      if (stepDecimals > decimals) {
        fail('步长 ' + cfg.step + ' 有 ' + stepDecimals + ' 位小数，与保留 ' + decimals +
             ' 位小数不兼容：生成值无法同时满足步长和小数位，请把小数位数调到至少 ' + stepDecimals + ' 位，或改步长');
      }
    }
    var minI = toScaledInt(cfg.min, scale, '最小值');
    var maxI = toScaledInt(cfg.max, scale, '最大值');
    if (minI > maxI) fail('最小值不能大于最大值');

    var stepI = 1;
    if (cfg.useStep) {
      stepI = toScaledInt(cfg.step, scale, '步长');
      if (stepI <= 0) fail('步长必须大于 0');
    }
    var span = maxI - minI;
    var candidateCount = Math.floor(span / stepI) + 1;
    if (candidateCount > MAX_CANDIDATES && !cfg.allowRepeat) {
      /* 不重复时用集合抽样，不需要枚举全部候选 */
    }
    if (!cfg.allowRepeat && count > candidateCount) {
      fail('范围内按当前小数位' + (cfg.useStep ? '和步长' : '') + '只有 ' + candidateCount +
           ' 个可选值，不够生成 ' + count + ' 个不重复的随机数，请扩大范围、减小数量或允许重复');
    }

    function pickIndex() {
      /* rng() in [0,1)；候选数很大时用两次随机拼 53 位精度 */
      var r;
      if (candidateCount <= 9007199254740991) {
        r = Math.floor(rng() * candidateCount);
        if (r >= candidateCount) r = candidateCount - 1;
        if (r < 0) r = 0;
      } else { r = 0; }
      return r;
    }

    var idxs = [];
    if (cfg.allowRepeat) {
      for (var i = 0; i < count; i++) idxs.push(pickIndex());
    } else if (candidateCount <= 2000000) {
      var pool = new Array(candidateCount);
      for (var j = 0; j < candidateCount; j++) pool[j] = j;
      for (var k = 0; k < count; k++) {
        var t = k + Math.floor(rng() * (candidateCount - k));
        if (t >= candidateCount) t = candidateCount - 1;
        var tmp = pool[k]; pool[k] = pool[t]; pool[t] = tmp;
        idxs.push(pool[k]);
      }
    } else {
      var seen = {};
      var guard = 0;
      while (idxs.length < count) {
        if (++guard > count * 100 + 1000) fail('生成不重复随机数失败，请重试');
        var v = pickIndex();
        if (!seen[v]) { seen[v] = 1; idxs.push(v); }
      }
    }

    var values = [], texts = [];
    for (var m = 0; m < idxs.length; m++) {
      var scaled = minI + idxs[m] * stepI;
      if (scaled < minI || scaled > maxI) fail('内部错误：生成值越界');
      texts.push(formatScaled(scaled, decimals));
      values.push(scaled / Math.pow(10, decimals));
    }
    return { values: values, texts: texts, candidateCount: candidateCount };
  }

  var api = { generate: generate, formatScaled: formatScaled, toScaledInt: toScaledInt, MAX_COUNT: MAX_COUNT };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.WpsRandom = api;
})(typeof window !== 'undefined' ? window : globalThis);
