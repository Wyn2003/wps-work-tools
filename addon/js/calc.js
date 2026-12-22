/* 计算表模式核心逻辑：纯函数，浏览器与 Node 测试共用。
   三个已核对模板（回弹计算 / 烧结砖·多孔砖 / 砂浆类第三表）：
   黑框为用户决定的实测最低/最高（第三表另有一键碳化深度），
   原始测点区生成随机整数并冻结为固定数值，红框为公式汇总结果，
   复制为纯数值 TSV（制表符分列、换行分行）粘贴进文档表格。 */
(function (global) {
  'use strict';

  function colName(n) { /* 1->A, 27->AA */
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function addr(col, row) { return colName(col) + row; }
  function block(c1, r1, c2, r2) {
    return { addr: addr(c1, r1) + ':' + addr(c2, r2), start: addr(c1, r1), rows: r2 - r1 + 1, cols: c2 - c1 + 1, c1: c1, r1: r1 };
  }

  /* ---- 模板定义 ---- */
  function reboundTemplate() {
    var raw = [], red = [], g, r;
    for (g = 0; g < 13; g++) raw.push(block(8, 23 + 17 * g, 23, 32 + 17 * g)); /* H:W */
    for (r = 3; r <= 15; r++) red.push([addr(25, r), addr(26, r), addr(27, r), addr(28, r)]); /* Y:AB */
    return {
      id: 'rebound', name: '回弹计算表', sheetNames: ['回弹计算'],
      labels: [{ addr: 'Y1', text: '平均值汇总' }, { addr: 'AD2', text: '实测最低' }, { addr: 'AD3', text: '实测最高' }],
      black: { min: 'AE2', max: 'AE3', carbon: null },
      rawBlocks: raw, redRows: red, decimals: [1, 2, 1, 1],
      redDesc: '13 行 × 4 列（平均值 / 标准差 / 最小值 / 推定强度）'
    };
  }
  function brickTemplate() {
    var red = [], g;
    for (g = 0; g < 10; g++) { var r = 2 + 10 * g; red.push([addr(10, r), addr(11, r), addr(12, r)]); } /* J/K/L */
    return {
      id: 'brick', name: '烧结砖 / 多孔砖表', sheetNames: ['烧结砖', '多孔砖'],
      labels: [{ addr: 'N4', text: '实测最低数据' }, { addr: 'N5', text: '实测最高数据' }],
      black: { min: 'O4', max: 'O5', carbon: null },
      rawBlocks: [block(3, 2, 7, 101)], /* C2:G101 */
      redRows: red, decimals: [2, 2, 2],
      redDesc: '10 行 × 3 列（测位换算最大值 / 最小值 / 测区抗压强度）'
    };
  }
  function mortarTemplate() {
    var raw = [], red = [], g, r;
    for (g = 0; g < 36; g++) raw.push(block(3, 24 + 8 * g, 14, 28 + 8 * g)); /* C:N */
    for (r = 2; r <= 19; r++) red.push([addr(16, r), addr(17, r)]); /* P:Q */
    for (r = 2; r <= 19; r++) red.push([addr(19, r), addr(20, r)]); /* S:T 上下接 */
    return {
      id: 'mortar', name: '砂浆类计算表（第三表）', sheetNames: ['Sheet1'],
      labels: [{ addr: 'V8', text: '实测最低数据' }, { addr: 'V11', text: '一键碳化深度' }],
      black: { min: 'W8', max: 'W9', carbon: 'W11' },
      rawBlocks: raw, redRows: red, decimals: [2, 2],
      redDesc: '36 行 × 2 列（最小值 / 推定值，左右两块上下接）'
    };
  }
  var TEMPLATES = [reboundTemplate(), brickTemplate(), mortarTemplate()];

  function normLabel(v) {
    if (v === null || v === undefined) return '';
    return String(v).replace(/[\s　]/g, '');
  }

  /* 按工作表名 + 关键标签双重校验识别模板，避免在普通表格误触发。
     labelAt(addr) 返回该单元格文本。返回 {template} 或 {template:null, hint}。 */
  function identify(sheetName, labelAt) {
    var name = String(sheetName || '').trim();
    if (name === '烧结普通砖') {
      return { template: null, hint: '当前是“烧结普通砖”页，该页没有黑框输入；请切换到“烧结砖”或“多孔砖”页再生成。' };
    }
    var genericHint = '当前工作表不是已识别的计算表。请打开原来的计算表文件（回弹计算 / 烧结砖 / 多孔砖 / 砂浆第三表）并切换到对应工作表页，再点“重新识别”。';
    for (var i = 0; i < TEMPLATES.length; i++) {
      var t = TEMPLATES[i];
      if (t.sheetNames.indexOf(name) < 0) continue;
      var hits = 0;
      for (var j = 0; j < t.labels.length; j++) {
        var v;
        try { v = labelAt(t.labels[j].addr); } catch (e) { v = null; }
        if (normLabel(v) === normLabel(t.labels[j].text)) hits++;
      }
      if (hits === t.labels.length) return { template: t, hint: '' };
      if (hits === 0) {
        /* 工作表名命中但关键标签全部缺失：普通/空白表（如新建工作簿的 Sheet1），
           不是结构被改，按未识别提示，避免误导。 */
        return { template: null, hint: genericHint };
      }
      /* 部分标签命中：像原计算表但结构疑似被改动，保留警告并拒绝生成。 */
      return {
        template: null,
        hint: '工作表名像“' + t.name + '”，但关键标签对不上（可能表格结构已被改动），为避免覆盖数据已拒绝生成。请确认打开的是原计算表。'
      };
    }
    return { template: null, hint: genericHint };
  }

  function parseAddr(a) {
    var m = /^([A-Z]+)(\d+)$/.exec(String(a || ''));
    if (!m) return null;
    var c = 0;
    for (var i = 0; i < m[1].length; i++) c = c * 26 + (m[1].charCodeAt(i) - 64);
    return { c: c, r: Number(m[2]) };
  }

  /* 红框整块读取规划：把 redRows 中行列连续的行合并成矩形块，
     面板用 Range.Value2 一次读回整块，替代逐格读取（回弹 52 格 -> 1 块，
     砂浆 72 格 -> 2 块，砖 30 格 -> 10 块）。返回 [{addr, rows, cols, rowStart}]，
     rowStart 为该块首行在 redRows 中的下标。 */
  function redBlocks(t) {
    var blocks = [];
    t.redRows.forEach(function (row, ri) {
      var first = parseAddr(row[0]), last = parseAddr(row[row.length - 1]);
      if (!first || !last || last.c - first.c + 1 !== row.length || last.r !== first.r) {
        blocks.push({ addr: row[0], rows: 1, cols: row.length, rowStart: ri, single: row.slice() });
        return;
      }
      var prev = blocks[blocks.length - 1];
      if (prev && !prev.single && prev.c1 === first.c && prev.c2 === last.c && prev.r2 + 1 === first.r) {
        prev.r2 = first.r;
        prev.rows++;
        prev.addr = addr(prev.c1, prev.r1) + ':' + addr(prev.c2, prev.r2);
      } else {
        blocks.push({
          addr: addr(first.c, first.r) + ':' + addr(last.c, last.r),
          rows: 1, cols: row.length, rowStart: ri,
          c1: first.c, c2: last.c, r1: first.r, r2: first.r
        });
      }
    });
    return blocks;
  }

  function rawCellCount(t) {
    return t.rawBlocks.reduce(function (s, b) { return s + b.rows * b.cols; }, 0);
  }

  /* 生成 count 个随机整数，分布与原公式 ROUND(min+(max-min)*RAND(),0) 一致，
     并强制至少一格等于 round(min)、一格等于 round(max)（随机位置、互不重叠），
     使实际最低/最高正好等于黑框端点（非整数黑框取四舍五入端点）。 */
  function generateValues(min, max, count, rng) {
    rng = rng || Math.random;
    if (!isFinite(min) || !isFinite(max)) throw new Error('实测最低、最高必须是数字');
    if (!(min < max)) throw new Error('实测最低必须小于实测最高');
    if (!Number.isInteger(count) || count < 2) throw new Error('原始测点数量异常');
    var lo = Math.round(min), hi = Math.round(max);
    if (hi <= lo) throw new Error('最低、最高太接近，四舍五入后没有可生成的整数范围，请拉开最低与最高');
    var values = new Array(count);
    for (var i = 0; i < count; i++) {
      var v = Math.round(min + (max - min) * rng());
      if (v < lo) v = lo;
      if (v > hi) v = hi;
      values[i] = v;
    }
    var pLo = Math.floor(rng() * count); if (pLo >= count) pLo = count - 1;
    var pHi = Math.floor(rng() * count); if (pHi >= count) pHi = count - 1;
    if (pHi === pLo) pHi = (pLo + 1) % count;
    values[pLo] = lo;
    values[pHi] = hi;
    var actualMin = values[0], actualMax = values[0];
    values.forEach(function (v) { if (v < actualMin) actualMin = v; if (v > actualMax) actualMax = v; });
    return { values: values, actualMin: actualMin, actualMax: actualMax, lo: lo, hi: hi };
  }

  /* 把一维 values 按模板原始区切成逐块二维数组 */
  function splitBlocks(t, values) {
    var out = [], offset = 0;
    t.rawBlocks.forEach(function (b) {
      var grid = [];
      for (var r = 0; r < b.rows; r++) {
        var row = [];
        for (var c = 0; c < b.cols; c++) row.push(values[offset++]);
        grid.push(row);
      }
      out.push({ block: b, grid: grid });
    });
    return out;
  }

  function isBadValue(v) {
    if (v === null || v === undefined || v === '') return true;
    if (typeof v === 'number') return !isFinite(v);
    var s = String(v).trim();
    if (s === '' || s.charAt(0) === '#') return true; /* 错误值如 #DIV/0! #VALUE! */
    return !isFinite(Number(s));
  }

  function formatValue(v, decimals) {
    if (isBadValue(v)) return null;
    var n = Number(v);
    var s = n.toFixed(decimals);
    if (/^-0(\.0+)?$/.test(s)) s = s.slice(1); /* 避免 -0.00 */
    return s;
  }

  /* rows: 二维原始值；decimals: 每列小数位。
     返回 {tsv, bad:[{row,col,value}]}，bad 非空时 tsv 对应位置留空、且不应粘贴。 */
  function rowsToTSV(rows, decimals) {
    var bad = [];
    var lines = rows.map(function (row, r) {
      return row.map(function (v, c) {
        var s = formatValue(v, decimals[c] !== undefined ? decimals[c] : 2);
        if (s === null) { bad.push({ row: r + 1, col: c + 1, value: v }); return ''; }
        return s;
      }).join('\t');
    });
    return { tsv: lines.join('\r\n'), bad: bad };
  }

  /* ================================================================
     文字侧边栏内嵌计算表：不打开 Excel，在插件内按三张原表的公式
     直接生成红框数据。原始测点随机生成规则与原表 RAND 公式一致，
     整批保证实际最低/最高正好等于黑框端点。
     ================================================================ */

  /* Excel ROUND：四舍五入（.5 向远离 0 方向），避免 toFixed 的银行家舍入差异。
     减 1e-9 与原表 TREND/AVERAGE 的浮点结果对齐（如插值 28.45 在原表缓存为 28.4499…，ROUND 后 28.4）。 */
  function roundX(v, decimals) {
    var p = Math.pow(10, decimals);
    var r = Math.sign(v) * Math.round(Math.abs(v) * p - 1e-9) / p;
    return r === 0 ? 0 : r;
  }

  /* 回弹强度换算：原表“附录”附录 A 测区混凝土强度换算表，
     普通混凝土、平均碳化深度 ≥6mm 一列（Z 列），平均回弹值 Rm 自 24.0 起步长 0.2 至 60.0。
     原表公式为 TREND 线性插值后 ROUND(...,1)。
     注：原表 Rm=39.2 处该列为 25.0（前后 23.7/24.2），系明显笔误，按 JGJ/T 23-2011 附录 A 修正为 24.0。 */
  var REBOUND_TABLE = [
    10.1, 10.3, 10.4, 10.6, 10.7, 10.9, 11, 11.2, 11.3, 11.5,
    11.6, 11.8, 12, 12.1, 12.3, 12.4, 12.6, 12.7, 12.9, 13,
    13.2, 13.3, 13.5, 13.6, 13.8, 13.9, 14.1, 14.2, 14.4, 14.5,
    14.7, 14.9, 15.1, 15.2, 15.4, 15.5, 15.7, 15.8, 16, 16.2,
    16.4, 16.6, 16.8, 17, 17.2, 17.4, 17.6, 17.8, 18, 18.2,
    18.3, 18.4, 18.6, 18.8, 19, 19.2, 19.4, 19.6, 19.8, 20,
    20.2, 20.4, 20.6, 20.9, 21.1, 21.3, 21.5, 21.8, 22, 22.3,
    22.5, 22.7, 23, 23.2, 23.5, 23.7, 24, 24.2, 24.4, 24.7,
    25, 25.2, 25.4, 25.7, 26, 26.2, 26.5, 26.7, 27, 27.2,
    27.5, 27.8, 28, 28.3, 28.6, 28.9, 29.1, 29.4, 29.6, 29.9,
    30.2, 30.5, 30.8, 31, 31.3, 31.6, 31.9, 32.2, 32.5, 32.8,
    33.1, 33.3, 33.6, 33.9, 34.2, 34.5, 34.8, 35.1, 35.1, 35.7,
    36, 36.3, 36.6, 36.9, 37.2, 37.5, 37.8, 38.2, 38.5, 38.8,
    39.1, 39.4, 39.7, 40, 40.3, 40.7, 41, 41.3, 41.6, 41.8,
    42.3, 42.6, 43, 43.3, 43.6, 43.9, 44.3, 44.6, 44.9, 45.3,
    45.6, 46, 46.3, 46.6, 47, 47.3, 47.7, 48, 48.4, 48.7,
    49.1, 49.4, 49.8, 50.1, 50.5, 50.8, 51.2, 51.6, 51.9, 52.3,
    52.7, 53, 53.4, 53.8, 54.1, 54.5, 54.9, 55.2, 55.6, 56,
    56.4
  ];
  var REBOUND_RM0 = 24.0, REBOUND_STEP = 0.2;
  function reboundStrength(rm) {
    var t = REBOUND_TABLE, n = t.length;
    var x = (rm - REBOUND_RM0) / REBOUND_STEP;
    var v;
    if (x <= 0) { /* 表外低端按首段斜率外推（原表该区为空白，TREND 会按 0 处理失真） */
      v = t[0] + (t[1] - t[0]) * x;
    } else if (x >= n - 1) {
      v = t[n - 1] + (t[n - 1] - t[n - 2]) * (x - (n - 1));
    } else {
      var i = Math.floor(x), f = x - i;
      v = t[i] + (t[i + 1] - t[i]) * f;
    }
    if (v < 0) v = 0;
    return roundX(v, 1);
  }

  var EMBED_TYPES = {
    rebound: {
      id: 'rebound', name: '回弹计算', headers: ['平均值', '标准差', '最小值', '推定强度'],
      decimals: [1, 2, 1, 1], defaultMin: 33, defaultMax: 47, defaultGroups: 13,
      rawPerGroup: 160, hasCarbon: false,
      note: '普通混凝土、水平检测、侧面、碳化深度固定 ≥6（与原表一致）。每组 10 个测区汇总一行。'
    },
    brick: {
      id: 'brick', name: '烧结砖 / 多孔砖', headers: ['换算最大值', '换算最小值', '测区抗压强度'],
      decimals: [2, 2, 2], defaultMin: 23, defaultMax: 50, defaultGroups: 10,
      rawPerGroup: 50, hasCarbon: false,
      note: '每组 10 个测位汇总一行（测位换算最大值 / 最小值 / 测区抗压强度）。'
    },
    mortar: {
      id: 'mortar', name: '砂浆', headers: ['最小值', '推定值'],
      decimals: [2, 2], defaultMin: 16.5, defaultMax: 22, defaultGroups: 36,
      rawPerGroup: 60, hasCarbon: true, defaultCarbon: 3,
      note: '每组 5 个测位汇总一行（最小值 / 推定值）。'
    }
  };

  function sortedCopy(a) { return a.slice().sort(function (x, y) { return x - y; }); }
  function avg(a) { return a.reduce(function (s, v) { return s + v; }, 0) / a.length; }
  function sampleStdev(a) {
    var m = avg(a);
    return Math.sqrt(a.reduce(function (s, v) { return s + (v - m) * (v - m); }, 0) / (a.length - 1));
  }

  /* 单组计算：raw 为该组原始测点数组（长度 = rawPerGroup），返回红框一行数值 */
  function computeGroup(typeId, raw, carbon) {
    var i, j, vals;
    if (typeId === 'rebound') {
      vals = [];
      for (i = 0; i < 10; i++) {
        var pts = sortedCopy(raw.slice(i * 16, i * 16 + 16));
        var rm = roundX(avg(pts.slice(3, 13)), 1); /* 去 3 最大 3 最小，余 10 个平均，1 位 */
        vals.push(reboundStrength(rm));
      }
      var mn = Math.min.apply(null, vals);
      return [roundX(avg(vals), 1), roundX(sampleStdev(vals), 2), mn, mn];
    }
    if (typeId === 'brick') {
      vals = [];
      for (i = 0; i < 10; i++) {
        var h = avg(raw.slice(i * 5, i * 5 + 5));
        vals.push(0.02 * h * h - 0.45 * h + 1.25);
      }
      return [roundX(Math.max.apply(null, vals), 2), roundX(Math.min.apply(null, vals), 2), roundX(avg(vals), 2)];
    }
    if (typeId === 'mortar') {
      vals = [];
      for (i = 0; i < 5; i++) {
        var pts2 = sortedCopy(raw.slice(i * 12, i * 12 + 12));
        var p = avg(pts2.slice(1, 11)); /* 去最大最小，余 10 个平均 */
        var q;
        if (carbon >= 3) q = Math.pow(p, 3.6) * 6.34e-5;
        else if (carbon <= 1) q = Math.pow(p, 3.57) * 13.97e-5;
        else q = Math.pow(p, 3.04) * 4.85e-4;
        vals.push(q);
      }
      return [roundX(Math.min.apply(null, vals), 2), roundX(avg(vals), 2)];
    }
    throw new Error('未知计算表类型：' + typeId);
  }

  /* 生成整批数据。返回 {type, rows(数值二维), texts(格式化二维), actualMin, actualMax, rawCount} */
  function generateData(typeId, min, max, groups, carbon, rng) {
    var t = EMBED_TYPES[typeId];
    if (!t) throw new Error('未知计算表类型：' + typeId);
    if (!Number.isInteger(groups) || groups < 1 || groups > 200) throw new Error('组数必须是 1 到 200 之间的整数');
    if (t.hasCarbon && !(isFinite(carbon) && carbon >= 0)) throw new Error('碳化深度必须是大于等于 0 的数字');
    var total = groups * t.rawPerGroup;
    var gen = generateValues(min, max, total, rng);
    var rows = [], texts = [];
    for (var g = 0; g < groups; g++) {
      var row = computeGroup(typeId, gen.values.slice(g * t.rawPerGroup, (g + 1) * t.rawPerGroup), carbon);
      rows.push(row);
      texts.push(row.map(function (v, c) { return formatValue(v, t.decimals[c]); }));
    }
    return {
      type: t, rows: rows, texts: texts,
      actualMin: gen.actualMin, actualMax: gen.actualMax, rawCount: total
    };
  }

  /* 填入规划（纯函数）：texts 二维文本，mode = grid|row|col，
     availRows/availCols 为从光标格起向右/向下可用格数。
     成功返回 {ok:true, cells:[{dr,dc,text}], needRows, needCols}；
     空间不足返回 {ok:false, need, have, lack, message}，不部分填入。 */
  function planFill(texts, mode, availRows, availCols) {
    var rows = texts.length, cols = rows ? texts[0].length : 0;
    var flat = [];
    texts.forEach(function (r) { r.forEach(function (v) { flat.push(v); }); });
    var cells = [], i;
    if (mode === 'row') {
      if (availCols < flat.length) {
        return { ok: false, need: flat.length, have: Math.max(availCols, 0), lack: flat.length - Math.max(availCols, 0),
          message: '填入一行需要 ' + flat.length + ' 格，本行从光标格起只剩 ' + Math.max(availCols, 0) + ' 格，还差 ' + (flat.length - Math.max(availCols, 0)) + ' 格，未填入。请换一行靠左的格子、减小生成组数，或改用按行列填入。' };
      }
      for (i = 0; i < flat.length; i++) cells.push({ dr: 0, dc: i, text: flat[i] });
      return { ok: true, cells: cells, needRows: 1, needCols: flat.length };
    }
    if (mode === 'col') {
      if (availRows < flat.length) {
        return { ok: false, need: flat.length, have: Math.max(availRows, 0), lack: flat.length - Math.max(availRows, 0),
          message: '填入一列需要 ' + flat.length + ' 格，本列从光标格起只剩 ' + Math.max(availRows, 0) + ' 格，还差 ' + (flat.length - Math.max(availRows, 0)) + ' 格，未填入。请换一列靠上的格子、减小生成组数，或改用按行列填入。' };
      }
      for (i = 0; i < flat.length; i++) cells.push({ dr: i, dc: 0, text: flat[i] });
      return { ok: true, cells: cells, needRows: flat.length, needCols: 1 };
    }
    /* grid：数据表原样 */
    if (availRows < rows || availCols < cols) {
      return { ok: false, need: rows * cols, have: Math.max(availRows, 0) * Math.max(availCols, 0),
        lack: rows * cols - Math.max(availRows, 0) * Math.max(availCols, 0),
        message: '按行列填入需要 ' + rows + ' 行 × ' + cols + ' 列，从光标格起只剩 ' +
          Math.max(availRows, 0) + ' 行 × ' + Math.max(availCols, 0) + ' 列，未填入。请把光标放到更靠左上的格子，或减小生成组数。' };
    }
    texts.forEach(function (r, ri) {
      r.forEach(function (v, ci) { cells.push({ dr: ri, dc: ci, text: v }); });
    });
    return { ok: true, cells: cells, needRows: rows, needCols: cols };
  }

  var api = {
    TEMPLATES: TEMPLATES, identify: identify, rawCellCount: rawCellCount, redBlocks: redBlocks,
    generateValues: generateValues, splitBlocks: splitBlocks,
    isBadValue: isBadValue, formatValue: formatValue, rowsToTSV: rowsToTSV, normLabel: normLabel,
    EMBED_TYPES: EMBED_TYPES, reboundStrength: reboundStrength,
    computeGroup: computeGroup, generateData: generateData, planFill: planFill, roundX: roundX
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.WpsCalc = api;
})(typeof window !== 'undefined' ? window : globalThis);
