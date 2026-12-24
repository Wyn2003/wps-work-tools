/* 计算表模式核心逻辑：纯函数，浏览器与 Node 测试共用。
   v1.8.0 五表重组：分层正态生成（检测单元→测区→测位→测点），
   公式口径与用户确认的《五张计算表公式样板》一致。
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
      rawBlocks: raw, redRows: red, decimals: [1, 2, 1, 1], structure: { levels: [13, 10], points: 16 },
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
      redRows: red, decimals: [2, 2, 2], structure: { levels: [10, 10], points: 5 },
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
      rawBlocks: raw, redRows: red, decimals: [2, 2], structure: { levels: [36, 5], points: 12 },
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

  /* ---- 分层正态生成（v1.8.0） ----
     检测单元 → 测区 → 测位 → 测点逐层加正态波动：同一测区/测位内
     测点彼此接近，测区之间才有差异，像真实检测数据，不再是每个
     测点在最低~最高之间独立均匀乱跳。
     structure = {levels:[每层个数...], points:每叶测点数}，如回弹
     {levels:[构件数,10],points:16}、砖 {levels:[测区数,10],points:5}、
     砂浆 {levels:[测区数,5],points:12}。扁平顺序与各表原始区一致。
     黑框最低/最高为整批真实极值且正好出现：生成后只把最弱叶的
     最小点、最强叶的最大点替换为端点，不做全局缩放。
     生成后校验每叶极差/标准差合理性，不合规重试（上限 60 次，
     退化 rng 下返回违规最少的一批，端点保证不受影响）。 */
  function normal01(rng) { /* Box-Muller 标准正态 */
    var u = rng(); if (!(u > 0)) u = 1e-12; if (u >= 1) u = 1 - 1e-12;
    var v = rng();
    return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v);
  }
  function leafViolations(values, points, range) {
    var bad = 0, maxRange = Math.max(4, range * 0.7), maxSd = Math.max(1.5, range * 0.28);
    for (var i = 0; i + points <= values.length; i += points) {
      var leaf = values.slice(i, i + points);
      var mn = Math.min.apply(null, leaf), mx = Math.max.apply(null, leaf);
      var m = leaf.reduce(function (a, b) { return a + b; }, 0) / leaf.length;
      var sd = Math.sqrt(leaf.reduce(function (a, b) { return a + (b - m) * (b - m); }, 0) / leaf.length);
      if (mx - mn > maxRange || sd > maxSd) bad++;
    }
    return bad;
  }
  function hierarchicalOnce(lo, hi, structure, rng) {
    var range = hi - lo, mu = (lo + hi) / 2;
    var levelSd = [0.08, 0.07, 0.06], pointSd = range * 0.10;
    var values = [];
    (function walk(depth, center) {
      if (depth === structure.levels.length) {
        for (var i = 0; i < structure.points; i++) {
          var v = Math.round(center + normal01(rng) * pointSd);
          values.push(v < lo ? lo : (v > hi ? hi : v));
        }
        return;
      }
      var sd = range * (levelSd[depth] !== undefined ? levelSd[depth] : 0.05);
      for (var j = 0; j < structure.levels[depth]; j++) {
        walk(depth + 1, center + normal01(rng) * sd);
      }
    })(0, mu);
    /* 极端点替换：全局最小点→lo、全局最大点→hi（落在最弱/最强叶内） */
    var iMin = 0, iMax = 0;
    values.forEach(function (v, i) {
      if (v < values[iMin]) iMin = i;
      if (v > values[iMax]) iMax = i;
    });
    if (iMin === iMax) iMax = (iMin + 1) % values.length;
    values[iMin] = lo; values[iMax] = hi;
    return values;
  }
  function generateValues(min, max, count, rng, structure) {
    rng = rng || Math.random;
    if (!isFinite(min) || !isFinite(max)) throw new Error('实测最低、最高必须是数字');
    if (!(min < max)) throw new Error('实测最低必须小于实测最高');
    if (!Number.isInteger(count) || count < 2) throw new Error('原始测点数量异常');
    var lo = Math.round(min), hi = Math.round(max);
    if (hi <= lo) throw new Error('最低、最高太接近，四舍五入后没有可生成的整数范围，请拉开最低与最高');
    if (!structure) structure = { levels: [count], points: 1 };
    var total = structure.points;
    structure.levels.forEach(function (n) { total *= n; });
    if (total !== count) throw new Error('原始测点数量与分层结构不一致');
    var best = null, bestBad = Infinity, attempts = 0;
    for (var a = 0; a < 60; a++) {
      attempts++;
      var values = hierarchicalOnce(lo, hi, structure, rng);
      var bad = leafViolations(values, structure.points, hi - lo);
      if (bad < bestBad) { best = values; bestBad = bad; }
      if (bad === 0) break;
    }
    var actualMin = best[0], actualMax = best[0];
    best.forEach(function (v) { if (v < actualMin) actualMin = v; if (v > actualMax) actualMax = v; });
    return { values: best, actualMin: actualMin, actualMax: actualMax, lo: lo, hi: hi,
      attempts: attempts, violations: bestBad };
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

  /* ---- 钢材牌号合集（结构钢，抗拉强度范围按 GB/T 700 / GB/T 1591） ----
     targetEst 为里氏硬度推定值的生成中心，落在抗拉范围内；
     hlCenter 由样式B推定≈HL平均+73.3 反推（Q235≈346、Q355≈432）。 */
  var STEEL_GRADES = [
    { grade: 'Q235B', tensile: [370, 500], targetEst: 420 },
    { grade: 'Q355B', tensile: [470, 630], targetEst: 505 },
    { grade: 'Q355C', tensile: [470, 630], targetEst: 505 },
    { grade: 'Q355D', tensile: [470, 630], targetEst: 505 },
    { grade: 'Q390B', tensile: [490, 650], targetEst: 560 },
    { grade: 'Q390C', tensile: [490, 650], targetEst: 560 },
    { grade: 'Q390D', tensile: [490, 650], targetEst: 560 },
    { grade: 'Q420B', tensile: [520, 680], targetEst: 590 },
    { grade: 'Q420C', tensile: [520, 680], targetEst: 590 },
    { grade: 'Q460C', tensile: [550, 720], targetEst: 625 }
  ];
  STEEL_GRADES.forEach(function (g) { g.hlCenter = Math.round(g.targetEst - 73.3); });
  function steelGrade(name) {
    for (var i = 0; i < STEEL_GRADES.length; i++) {
      if (STEEL_GRADES[i].grade === name) return STEEL_GRADES[i];
    }
    throw new Error('未知钢材牌号：' + name);
  }

  var EMBED_TYPES = {
    rebound: {
      id: 'rebound', name: '混凝土回弹', kind: 'black', indexLabel: '构件',
      headers: ['平均值', '标准差', '最小值', '推定强度'],
      defaultMin: 33, defaultMax: 47, defaultGroups: 13, groupLabel: '构件数（生成行数）',
      zonesPerGroup: 10, pointsPerZone: 16, hasCarbon: true, defaultCarbon: 6,
      note: '每构件 10 测区 × 16 测点，去 3 最大 3 最小平均后按附录 A 换算（碳化深度 ≥6 口径）；推定强度 = 平均值 − 1.645 × 标准差。'
    },
    brick: {
      id: 'brick', name: '烧结砖 / 多孔砖', kind: 'black', indexLabel: '测区',
      headers: ['测区强度', '测位最小值', '测位最大值'],
      defaultMin: 23, defaultMax: 50, defaultGroups: 10, groupLabel: '测区数（生成行数）',
      zonesPerGroup: 10, pointsPerZone: 5, hasCarbon: false,
      note: '每测区 10 测位 × 5 测点，测位平均 H 按 0.02H² − 0.45H + 1.25 换算，测区强度取 10 测位平均；汇总含标准值与推定等级。'
    },
    mortar: {
      id: 'mortar', name: '砂浆回弹', kind: 'black', indexLabel: '测区',
      headers: ['测区强度', '测位最小值', '测位最大值'],
      defaultMin: 16.5, defaultMax: 22, defaultGroups: 12, groupLabel: '测区数（生成行数）',
      zonesPerGroup: 5, pointsPerZone: 12, hasCarbon: true, defaultCarbon: 3,
      note: '每测区 5 测位 × 12 测点，去最大最小平均后按碳化深度公式换算；推定值 = min(0.91 × 平均, 1.18 × 最小)，测区少于 6 个时取最小值。默认 12 测区（旧版 36 组已改为测区口径）。'
    },
    coating: {
      id: 'coating', name: '钢构件涂层厚度', kind: 'coating', indexLabel: '',
      headers: ['构件编号', '序号', '测点1', '测点2', '测点3', '平均值'],
      defaultGroups: 5, groupLabel: '构件数', hasGrade: true, defaultGrade: 'Q355B',
      hasDesign: true, defaultDesign: 100,
      note: '覆层测厚仪测防腐涂层厚度（μm）：每构件 5 处 × 3 测点，平均值为 15 个测点平均；判定：每处平均 ≥ 设计厚度 85% 且构件平均 ≥ 设计厚度。'
    },
    steel: {
      id: 'steel', name: '钢材强度（里氏硬度）', kind: 'steel', indexLabel: '',
      headers: ['构件位置', '测区1', '测区2', '测区3', '下限平均', '上限平均', '推定值', '设计材质'],
      defaultGroups: 5, groupLabel: '构件数', hasGrade: true, defaultGrade: 'Q235B',
      hasStyle: true, defaultStyle: 'B',
      note: '里氏硬度法推定钢材抗拉强度（N/mm²）：样式 B 下限 = HL 平均 − 1.7、上限 = 下限 + 150、推定取中值；样式 A 区间 [HLm, HLm + 130]、推定取中值平均。'
    }
  };

  function sortedCopy(a) { return a.slice().sort(function (x, y) { return x - y; }); }
  function avg(a) { return a.reduce(function (s, v) { return s + v; }, 0) / a.length; }
  function sampleStdev(a) {
    if (a.length < 2) return 0;
    var m = avg(a);
    return Math.sqrt(a.reduce(function (s, v) { return s + (v - m) * (v - m); }, 0) / (a.length - 1));
  }
  function fmt(v, decimals) { return formatValue(v, decimals); }

  /* 混凝土：一个构件 10 测区强度（原始 160 点） */
  function reboundZoneStrengths(raw) {
    var vals = [];
    for (var i = 0; i < 10; i++) {
      var pts = sortedCopy(raw.slice(i * 16, i * 16 + 16));
      var rm = roundX(avg(pts.slice(3, 13)), 1); /* 去 3 最大 3 最小，样板舍入点 */
      vals.push(reboundStrength(rm));
    }
    return vals;
  }
  /* 构件汇总：推定 = 平均 − 1.645×标准差（测区 ≥10）；测区 <10 取最小。
     平均/标准差先按样板舍入再算推定。 */
  function summarizeRebound(strengths, decimals) {
    var avgR = roundX(avg(strengths), decimals);
    var sdR = roundX(sampleStdev(strengths), 2);
    var mn = Math.min.apply(null, strengths);
    var est = strengths.length >= 10 ? roundX(avgR - 1.645 * sdR, decimals) : mn;
    return [avgR, sdR, mn, est];
  }
  /* 砖：一个测区（原始 50 点）→ [测区强度, 测位最小, 测位最大]，测位换算先舍入 2 位（样板） */
  function brickZone(raw) {
    var vals = [];
    for (var i = 0; i < 10; i++) {
      var h = avg(raw.slice(i * 5, i * 5 + 5));
      vals.push(roundX(0.02 * h * h - 0.45 * h + 1.25, 2));
    }
    return [roundX(avg(vals), 2), Math.min.apply(null, vals), Math.max.apply(null, vals)];
  }
  function mortarConvert(p, carbon) {
    if (carbon >= 3) return Math.pow(p, 3.6) * 6.34e-5;
    if (carbon <= 1) return Math.pow(p, 3.57) * 13.97e-5;
    return Math.pow(p, 3.04) * 4.85e-4;
  }
  /* 砂浆：一个测区（原始 60 点）→ [测区强度, 测位最小, 测位最大] */
  function mortarZone(raw, carbon) {
    var vals = [];
    for (var i = 0; i < 5; i++) {
      var pts = sortedCopy(raw.slice(i * 12, i * 12 + 12));
      var p = avg(pts.slice(1, 11)); /* 去最大最小 */
      vals.push(roundX(mortarConvert(p, carbon), 2));
    }
    return [roundX(avg(vals), 2), Math.min.apply(null, vals), Math.max.apply(null, vals)];
  }
  /* 单组计算（兼容旧接口）：rebound 一构件 / brick 一测区 / mortar 一测区 */
  function computeGroup(typeId, raw, carbon, decimals) {
    decimals = decimals === 2 ? 2 : 1;
    if (typeId === 'rebound') return summarizeRebound(reboundZoneStrengths(raw), decimals);
    if (typeId === 'brick') return brickZone(raw);
    if (typeId === 'mortar') return mortarZone(raw, carbon);
    throw new Error('未知计算表类型：' + typeId);
  }
  /* 砖检测单元汇总：标准值 = 平均 − 1.8×标准差，推定等级按平均/标准值双控 */
  function summarizeBrick(zoneVals, decimals) {
    var avgR = roundX(avg(zoneVals), decimals);
    var sdR = roundX(sampleStdev(zoneVals), 2);
    var cv = avgR ? roundX(sdR / avgR, 2) : 0;
    var std = roundX(avgR - 1.8 * sdR, decimals);
    var grade = 'MU7.5';
    var table = [['MU25', 25, 18], ['MU20', 20, 14], ['MU15', 15, 10], ['MU10', 10, 6.5], ['MU7.5', 7.5, 5.0]];
    for (var i = 0; i < table.length; i++) {
      if (avgR >= table[i][1] && std >= table[i][2]) { grade = table[i][0]; break; }
    }
    return { avg: avgR, sd: sdR, cv: cv, std: std, grade: grade };
  }
  /* 砂浆检测单元汇总：推定 = min(0.91×平均, 1.18×最小)，测区 <6 取最小 */
  function summarizeMortar(zoneVals, decimals) {
    var avgR = roundX(avg(zoneVals), decimals === 2 ? 2 : 1);
    var sdR = roundX(sampleStdev(zoneVals), 2);
    var cv = avgR ? roundX(sdR / avgR, 2) : 0;
    var mn = Math.min.apply(null, zoneVals);
    var est = zoneVals.length >= 6 ? roundX(Math.min(0.91 * avgR, 1.18 * mn), decimals) : mn;
    return { avg: avgR, sd: sdR, cv: cv, min: mn, est: est };
  }

  function summaryBlock(title, items) {
    return {
      title: title, items: items,
      text: items.map(function (it) { return it.label + '：' + it.text; }).join('\r\n')
    };
  }

  function coatingJudgment(placeAvgs, memberAvg, design) {
    return memberAvg >= design && Math.min.apply(null, placeAvgs) >= design * 0.85;
  }
  function steelStyleB(zones) {
    var lower = roundX(avg(zones) - 1.7, 0), upper = lower + 150;
    return { lower: lower, upper: upper, est: roundX((lower + upper) / 2, 0) };
  }
  function steelStyleAEst(zones) { return roundX(avg(zones) + 65, 0); }

  /* 涂层厚度：每构件 5 处 × 3 测点整数 μm，分层波动，判定合格才返回 */
  function generateCoating(gradeName, design, groups, rng, decimals) {
    var g = steelGrade(gradeName);
    if (!(isFinite(design) && design > 0)) throw new Error('设计厚度必须是大于 0 的数字（μm）');
    var rows = [], texts = [], memberAvgs = [], judgments = [], allPts = [];
    for (var m = 0; m < groups; m++) {
      var member = null;
      for (var attempt = 0; attempt < 200 && !member; attempt++) {
        var mc = design * 1.05 + normal01(rng) * design * 0.025;
        var places = [], ptsAll = [];
        for (var i = 0; i < 5; i++) {
          var pc = mc + normal01(rng) * design * 0.018;
          var pts = [];
          for (var j = 0; j < 3; j++) {
            var v = Math.round(pc + normal01(rng) * design * 0.022);
            if (v < 1) v = 1;
            pts.push(v); ptsAll.push(v);
          }
          places.push(pts);
        }
        var placeAvgs = places.map(avg);
        var memberAvg = avg(ptsAll);
        if (memberAvg >= design &&
            Math.min.apply(null, placeAvgs) >= design * 0.85 &&
            Math.min.apply(null, ptsAll) >= design * 0.75 &&
            Math.max.apply(null, ptsAll) <= design * 1.3) {
          member = { places: places, avg: memberAvg, placeAvgs: placeAvgs };
        }
      }
      if (!member) throw new Error('涂层厚度生成失败，请重试');
      var name = 'GZ' + (m + 1);
      var avgR = roundX(member.avg, decimals);
      memberAvgs.push(avgR);
      var pass = member.avg >= design && Math.min.apply(null, member.placeAvgs) >= design * 0.85;
      judgments.push(name + ' ' + (pass ? '合格' : '不合格'));
      member.places.forEach(function (pts, i) {
        pts.forEach(function (v) { allPts.push(v); });
        rows.push([i === 0 ? name : '', i + 1, pts[0], pts[1], pts[2], i === 0 ? avgR : '']);
        texts.push([i === 0 ? name : '', String(i + 1), String(pts[0]), String(pts[1]), String(pts[2]),
          i === 0 ? fmt(avgR, decimals) : '']);
      });
    }
    var allPass = judgments.every(function (s) { return /合格$/.test(s) && !/不合格/.test(s); });
    return {
      rows: rows, texts: texts, rawCount: allPts.length,
      actualMin: Math.min.apply(null, allPts), actualMax: Math.max.apply(null, allPts),
      summary: summaryBlock('涂层厚度判定', [
        { label: '钢材牌号', text: g.grade },
        { label: '设计厚度', text: design + ' μm' },
        { label: '构件平均值范围', text: fmt(Math.min.apply(null, memberAvgs), decimals) + ' ~ ' +
          fmt(Math.max.apply(null, memberAvgs), decimals) + ' μm' },
        { label: '各构件判定', text: judgments.join('；') },
        { label: '总体判定', text: allPass ? '合格' : '不合格' }
      ])
    };
  }

  /* 钢材强度（里氏硬度）：样式 A / B，推定落在牌号抗拉范围内 */
  function generateSteel(gradeName, groups, style, rng, decimals) {
    var g = steelGrade(gradeName);
    style = style === 'A' ? 'A' : 'B';
    var rows = [], texts = [], ests = [], allHl = [];
    var headers = style === 'B'
      ? ['构件位置', '测区1', '测区2', '测区3', '下限平均', '上限平均', '推定值', '设计材质']
      : ['构件编号', '冲击方向', '测区硬度HLm', '抗拉最小值', '抗拉最大值', '推定值'];
    for (var m = 0; m < groups; m++) {
      var zones = null, est = null;
      for (var attempt = 0; attempt < 200 && !zones; attempt++) {
        var mc = g.hlCenter + normal01(rng) * 5;
        var zs = [];
        for (var i = 0; i < 3; i++) zs.push(Math.round(mc + normal01(rng) * 7));
        var hlAvg = avg(zs);
        var e = style === 'B' ? steelStyleB(zs).est : steelStyleAEst(zs);
        if (e >= g.tensile[0] + 5 && e <= g.tensile[1] - 5) { zones = zs; est = e; }
      }
      if (!zones) throw new Error('钢材强度生成失败，请重试');
      zones.forEach(function (v) { allHl.push(v); });
      ests.push(est);
      if (style === 'B') {
        var sb = steelStyleB(zones), lower = sb.lower, upper = sb.upper;
        var loc = '钢柱' + (m + 1);
        rows.push([loc, zones[0], zones[1], zones[2], lower, upper, est, g.grade]);
        texts.push([loc, String(zones[0]), String(zones[1]), String(zones[2]),
          fmt(lower, decimals), fmt(upper, decimals), fmt(est, decimals), g.grade]);
      } else {
        var name = 'GZ' + (m + 1);
        zones.forEach(function (hl, i) {
          rows.push([i === 0 ? name : '', i === 0 ? '水平' : '', hl, hl, hl + 130, i === 0 ? est : '']);
          texts.push([i === 0 ? name : '', i === 0 ? '水平' : '', String(hl),
            fmt(hl, decimals), fmt(hl + 130, decimals), i === 0 ? fmt(est, decimals) : '']);
        });
      }
    }
    var inRange = ests.every(function (e) { return e >= g.tensile[0] && e <= g.tensile[1]; });
    return {
      rows: rows, texts: texts, headers: headers, rawCount: allHl.length,
      actualMin: Math.min.apply(null, allHl), actualMax: Math.max.apply(null, allHl),
      summary: summaryBlock('钢材强度汇总', [
        { label: '设计钢材材质', text: g.grade },
        { label: '抗拉强度范围', text: g.tensile[0] + ' ~ ' + g.tensile[1] + ' N/mm²' },
        { label: '推定值范围', text: fmt(Math.min.apply(null, ests), decimals) + ' ~ ' +
          fmt(Math.max.apply(null, ests), decimals) + ' N/mm²' },
        { label: '判定', text: inRange ? '推定值均在抗拉强度范围内' : '有推定值超出抗拉强度范围' }
      ])
    };
  }

  /* 生成整批数据。options: {decimals:1|2, grade, design, style}
     返回 {type, headers, indexLabel, rows, texts, summary, actualMin, actualMax, rawCount, rawValues} */
  function generateData(typeId, min, max, groups, carbon, rng, options) {
    var t = EMBED_TYPES[typeId];
    if (!t) throw new Error('未知计算表类型：' + typeId);
    if (rng && typeof rng === 'object') { options = rng; rng = null; }
    options = options || {};
    rng = rng || Math.random;
    var decimals = options.decimals === 2 ? 2 : 1;
    if (!Number.isInteger(groups) || groups < 1 || groups > 200) {
      throw new Error(t.groupLabel + '必须是 1 到 200 之间的整数');
    }
    if (t.kind === 'coating') {
      var coat = generateCoating(options.grade || t.defaultGrade,
        options.design !== undefined ? options.design : t.defaultDesign, groups, rng, decimals);
      coat.type = t; coat.headers = t.headers; coat.indexLabel = ''; coat.decimals = decimals;
      return coat;
    }
    if (t.kind === 'steel') {
      var steel = generateSteel(options.grade || t.defaultGrade, groups,
        options.style || t.defaultStyle, rng, decimals);
      steel.type = t; steel.indexLabel = ''; steel.decimals = decimals;
      return steel;
    }
    if (t.hasCarbon && carbon === undefined) carbon = t.defaultCarbon;
    if (t.hasCarbon && !(isFinite(carbon) && carbon >= 0)) throw new Error('碳化深度必须是大于等于 0 的数字');
    var perGroup = t.zonesPerGroup * t.pointsPerZone;
    var total = groups * perGroup;
    var structure = { levels: [groups, t.zonesPerGroup], points: t.pointsPerZone };
    var gen = generateValues(min, max, total, rng, structure);
    var rows = [], texts = [], zoneVals = [];
    for (var gi = 0; gi < groups; gi++) {
      var raw = gen.values.slice(gi * perGroup, (gi + 1) * perGroup);
      var row = computeGroup(typeId, raw, carbon, decimals);
      rows.push(row);
      if (typeId === 'brick' || typeId === 'mortar') zoneVals.push(row[0]);
      texts.push(row.map(function (v) { return fmt(v, decimals); }));
    }
    var summary;
    if (typeId === 'rebound') {
      var ests = rows.map(function (r) { return r[3]; });
      summary = summaryBlock('混凝土回弹汇总', [
        { label: '构件数', text: String(groups) },
        { label: '推定强度最小值', text: fmt(Math.min.apply(null, ests), decimals) + ' MPa' },
        { label: '推定强度平均值', text: fmt(roundX(avg(ests), decimals), decimals) + ' MPa' },
        { label: '碳化深度', text: carbon + ' mm（附录 A 换算表为 ≥6 口径）' }
      ]);
    } else if (typeId === 'brick') {
      var sb = summarizeBrick(zoneVals, decimals);
      summary = summaryBlock('烧结砖检测单元汇总', [
        { label: '平均值', text: fmt(sb.avg, decimals) + ' MPa' },
        { label: '标准差', text: fmt(sb.sd, 2) },
        { label: '变异系数', text: fmt(sb.cv, 2) },
        { label: '标准值', text: fmt(sb.std, decimals) + ' MPa' },
        { label: '推定等级', text: sb.grade }
      ]);
    } else {
      var sm = summarizeMortar(zoneVals, decimals);
      summary = summaryBlock('砂浆检测单元汇总', [
        { label: '平均值', text: fmt(sm.avg, decimals) + ' MPa' },
        { label: '标准差', text: fmt(sm.sd, 2) },
        { label: '变异系数', text: fmt(sm.cv, 2) },
        { label: '测区最小值', text: fmt(sm.min, decimals) + ' MPa' },
        { label: '推定值', text: fmt(sm.est, decimals) + ' MPa' }
      ]);
    }
    return {
      type: t, headers: t.headers, indexLabel: t.indexLabel, decimals: decimals,
      rows: rows, texts: texts, summary: summary,
      actualMin: gen.actualMin, actualMax: gen.actualMax, rawCount: total,
      rawValues: gen.values, attempts: gen.attempts, violations: gen.violations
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
    EMBED_TYPES: EMBED_TYPES, STEEL_GRADES: STEEL_GRADES, steelGrade: steelGrade,
    reboundStrength: reboundStrength, leafViolations: leafViolations,
    computeGroup: computeGroup, generateData: generateData, planFill: planFill, roundX: roundX,
    summarizeRebound: summarizeRebound, summarizeBrick: summarizeBrick, summarizeMortar: summarizeMortar,
    generateCoating: generateCoating, generateSteel: generateSteel,
    coatingJudgment: coatingJudgment, steelStyleB: steelStyleB, steelStyleAEst: steelStyleAEst
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.WpsCalc = api;
})(typeof window !== 'undefined' ? window : globalThis);
