(function () {
  'use strict';
  var PT_PER_CM = 72 / 2.54;
  function $(id) { return document.getElementById(id); }
  /* 枚举值缓存：旧版每次调用都跨 JSAPI 读 Application.Enum，循环里成千上万次；
     现在每个枚举只读一次。 */
  var enumCache = {};
  function enumVal(name, fallback) {
    if (Object.prototype.hasOwnProperty.call(enumCache, name)) return enumCache[name];
    var v = fallback;
    try {
      if (window.Application && window.Application.Enum && window.Application.Enum[name] !== undefined) v = window.Application.Enum[name];
      else if (window.wps && window.wps.Enum && window.wps.Enum[name] !== undefined) v = window.wps.Enum[name];
    } catch (e) {}
    enumCache[name] = v;
    return v;
  }
  function hostType() {
    try {
      var app = window.Application;
      if (app) {
        if (app.ActiveWorkbook) return 'et';
        if (app.ActiveDocument) return 'wps';
        if (typeof app.Workbooks !== 'undefined' && typeof app.Documents === 'undefined') return 'et';
        if (typeof app.Documents !== 'undefined' && typeof app.Workbooks === 'undefined') return 'wps';
      }
    } catch (e) {}
    try { if (window.wps.EtApplication().ActiveWorkbook) return 'et'; } catch (e2) {}
    try { if (window.wps.WpsApplication().ActiveDocument) return 'wps'; } catch (e3) {}
    return 'unknown';
  }
  var HOST = hostType();
  function app() {
    // 官方模板以 window.Application 为宿主应用对象；仅在其缺失时回退
    if (window.Application) return window.Application;
    try {
      if (HOST === 'et' && window.wps.EtApplication) return window.wps.EtApplication();
      if (HOST === 'wps' && window.wps.WpsApplication) return window.wps.WpsApplication();
    } catch (e) {}
    return window.Application;
  }
  function storageGet(key) {
    try { return window.Application.PluginStorage.getItem(key); } catch (e) {}
    try { return window.wps.PluginStorage.getItem(key); } catch (e0) {}
    try { return window.localStorage.getItem(key); } catch (e2) { return null; }
  }
  function storageSet(key, val) {
    try { window.Application.PluginStorage.setItem(key, val); return; } catch (e) {}
    try { window.wps.PluginStorage.setItem(key, val); return; } catch (e0) {}
    try { window.localStorage.setItem(key, val); } catch (e2) {}
  }
  function setStatus(id, msg, isErr) {
    var el = $(id); el.textContent = msg || '';
    /* 仅决定状态提示的配色：错误红、警告黄、成功绿、其余信息蓝 */
    var cls = '';
    if (msg) {
      if (/警告|不要粘贴|自动复制被拦截/.test(msg)) cls = 'warn';
      else if (isErr && /^已/.test(msg) && /失败/.test(msg)) cls = 'warn'; /* 部分成功 */
      else if (isErr) cls = 'err';
      else if (/没有找到|没有扫描到/.test(msg)) cls = 'warn';
      else if (/^已|^共扫描到|^共找到|已复制到剪贴板|已生成|已填入/.test(msg)) cls = 'ok';
    }
    el.className = cls;
  }

  /* ---------- 流畅度基础设施（v1.3.1） ----------
     批量操作期间关闭屏幕刷新（表格侧另切手动计算），结束恢复原值；
     长循环按 40ms 时间片分片，超时让出主线程，面板不冻结。
     UndoRecord 在整批（含跨分片）期间保持打开，一步撤销语义不变；
     分片期间禁用相关按钮防重复点击，用户改文档的风险由既有复核兜底。 */
  function beginBatch(opts) {
    opts = opts || {};
    var a = app();
    var st = { app: a, undo: false, screenPrev: undefined, calcPrev: undefined };
    if (!a) return st;
    if (opts.undo) {
      try {
        if (a.UndoRecord && a.UndoRecord.StartCustomRecord) {
          a.UndoRecord.StartCustomRecord(opts.undo);
          st.undo = true;
        }
      } catch (e) { st.undo = false; }
    }
    try { st.screenPrev = a.ScreenUpdating; } catch (e2) {}
    try { a.ScreenUpdating = false; } catch (e3) {}
    if (opts.manualCalc) {
      try { st.calcPrev = a.Calculation; } catch (e4) {}
      try { a.Calculation = -4135; } catch (e5) {} /* xlCalculationManual */
    }
    return st;
  }
  function restoreCalc(st) {
    if (st && st.calcPrev !== undefined) {
      try { st.app.Calculation = st.calcPrev; } catch (e) {}
      st.calcPrev = undefined;
    }
  }
  function endBatch(st) {
    if (!st || !st.app) return;
    restoreCalc(st);
    if (st.undo) { try { st.app.UndoRecord.EndCustomRecord(); } catch (e) {} st.undo = false; }
    try { st.app.ScreenUpdating = st.screenPrev === undefined ? true : st.screenPrev; } catch (e2) {}
  }
  /* 时间片分片遍历：首片同步执行（小批量与旧版行为一致、立即完成），
     单片超过约 40ms 才 setTimeout 让出；progress(doneCount,total) 每片回调。 */
  function eachChunked(items, fn, done, progress) {
    var i = 0, n = items.length;
    function step() {
      var t0 = Date.now();
      while (i < n) {
        fn(items[i], i);
        i++;
        if (i % 8 === 0 && Date.now() - t0 >= 40) break;
      }
      if (progress) progress(i, n);
      if (i < n) setTimeout(step, 0);
      else if (done) done();
    }
    step();
  }
  function setBusy(ids, busy) {
    ids.forEach(function (id) { var el = $(id); if (el) el.disabled = busy; });
  }

  /* ---------- 设置记忆 ---------- */
  var SETTINGS_KEY = 'WpsWorkTools_settings_v1';
  function saveSettings() {
    var s = {
      min: $('min').value, max: $('max').value, decimals: $('decimals').value,
      count: $('count').value, useStep: $('useStep').checked, step: $('step').value,
      allowRepeat: $('allowRepeat').checked, separator: $('separator').value,
      photoW: $('photoW').value, photoH: $('photoH').value
    };
    storageSet(SETTINGS_KEY, JSON.stringify(s));
  }
  function loadSettings() {
    try {
      var raw = storageGet(SETTINGS_KEY);
      if (!raw) return;
      var s = JSON.parse(raw);
      ['min', 'max', 'decimals', 'count', 'step', 'separator', 'photoW', 'photoH'].forEach(function (k) {
        if (s[k] !== undefined && $(k)) $(k).value = s[k];
      });
      if (s.useStep !== undefined) $('useStep').checked = !!s.useStep;
      if (s.allowRepeat !== undefined) $('allowRepeat').checked = !!s.allowRepeat;
    } catch (e) {}
    $('step').disabled = !$('useStep').checked;
  }

  /* ---------- 页签 ---------- */
  var lastStoredTab = null;
  function showTab(tab) {
    if (HOST === 'et' && (tab === 'photo' || tab === 'red' || tab === 'report' || tab === 'ai')) tab = 'random';
    $('paneRandom').style.display = tab === 'random' ? '' : 'none';
    $('paneRed').style.display = tab === 'red' ? '' : 'none';
    $('paneCalc').style.display = tab === 'calc' ? '' : 'none';
    $('panePhoto').style.display = tab === 'photo' ? '' : 'none';
    $('paneReport').style.display = tab === 'report' ? '' : 'none';
    $('paneAi').style.display = tab === 'ai' ? '' : 'none';
    $('paneSettings').style.display = tab === 'settings' ? '' : 'none';
    $('panePrefix').style.display = tab === 'prefix' ? '' : 'none';
    $('tabRandom').className = tab === 'random' ? 'on' : '';
    $('tabRed').className = tab === 'red' ? 'on' : '';
    $('tabCalc').className = tab === 'calc' ? 'on' : '';
    $('tabPhoto').className = tab === 'photo' ? 'on' : '';
    $('tabReport').className = tab === 'report' ? 'on' : '';
    $('tabAi').className = tab === 'ai' ? 'on' : '';
    $('tabSettings').className = tab === 'settings' ? 'on' : '';
    $('tabPrefix').className = tab === 'prefix' ? 'on' : '';
    if (tab !== lastStoredTab) { storageSet('WpsWorkTools_active_tab', tab); lastStoredTab = tab; }
    if (tab === 'calc') { initWordCalc(); if (HOST === 'et') refreshCalc(false); }
    if (tab === 'red') scanRed();
    if (tab === 'ai' || tab === 'settings') initAi();
  }
  $('tabRandom').onclick = function () { showTab('random'); };
  $('tabRed').onclick = function () { showTab('red'); };
  $('tabCalc').onclick = function () { showTab('calc'); };
  $('tabPhoto').onclick = function () { showTab('photo'); };
  $('tabReport').onclick = function () { showTab('report'); };
  $('tabAi').onclick = function () { showTab('ai'); };
  $('tabSettings').onclick = function () { showTab('settings'); };
  $('tabPrefix').onclick = function () { showTab('prefix'); };
  if (HOST === 'et') {
    $('tabPhoto').style.display = 'none';
    $('tabRed').style.display = 'none';
    $('tabReport').style.display = 'none';
    $('tabAi').style.display = 'none';
    $('calcWord').style.display = '';
    $('calcEt').style.display = '';
    $('btnWcalcFill').textContent = '填入选中单元格';
    $('sepRow').style.display = 'none';
    $('prefixHint').textContent = '表格模式：选中几行后，在选中区域第一列的对应行单元格内容前加前缀（数字会变成带前缀的文字）。';
    $('randomHint').textContent = '表格模式：选中一片单元格后逐格填入；只选一个单元格且数量大于 1 时从该格向下填。选区多于 1 格时以选区格数为准。';
  } else {
    $('calcWord').style.display = '';
    $('calcEt').style.display = 'none';
    $('prefixHint').textContent = '文字模式：选中文档表格的几行时加在每行第一个选中单元格的行首；选中普通段落时加在段落开头。';
    $('randomHint').textContent = '文字模式：选中表格多个单元格时逐格填入（每格一个，以选区格数为准）；单格内插入光标处，选中文字时替换选中的内容。';
  }

  /* ---------- 随机数 ---------- */
  function readCfg(effectiveCount) {
    return {
      min: $('min').value, max: $('max').value,
      decimals: parseInt($('decimals').value, 10),
      count: effectiveCount !== undefined ? effectiveCount : parseInt($('count').value, 10),
      useStep: $('useStep').checked, step: $('step').value,
      allowRepeat: $('allowRepeat').checked
    };
  }

  function etColName(n) {
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function etAreas() {
    var a = app();
    if (!a || !a.ActiveWorkbook) throw new Error('当前没有打开的工作簿');
    var sel = a.Selection;
    if (!sel) throw new Error('请先在表格中选中单元格');
    var areas = [];
    try {
      var ac = sel.Areas ? sel.Areas.Count : 1;
      for (var i = 1; i <= ac; i++) areas.push(sel.Areas.Item(i));
    } catch (e) { areas = [sel]; }
    return { app: a, areas: areas };
  }
  /* 预览只需格数：按区域行列数直接算，不逐格枚举（旧版预览就逐格读 MergeCells）。
     含合并单元格时格数以插入时去重为准，插入会按实际格数重新生成。 */
  function etSelectionCount() {
    var ctx = etAreas(), total = 0;
    ctx.areas.forEach(function (area) {
      var rows = area.Rows.Count, cols = area.Columns.Count;
      if (rows * cols > 10000) throw new Error('选区过大（' + rows + '×' + cols + '），一次最多填充 10000 格，请缩小选区');
      total += rows * cols;
    });
    if (!total) throw new Error('选区中没有可填充的单元格');
    var want = parseInt($('count').value, 10);
    if (total === 1 && want > 1) {
      if (want > 10000) throw new Error('一次最多生成 10000 个随机数，请减小数量');
      return want;
    }
    return total;
  }

  /* 表格目标单元格：单区域且无合并时走整块 Value2 读写（blockRange），
     不再逐格赋值；多区域/含合并才逐格枚举并去重。 */
  function etTargets() {
    var ctx = etAreas(), a = ctx.app, areas = ctx.areas;
    var want = parseInt($('count').value, 10);
    if (areas.length === 1) {
      var area = areas[0], rows = area.Rows.Count, cols = area.Columns.Count;
      if (rows * cols > 10000) throw new Error('选区过大（' + rows + '×' + cols + '），一次最多填充 10000 格，请缩小选区');
      if (rows * cols === 1 && want > 1) {
        if (want > 10000) throw new Error('一次最多生成 10000 个随机数，请减小数量');
        var sheet = a.ActiveSheet;
        var firstRow = area.Row, firstCol = area.Column;
        var maxRow = 1048576;
        try { maxRow = sheet.Rows.Count; } catch (e3) {}
        if (firstRow + want - 1 > maxRow) throw new Error('从当前单元格向下填 ' + want + ' 个会超出工作表范围');
        var addr = etColName(firstCol) + firstRow + ':' + etColName(firstCol) + (firstRow + want - 1);
        return { blockRange: sheet.Range(addr), blockRows: want, blockCols: 1, count: want, mergedSkipped: 0, area: area };
      }
      var mergeCells = null;
      try { mergeCells = area.MergeCells; } catch (e4) {}
      if (mergeCells === false) {
        return { blockRange: area, blockRows: rows, blockCols: cols, count: rows * cols, mergedSkipped: 0, area: area };
      }
      /* MergeCells 为 true/null/读不到：可能含合并，走逐格去重 */
    }
    var cells = [], seenMerge = {}, mergedSkipped = 0;
    areas.forEach(function (area2) {
      var rows2 = area2.Rows.Count, cols2 = area2.Columns.Count;
      if (rows2 * cols2 > 10000) throw new Error('选区过大（' + rows2 + '×' + cols2 + '），一次最多填充 10000 格，请缩小选区');
      for (var r = 1; r <= rows2; r++) {
        for (var c = 1; c <= cols2; c++) {
          var cell = area2.Cells.Item(r, c);
          var key = null, target = cell;
          try {
            if (cell.MergeCells) {
              var ma = cell.MergeArea;
              key = ma.Address;
              target = ma.Cells.Item(1, 1);
              if (seenMerge[key]) { mergedSkipped++; continue; }
              seenMerge[key] = 1;
            }
          } catch (e2) {}
          cells.push(target);
        }
      }
    });
    if (!cells.length) throw new Error('选区中没有可填充的单元格');
    if (cells.length === 1 && want > 1) {
      if (want > 10000) throw new Error('一次最多生成 10000 个随机数，请减小数量');
      var first = cells[0], sheet2 = a.ActiveSheet;
      var maxRow2 = 1048576;
      try { maxRow2 = sheet2.Rows.Count; } catch (e5) {}
      if (first.Row + want - 1 > maxRow2) throw new Error('从当前单元格向下填 ' + want + ' 个会超出工作表范围');
      cells = [];
      for (var k = 0; k < want; k++) cells.push(sheet2.Cells.Item(first.Row + k, first.Column));
    }
    return { cells: cells, count: cells.length, mergedSkipped: mergedSkipped };
  }

  /* 文字模式表格选区目标格：
     优先按选区 Range 与表格各单元格 Range 的交叠判定（选中整行/整列、
     跨行拖选都算），Selection.Cells 在部分 WPS 版本对整行选区只报 1 格，
     不能只靠它；交叠判定不可用时回退 Selection.Cells。
     合并单元格按 Range Start/End 去重只填一次。 */
  function wpsTableTargets(allowSingle) {
    var a = app();
    if (!a || !a.ActiveDocument) return null;
    var sel = a.Selection;
    if (!sel) return null;
    var inTable = false;
    try { inTable = !!sel.Information(enumVal('wdWithInTable', 12)); } catch (e) { inTable = false; }
    var selStart = null, selEnd = null;
    try { selStart = sel.Range.Start; selEnd = sel.Range.End; } catch (e0) {}
    var cells = [], seen = {};
    function addCell(cell) {
      if (!cell) return;
      var start = null, end = null, key = null;
      try { var rg = cell.Range; start = rg.Start; end = rg.End; key = start + ':' + end; } catch (e4) {}
      if (key !== null) {
        if (seen[key]) return;
        seen[key] = 1;
      }
      var rowIndex = null, colIndex = null;
      try { rowIndex = cell.RowIndex; } catch (e5) {}
      try { colIndex = cell.ColumnIndex; } catch (e6) {}
      cells.push({ cell: cell, start: start, end: end, rowIndex: rowIndex, colIndex: colIndex });
    }
    var viaTable = false;
    if (selStart !== null && selEnd !== null && selEnd > selStart) {
      try {
        var table = sel.Tables && sel.Tables.Count > 0 ? sel.Tables.Item(1) : null;
        if (table && table.Rows && table.Columns &&
            table.Rows.Count * table.Columns.Count <= 20000) {
          for (var r = 1; r <= table.Rows.Count; r++) {
            var rowCells = table.Rows.Item(r).Cells;
            for (var c = 1; c <= rowCells.Count; c++) {
              var cell = rowCells.Item(c);
              var cs = null, ce = null;
              try { cs = cell.Range.Start; ce = cell.Range.End; } catch (e7) {}
              if (cs !== null && ce !== null && cs < selEnd && ce > selStart) addCell(cell);
            }
          }
          viaTable = cells.length > 0;
        }
      } catch (e8) { cells = []; seen = {}; viaTable = false; }
    }
    if (!viaTable) {
      if (!inTable) return null;
      var coll, n;
      try {
        coll = sel.Cells;
        n = coll.Count;
      } catch (e2) {
        throw new Error('无法读取表格选区单元格，请重新选中要填充的单元格后再试');
      }
      if (!n) return null;
      for (var i = 1; i <= n; i++) {
        try { addCell(coll.Item(i)); } catch (e3) {}
      }
    }
    if (!cells.length) return null;
    if (cells.length > 10000) throw new Error('选区共 ' + cells.length + ' 格，一次最多填充 10000 格，请缩小选区');
    if (cells.length <= 1 && !allowSingle) return null;
    cells.sort(function (x, y) {
      var xs = x.start === null ? 0 : x.start, ys = y.start === null ? 0 : y.start;
      return xs - ys;
    });
    return { cells: cells };
  }
  function wpsTableCount() {
    var t = wpsTableTargets(true);
    return t ? t.cells.length : 0;
  }

  /* 替换单元格内容：保留末尾段落标记与单元格结束标记，不破坏表格结构与段落格式。
     pre 为已缓存的 {start,end}，有则不再重复读 cell.Range。 */
  function setCellText(doc, cell, text, pre) {
    /* 调用方一律从最后一格往前写，缓存偏移不会被前面的写入挪动 */
    var start, end, r = null;
    if (pre && pre.start !== null && pre.start !== undefined && pre.end !== null && pre.end !== undefined) {
      start = pre.start; end = pre.end;
    } else {
      r = cell.Range;
      start = r.Start; end = r.End;
    }
    if (end - start >= 2 && doc && typeof doc.Range === 'function') {
      doc.Range(start, end - 2).Text = text;
    } else if (end > start && doc && typeof doc.Range === 'function') {
      doc.Range(start, end - 1).Text = text;
    } else {
      if (!r) r = cell.Range;
      r.Text = text;
    }
  }

  var lastResult = null, lastCfgKey = '';
  function cfgKey(cfg) { return JSON.stringify(cfg); }
  function preview() {
    saveSettings();
    setStatus('status', '');
    try {
      var effCount, multiCell = false;
      if (HOST === 'et') {
        effCount = etSelectionCount();
        multiCell = true;
        if (effCount !== parseInt($('count').value, 10)) {
          setStatus('status', '选区共 ' + effCount + ' 格，本次按选区格数生成 ' + effCount + ' 个。');
        }
      } else {
        var wtCount = wpsTableCount();
        if (wtCount > 1) {
          effCount = wtCount;
          multiCell = true;
          if (effCount !== parseInt($('count').value, 10)) {
            setStatus('status', '选区共 ' + effCount + ' 格，本次按选区格数生成 ' + effCount + ' 个，将逐格填入。');
          } else {
            setStatus('status', '选区共 ' + effCount + ' 格，将逐格填入，每格一个。');
          }
        }
      }
      var cfg = readCfg(effCount);
      lastResult = window.WpsRandom.generate(cfg);
      lastCfgKey = cfgKey(cfg);
      var show = lastResult.texts.slice(0, 200).join(multiCell ? ', ' : $('separator').value.replace(/\\n/g, '\n'));
      if (lastResult.texts.length > 200) show += ' …（共 ' + lastResult.texts.length + ' 个，仅预览前 200 个）';
      $('preview').textContent = show;
      return lastResult;
    } catch (e) {
      lastResult = null;
      $('preview').textContent = '';
      setStatus('status', e.message || String(e), true);
      return null;
    }
  }

  function insertRandom() {
    saveSettings();
    setStatus('status', '');
    try {
      if (HOST === 'et') {
        var t = etTargets();
        var cfg = readCfg(t.count);
        var res = (lastResult && lastCfgKey === cfgKey(cfg)) ? lastResult : window.WpsRandom.generate(cfg);
        var fmt = cfg.decimals > 0 ? '0.' + new Array(cfg.decimals + 1).join('0') : '0';
        var finishEt = function (ok, failN, firstErr) {
          lastResult = null;
          setBusy(['btnInsert', 'btnPreview'], false);
          setStatus('status', '已填充 ' + ok + ' 格' + (failN ? '，失败 ' + failN + ' 格（' + firstErr + '，可能工作表被保护）' : '') +
            (t.mergedSkipped ? '；合并单元格区域只填左上角，已跳过 ' + t.mergedSkipped + ' 格' : '') + '。', failN > 0);
        };
        setBusy(['btnInsert', 'btnPreview'], true);
        var batchEt = beginBatch({ manualCalc: true });
        var blockDone = false;
        if (t.blockRange) {
          try {
            var grid = [], gi = 0;
            for (var gr = 0; gr < t.blockRows; gr++) {
              var grow = [];
              for (var gc = 0; gc < t.blockCols; gc++) grow.push(res.values[gi++]);
              grid.push(grow);
            }
            t.blockRange.Value2 = grid;
            t.blockRange.NumberFormat = fmt;
            /* 校验整块写是否生效（个别桥接层对二维数组赋值会静默失败） */
            var check = t.blockRange.Cells.Item(1, 1).Value2;
            blockDone = Number(check) === Number(res.values[0]);
          } catch (eB) { blockDone = false; }
        }
        if (blockDone) {
          endBatch(batchEt);
          finishEt(t.count, 0, '');
        } else {
          /* 整块写不可用或含合并：逐格填，分片 + 关刷新/手动计算 */
          var cellsEt = t.cells;
          if (!cellsEt) {
            cellsEt = [];
            for (var r2 = 1; r2 <= t.blockRows; r2++) {
              for (var c2 = 1; c2 <= t.blockCols; c2++) cellsEt.push(t.blockRange.Cells.Item(r2, c2));
            }
          }
          var ok = 0, failN = 0, firstErr = '';
          eachChunked(cellsEt, function (cell, i) {
            try { cell.Value2 = res.values[i]; cell.NumberFormat = fmt; ok++; }
            catch (e) { failN++; if (!firstErr) firstErr = e.message || String(e); }
          }, function () {
            endBatch(batchEt);
            finishEt(ok, failN, firstErr);
          }, function (doneN, totalN) {
            if (doneN < totalN) setStatus('status', '正在填充… ' + doneN + ' / ' + totalN + ' 格');
          });
        }
      } else {
        var a = app();
        if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档');
        var wt2 = wpsTableTargets();
        if (wt2) {
          /* 表格多格选区：以选区格数为准，逐格填入，忽略分隔方式 */
          var cfgT = readCfg(wt2.cells.length);
          var resT = (lastResult && lastCfgKey === cfgKey(cfgT)) ? lastResult : window.WpsRandom.generate(cfgT);
          setBusy(['btnInsert', 'btnPreview'], true);
          var batchW = beginBatch({ undo: '随机数逐格填充' });
          var okT = 0, failT = 0, firstErrT = '';
          /* 从最后一格往前写：前面格子的写入不会挪动后面格子的位置，
             避免多行选区时数值挤进同一行（v1.7.0 修复） */
          var orderT = wt2.cells.map(function (tg, i) { return { tg: tg, i: i }; }).reverse();
          eachChunked(orderT, function (item) {
            try { setCellText(a.ActiveDocument, item.tg.cell, resT.texts[item.i], item.tg); okT++; }
            catch (eC) { failT++; if (!firstErrT) firstErrT = eC.message || String(eC); }
          }, function () {
            var undoStarted = batchW.undo;
            endBatch(batchW);
            lastResult = null;
            setBusy(['btnInsert', 'btnPreview'], false);
            setStatus('status', '已逐格填充 ' + okT + ' 格' +
              (failT ? '，失败 ' + failT + ' 格（' + firstErrT + '，文档可能被保护）' : '') +
              (wt2.cells.length !== parseInt($('count').value, 10)
                ? '。选区共 ' + wt2.cells.length + ' 格，本次按选区格数生成。' : '。') +
              (undoStarted ? '整批可用 Ctrl+Z 一步撤销。' : '可用 Ctrl+Z 撤销。'), failT > 0);
          }, function (doneN, totalN) {
            if (doneN < totalN) setStatus('status', '正在逐格填充… ' + doneN + ' / ' + totalN + ' 格');
          });
        } else {
          var cfg2 = readCfg();
          var res2 = (lastResult && lastCfgKey === cfgKey(cfg2)) ? lastResult : window.WpsRandom.generate(cfg2);
          var sep = $('separator').value;
          if (sep === '\\n' || sep.charCodeAt(0) === 10) sep = '\n';
          var text = res2.texts.join(sep);
          var sel = a.Selection;
          if (!sel) throw new Error('请先把光标放到文档中');
          sel.Range.Text = text;
          try { sel.Collapse(enumVal('wdCollapseEnd', 0)); } catch (e2) {}
          lastResult = null;
          setStatus('status', '已插入 ' + res2.texts.length + ' 个随机数。');
        }
      }
    } catch (e) {
      setBusy(['btnInsert', 'btnPreview'], false);
      setStatus('status', e.message || String(e), true);
    }
  }
  $('btnPreview').onclick = preview;
  $('btnInsert').onclick = insertRandom;
  $('useStep').onchange = function () { $('step').disabled = !$('useStep').checked; saveSettings(); };
  var saveTimer = null;
  function saveSettingsDebounced() {
    if (saveTimer) clearTimeout(saveTimer);
    saveTimer = setTimeout(function () { saveTimer = null; saveSettings(); }, 300);
  }
  ['min', 'max', 'decimals', 'count', 'step', 'allowRepeat', 'separator', 'photoW', 'photoH'].forEach(function (id) {
    $(id).addEventListener('change', saveSettingsDebounced);
    $(id).addEventListener('input', saveSettingsDebounced);
  });


  /* ---------- 加前缀（v1.7.0）：选中几行，每隔 N 行在行首加指定前缀 ---------- */
  var PREFIX_KEY = 'WpsWorkTools_prefix_v1';
  function prefixLoad() {
    try {
      var raw = storageGet(PREFIX_KEY);
      if (!raw) return;
      var v = JSON.parse(raw);
      if (v.text !== undefined) $('prefixText').value = v.text;
      if (v.interval !== undefined) $('prefixInterval').value = v.interval;
    } catch (e) {}
  }
  function prefixSave() {
    storageSet(PREFIX_KEY, JSON.stringify({ text: $('prefixText').value, interval: $('prefixInterval').value }));
  }
  function prefixCfg() {
    var text = String($('prefixText').value || '');
    if (!text.replace(/\s/g, '')) throw new Error('请先填写前缀名称，例如“检测-”或“项目：”。');
    var interval = parseInt($('prefixInterval').value, 10);
    if (!(interval >= 1 && interval <= 1000)) throw new Error('“每隔几行”请填 1 到 1000 的整数（1 表示每行都加）。');
    return { text: text, interval: interval };
  }
  function applyPrefix() {
    try {
      var cfg = prefixCfg();
      prefixSave();
      var added = 0, skipped = 0, rows = 0;
      if (HOST === 'et') {
        var t = etAreas();
        var area = t.areas[0];
        var sheet = null;
        try { sheet = area.Worksheet; } catch (e0) {}
        if (!sheet) sheet = t.app.ActiveSheet;
        var firstRow = area.Row, firstCol = area.Column, rowCount = area.Rows.Count;
        rows = rowCount;
        var batchEt = beginBatch({ manualCalc: true });
        try {
          for (var i = 0; i < rowCount; i += cfg.interval) {
            var cell = sheet.Cells.Item(firstRow + i, firstCol);
            var cur = cell.Value2;
            var curText = cur === null || cur === undefined ? '' : String(cur);
            if (curText.indexOf(cfg.text) === 0) { skipped++; continue; }
            cell.Value2 = cfg.text + curText;
            added++;
          }
        } finally { endBatch(batchEt); }
      } else {
        var a = app();
        if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档');
        var sel = a.Selection;
        if (!sel) throw new Error('请先选中要加前缀的行');
        var targets = []; /* [{start}] 行首插入点 */
        var wt = null;
        try { wt = wpsTableTargets(true); } catch (e1) { wt = null; }
        if (wt) {
          /* 表格：按行分组，每行取第一个选中单元格 */
          var byRow = {}, rowOrder = [];
          wt.cells.forEach(function (tg, idx) {
            var key = tg.rowIndex !== null && tg.rowIndex !== undefined ? 'r' + tg.rowIndex : 'i' + idx;
            if (!byRow[key]) { byRow[key] = tg; rowOrder.push(key); }
          });
          rows = rowOrder.length;
          for (var ri = 0; ri < rowOrder.length; ri += cfg.interval) targets.push(byRow[rowOrder[ri]]);
          var batchW = beginBatch({ undo: '批量加前缀' });
          try {
            /* 从后往前插入，前面的插入不挪动后面的位置 */
            for (var ti = targets.length - 1; ti >= 0; ti--) {
              var cellRange = targets[ti].cell.Range;
              var cellText = String(cellRange.Text || '');
              if (cellText.indexOf(cfg.text) === 0) { skipped++; continue; }
              a.ActiveDocument.Range(cellRange.Start, cellRange.Start).Text = cfg.text;
              added++;
            }
          } finally { endBatch(batchW); }
        } else {
          /* 普通段落：选中的每一段算一行；没选中时处理光标所在段 */
          var paras = [];
          try {
            var pc = sel.Paragraphs.Count;
            for (var pi = 1; pi <= pc; pi++) paras.push(sel.Paragraphs.Item(pi));
          } catch (e2) { paras = []; }
          if (!paras.length) throw new Error('没有读到选中的行：请先选中几行文字，或点进文档表格选中几行。');
          rows = paras.length;
          var batchP = beginBatch({ undo: '批量加前缀' });
          try {
            for (var pj = paras.length - 1; pj >= 0; pj -= 1) {
              if (pj % cfg.interval !== 0) continue;
              var pr = paras[pj].Range;
              var pText = String(pr.Text || '');
              if (pText.indexOf(cfg.text) === 0) { skipped++; continue; }
              a.ActiveDocument.Range(pr.Start, pr.Start).Text = cfg.text;
              added++;
            }
          } finally { endBatch(batchP); }
        }
      }
      setStatus('prefixStatus', '选中共 ' + rows + ' 行，每隔 ' + cfg.interval + ' 行加一次：已添加前缀“' + cfg.text + '”共 ' + added + ' 行' +
        (skipped ? '，已有该前缀跳过 ' + skipped + ' 行' : '') + '。可用 Ctrl+Z 撤销。');
    } catch (e) {
      setStatus('prefixStatus', e.message || String(e), true);
    }
  }
  $('btnPrefixApply').onclick = applyPrefix;
  prefixLoad();

  /* ---------- 照片统一尺寸 ---------- */
  var scan = null; /* {docKey, fingerprint, items:[...], thumbDir, thumbSettled} */
  var thumbCache = null; /* {docKey, fingerprint, dir, map:key->path} 同文档指纹未变复用 */
  var thumbObserver = null, thumbQueue = [], thumbQueued = {}, thumbProcessing = false;
  var THUMB_FIRST = 12; /* 首屏优先生成的张数 */
  function photoKey(it) { return it.kind + ':' + it.index + ':' + it.start; }
  function cm(pt) { return (pt / PT_PER_CM).toFixed(2); }
  function isInTable(range) {
    try { return !!range.Information(enumVal('wdWithInTable', 12)); } catch (e) {}
    try { return range.Tables && range.Tables.Count > 0; } catch (e2) { return false; }
  }
  function storyOf(range) {
    try { return range.StoryType; } catch (e) { return enumVal('wdMainTextStory', 1); }
  }
  function flattenShapes(shapes, out, prefix) {
    var n = 0;
    try { n = shapes.Count; } catch (e) { return; }
    for (var i = 1; i <= n; i++) {
      var sh;
      try { sh = shapes.Item(i); } catch (e2) { continue; }
      var path = prefix ? prefix + '.' + i : String(i);
      var type = null;
      try { type = sh.Type; } catch (e3) {}
      if (type === enumVal('msoGroup', 6)) {
        try { flattenShapes(sh.GroupItems, out, path); } catch (e4) {}
      } else {
        out.push({ shape: sh, path: path, type: type });
      }
    }
  }
  function collectPhotos(doc) {
    var items = [];
    var mainStory = enumVal('wdMainTextStory', 1), frameStory = enumVal('wdTextFrameStory', 5);
    var inline = doc.InlineShapes, ic = 0;
    try { ic = inline.Count; } catch (e) {}
    for (var i = 1; i <= ic; i++) {
      var s;
      try { s = inline.Item(i); } catch (e2) { continue; }
      var t;
      try { t = s.Type; } catch (e3) { continue; }
      if (t !== enumVal('wdInlineShapePicture', 3) && t !== enumVal('wdInlineShapeLinkedPicture', 4)) continue;
      var range = null, story = mainStory, start = -1;
      try { range = s.Range; story = storyOf(range); start = range.Start; } catch (e4) {}
      if (story !== mainStory && story !== frameStory) continue; /* 排除页眉页脚等 */
      items.push({
        kind: 'inline', index: i, obj: s, start: start,
        wPt: s.Width, hPt: s.Height,
        inTable: range ? isInTable(range) : false,
        floating: false, inFrame: story === frameStory, checked: false, thumb: null
      });
    }
    var flat = [];
    try { flattenShapes(doc.Shapes, flat, ''); } catch (e5) {}
    flat.forEach(function (f) {
      if (f.type !== enumVal('msoPicture', 13) && f.type !== enumVal('msoLinkedPicture', 11)) return;
      var anchor = null, story2 = mainStory, start2 = -1;
      try { anchor = f.shape.Anchor; story2 = storyOf(anchor); start2 = anchor.Start; } catch (e6) {}
      if (story2 !== mainStory && story2 !== frameStory) return; /* 排除页眉页脚浮动图 */
      items.push({
        kind: 'shape', index: f.path, obj: f.shape, start: start2,
        wPt: f.shape.Width, hPt: f.shape.Height,
        inTable: anchor ? isInTable(anchor) : false,
        floating: true, inFrame: story2 === frameStory, checked: false, thumb: null
      });
    });
    items.sort(function (x, y) { return (x.start - y.start) || (x.kind < y.kind ? -1 : 1); });
    return items;
  }
  function fingerprint(doc, items) {
    var end = -1;
    try { end = doc.Content.End; } catch (e) {}
    var sig = items.map(function (it) {
      return it.kind + ':' + it.index + ':' + it.start + ':' + Math.round(it.wPt * 10) + 'x' + Math.round(it.hPt * 10);
    }).join('|');
    return end + '#' + items.length + '#' + sig;
  }
  function docKey(doc) {
    try { return doc.FullName || doc.Name || ''; } catch (e) { return ''; }
  }
  function makeThumbDir() {
    var base = '';
    try { base = window.Application.Env.GetTempPath(); } catch (e) {}
    if (!base) return null;
    if (!/[\\\/]$/.test(base)) base += '\\';
    var dir = base + 'WpsWorkTools_thumbs_' + Date.now() + '_' + Math.floor(Math.random() * 1e6);
    try { window.Application.FileSystem.Mkdir(dir); } catch (e2) { return null; }
    return dir;
  }
  function cleanupDir(dir) {
    if (!dir) return;
    try { window.Application.FileSystem.Remove(dir); } catch (e) {}
  }
  function fileUrl(path) {
    return encodeURI('file:///' + String(path).replace(/\\/g, '/'));
  }

  /* 列表一次 innerHTML 建好（旧版逐张 appendChild 触发多次重排），
     缩略图先占位、生成好再逐张填入，img 懒加载/异步解码。 */
  function renderPhotos() {
    var list = $('photoList');
    if (!scan) { list.innerHTML = ''; return; }
    var html = '';
    scan.items.forEach(function (it, idx) {
      var tags = (it.inTable ? '<span class="tag">表格内</span>' : '') +
                 (it.floating ? '<span class="tag">浮动</span>' : '') +
                 (it.inFrame ? '<span class="tag">文本框内</span>' : '');
      html += '<div class="photo" data-idx="' + idx + '">' +
        '<img alt="照片' + (idx + 1) + '" loading="lazy" decoding="async" style="display:none">' +
        '<div class="noimg">' + (it.thumbFailed ? '无缩略图' : '缩略图待生成<br>滚动到此处自动加载') + '<br>点此定位</div>' +
        '<div class="meta"><label><input type="checkbox"' + (it.checked ? ' checked' : '') + '> 第 ' + (idx + 1) + ' 张</label>' + tags +
        '<br>当前 ' + cm(it.wPt) + ' × ' + cm(it.hPt) + ' cm</div></div>';
    });
    list.innerHTML = html;
    var cards = list.querySelectorAll ? list.querySelectorAll('.photo') : [];
    for (var i = 0; i < cards.length; i++) {
      (function (card, idx) {
        var it = scan.items[idx];
        var cb = card.querySelector('input[type=checkbox]');
        if (cb) cb.onchange = function () { it.checked = cb.checked; updatePhotoStatus(); };
        var img = card.querySelector('img');
        var noimg = card.querySelector('.noimg');
        if (img) {
          img.onclick = function () { locate(it, idx); };
          img.onerror = function () { img.style.display = 'none'; if (noimg) { noimg.style.display = ''; noimg.innerHTML = '无缩略图<br>点此定位'; } };
        }
        if (noimg) noimg.onclick = function () { locate(it, idx); };
        if (it.thumb) showThumb(card, it);
      })(cards[i], i);
    }
    updatePhotoStatus();
  }
  function showThumb(card, it) {
    var img = card.querySelector('img'), noimg = card.querySelector('.noimg');
    if (!img) return;
    img.src = fileUrl(it.thumb);
    img.style.display = '';
    if (noimg) noimg.style.display = 'none';
  }
  function thumbNote() {
    if (!scan || !scan.items.length || !scan.thumbDir) return '';
    var total = scan.items.length, done = scan.thumbSettled || 0;
    if (done >= total) return '缩略图已全部生成。';
    return '缩略图已生成 ' + done + ' / ' + total + '，其余滚动列表到附近自动加载；勾选和应用不受影响。';
  }
  function updatePhotoStatus(extra) {
    if (!scan) { setStatus('photoStatus', extra || '尚未扫描。'); return; }
    var checked = scan.items.filter(function (i) { return i.checked; }).length;
    setStatus('photoStatus', '共扫描到 ' + scan.items.length + ' 张照片，已勾选 ' + checked + ' 张。' + thumbNote() + (extra || ''));
  }
  function locate(it, idx) {
    try {
      it.obj.Select();
      setStatus('photoStatus', '已定位到第 ' + (idx + 1) + ' 张照片。');
    } catch (e) {
      setStatus('photoStatus', '定位第 ' + (idx + 1) + ' 张失败，文档可能已改动，请重新扫描。', true);
    }
  }

  var scanToken = 0;
  function thumbCards() {
    var list = $('photoList');
    return list.querySelectorAll ? list.querySelectorAll('.photo') : [];
  }
  function generateThumb(it, idx) {
    var key = photoKey(it);
    if (thumbCache && thumbCache.map[key]) { it.thumb = thumbCache.map[key]; return true; }
    if (typeof it.obj.SaveAsPicture !== 'function') return false;
    var base = scan.thumbDir + '\\thumb_' + key.replace(/[^A-Za-z0-9]+/g, '_');
    /* JPG 文件小、解码快；个别图片 JPG 导出失败时回退 PNG，再失败占位 */
    try { it.obj.SaveAsPicture(base + '.jpg'); it.thumb = base + '.jpg'; }
    catch (e) {
      try { it.obj.SaveAsPicture(base + '.png'); it.thumb = base + '.png'; }
      catch (e2) { it.thumb = null; return false; }
    }
    if (thumbCache) thumbCache.map[key] = it.thumb;
    return true;
  }
  function processThumbQueue(token) {
    if (thumbProcessing) return;
    thumbProcessing = true;
    function step() {
      if (token !== scanToken) { thumbQueue = []; thumbQueued = {}; thumbProcessing = false; return; }
      var t0 = Date.now(), cards = thumbCards();
      while (thumbQueue.length) {
        var idx = thumbQueue.shift();
        delete thumbQueued[idx];
        var it = scan && scan.items[idx];
        if (!it || it.thumb || it.thumbFailed) continue;
        if (generateThumb(it, idx)) { if (cards[idx]) showThumb(cards[idx], it); }
        else {
          it.thumbFailed = true;
          if (cards[idx]) {
            var noimg = cards[idx].querySelector('.noimg');
            if (noimg) noimg.innerHTML = '无缩略图<br>点此定位';
          }
        }
        scan.thumbSettled = (scan.thumbSettled || 0) + 1;
        if (Date.now() - t0 >= 40) break; /* 单片约40ms让出，面板不冻结 */
      }
      updatePhotoStatus();
      if (thumbQueue.length) setTimeout(step, 0);
      else thumbProcessing = false;
    }
    step();
  }
  function enqueueThumb(idx, token) {
    if (!scan || !scan.items[idx] || scan.items[idx].thumb || scan.items[idx].thumbFailed) return;
    if (thumbQueued[idx]) return;
    thumbQueued[idx] = true;
    thumbQueue.push(idx);
    processThumbQueue(token);
  }
  /* 可见优先：首屏前12张立即排队，其余卡片接近可见（提前600px）才生成；
     无 IntersectionObserver 时回退全部排队分片生成。 */
  function setupThumbLazy(token) {
    if (thumbObserver) { try { thumbObserver.disconnect(); } catch (e) {} thumbObserver = null; }
    if (!scan || !scan.thumbDir) return;
    var cards = thumbCards();
    var IO = (typeof IntersectionObserver !== 'undefined') ? IntersectionObserver :
      (window.IntersectionObserver || null);
    if (IO && cards.length) {
      thumbObserver = new IO(function (entries) {
        entries.forEach(function (en) {
          if (!en.isIntersecting && !(en.intersectionRatio > 0)) return;
          var idx = parseInt(en.target.getAttribute ? en.target.getAttribute('data-idx') : en.target.dataset.idx, 10);
          if (!isNaN(idx)) enqueueThumb(idx, token);
          try { thumbObserver.unobserve(en.target); } catch (e) {}
        });
      }, { root: null, rootMargin: '600px 0px' });
      for (var i = THUMB_FIRST; i < cards.length; i++) {
        if (!scan.items[i].thumb && !scan.items[i].thumbFailed) thumbObserver.observe(cards[i]);
      }
    } else {
      for (var j = THUMB_FIRST; j < scan.items.length; j++) enqueueThumb(j, token);
    }
    for (var k = 0; k < Math.min(THUMB_FIRST, scan.items.length); k++) enqueueThumb(k, token);
  }
  function scanPhotos() {
    saveSettings();
    try {
      var a = app();
      if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档');
      var doc = a.ActiveDocument;
      var items = collectPhotos(doc);
      var key = docKey(doc), fp = fingerprint(doc, items);
      var reuse = !!(thumbCache && thumbCache.docKey === key && thumbCache.fingerprint === fp && thumbCache.dir);
      var dir;
      if (reuse) {
        dir = thumbCache.dir;
      } else {
        if (thumbCache && thumbCache.dir) {
          var oldDir = thumbCache.dir;
          setTimeout(function () { cleanupDir(oldDir); }, 500);
        }
        dir = makeThumbDir();
        thumbCache = { docKey: key, fingerprint: fp, dir: dir, map: {} };
      }
      var settled = 0;
      items.forEach(function (it) {
        var cached = thumbCache.map[photoKey(it)];
        if (cached) { it.thumb = cached; settled++; }
      });
      scan = { docKey: key, fingerprint: fp, items: items, thumbDir: dir, thumbSettled: settled };
      var token = ++scanToken;
      thumbQueue = []; thumbQueued = {}; thumbProcessing = false;
      renderPhotos(); /* 先出列表框架，缩略图可见优先懒生成 */
      if (!items.length) {
        setStatus('photoStatus', '正文中没有扫描到照片（页眉页脚图片不计）。');
        return;
      }
      if (!dir) { updatePhotoStatus('（缩略图目录创建失败，可点占位框定位照片。）'); return; }
      setupThumbLazy(token);
      updatePhotoStatus();
    } catch (e) {
      setStatus('photoStatus', e.message || String(e), true);
    }
  }

  function applyPhotos() {
    saveSettings();
    try {
      if (!scan) throw new Error('请先扫描文档照片');
      var w = parseFloat($('photoW').value), h = parseFloat($('photoH').value);
      if (!(w > 0 && w <= 100) || !(h > 0 && h <= 100)) throw new Error('目标宽高必须是 0 到 100 cm 之间的数字');
      var chosen = scan.items.filter(function (i) { return i.checked; });
      if (!chosen.length) throw new Error('请先勾选要统一尺寸的照片');
      var a = app();
      if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档');
      var doc = a.ActiveDocument;
      if (docKey(doc) !== scan.docKey) throw new Error('当前文档与扫描时不是同一文档，请重新扫描');
      var nowItems = collectPhotos(doc);
      if (fingerprint(doc, nowItems) !== scan.fingerprint) {
        throw new Error('扫描后文档已改动，为避免改错照片，请重新扫描后再应用');
      }
      /* 用重新枚举的对象应用，避免旧引用失效 */
      var byKey = {};
      nowItems.forEach(function (it) { byKey[it.kind + ':' + it.index + ':' + it.start] = it; });
      setBusy(['btnApply', 'btnScan'], true);
      var batch = beginBatch({ undo: '照片统一尺寸' });
      var ok = 0, failN = 0, firstErr = '';
      eachChunked(chosen, function (it) {
        var cur = byKey[it.kind + ':' + it.index + ':' + it.start];
        try {
          if (!cur) throw new Error('找不到该照片');
          try { cur.obj.LockAspectRatio = enumVal('msoFalse', 0); } catch (e2) {}
          cur.obj.Width = w * PT_PER_CM;
          cur.obj.Height = h * PT_PER_CM;
          var newW = cur.obj.Width, newH = cur.obj.Height;
          if (Math.abs(newW / PT_PER_CM - w) > 0.05 || Math.abs(newH / PT_PER_CM - h) > 0.05) {
            throw new Error('尺寸未生效（可能图片被锁定）');
          }
          it.wPt = newW; it.hPt = newH; it.obj = cur.obj;
          ok++;
        } catch (e3) { failN++; if (!firstErr) firstErr = e3.message || String(e3); }
      }, function () {
        var undoStarted = batch.undo;
        endBatch(batch);
        /* 用已更新的 scan.items 重算指纹（旧版再整文档枚举一遍），允许连续应用 */
        scan.fingerprint = fingerprint(doc, scan.items);
        if (thumbCache && thumbCache.docKey === scan.docKey) thumbCache.fingerprint = scan.fingerprint;
        renderPhotos();
        setupThumbLazy(scanToken); /* 未生成的缩略图继续按可见优先加载，内容不变可复用缓存 */
        setBusy(['btnApply', 'btnScan'], false);
        setStatus('photoStatus', '已把 ' + ok + ' 张照片统一为 ' + w + ' × ' + h + ' cm' +
          (failN ? '，失败 ' + failN + ' 张（' + firstErr + '）' : '') +
          (undoStarted ? '。整批可用 Ctrl+Z 一步撤销。' : '。可用 Ctrl+Z 撤销。'), failN > 0);
      }, function (doneN, totalN) {
        if (doneN < totalN) setStatus('photoStatus', '正在统一照片尺寸… ' + doneN + ' / ' + totalN + ' 张');
      });
    } catch (e) {
      setBusy(['btnApply', 'btnScan'], false);
      setStatus('photoStatus', e.message || String(e), true);
    }
  }
  $('btnScan').onclick = scanPhotos;
  $('btnApply').onclick = applyPhotos;
  /* 全选/反选/清空只改勾选状态与 DOM 复选框，不重建整个列表 */
  function setAllChecked(mode) {
    if (!scan) return;
    scan.items.forEach(function (i) { i.checked = mode === 'all' ? true : mode === 'clear' ? false : !i.checked; });
    var boxes = $('photoList').querySelectorAll ? $('photoList').querySelectorAll('input[type=checkbox]') : [];
    for (var i = 0; i < boxes.length && i < scan.items.length; i++) boxes[i].checked = !!scan.items[i].checked;
    updatePhotoStatus();
  }
  $('btnAll').onclick = function () { setAllChecked('all'); };
  $('btnInvert').onclick = function () { setAllChecked('invert'); };
  $('btnClear').onclick = function () { setAllChecked('clear'); };

  /* ---------- 标红替换（仅 WPS 文字） ----------
     只认纯红（Font.Color = 255）；扫描主文档流（正文 + 文档表格，
     doc.Paragraphs 不含页眉页脚/文本框/脚注）。
     v1.3.1 起优先 Range.Find 格式化查找（只找纯红段），Find 不可用时
     回退逐段落/逐字扫描并分片异步，大文档不再卡面板。 */
  var redState = null; /* {docKey, docEnd, classes, inputs:[inputEl]} */
  function fontFmt(font) {
    var fmt = {};
    try { if (font.Name) fmt.name = font.Name; } catch (e) {}
    try { if (font.Size > 0 && font.Size < 1000) fmt.size = font.Size; } catch (e2) {}
    try { if (font.Bold === true || font.Bold === -1 || font.Bold === 1) fmt.bold = true; else if (font.Bold === false || font.Bold === 0) fmt.bold = false; } catch (e3) {}
    try { if (font.Italic === true || font.Italic === -1 || font.Italic === 1) fmt.italic = true; else if (font.Italic === false || font.Italic === 0) fmt.italic = false; } catch (e4) {}
    try { if (typeof font.Underline === 'number' && font.Underline !== window.WpsRed.UNDEFINED_COLOR) fmt.underline = font.Underline; } catch (e5) {}
    return fmt;
  }
  /* 快速扫描：Range.Find 格式化查找（只按纯红颜色找），命中多少段就多少次
     Execute，不再逐段落/逐字跨 JSAPI 读 Font.Color。正文 Range 含文档表格，
     不含页眉页脚/文本框，与旧版扫描范围一致。cb(runs) 成功；cb(null) 表示
     Find 不可用或中途出错，调用方回退逐段扫描。返回 false 表示根本没启动。 */
  function collectRedRunsFind(doc, progress, cb) {
    var docEnd = -1;
    try { docEnd = doc.Content.End; } catch (e) {}
    if (!(docEnd > 0) || typeof doc.Range !== 'function') return false;
    var range;
    try { range = doc.Range(0, docEnd); } catch (e2) { return false; }
    if (!range || !range.Find || typeof range.Find.Execute !== 'function') return false;
    var find = range.Find;
    try {
      if (typeof find.ClearFormatting === 'function') find.ClearFormatting();
      find.Text = '';
      find.Format = true;
      find.Forward = true;
      find.Wrap = 0; /* wdFindStop：到文末停，不绕回 */
      try { find.MatchWildcards = false; } catch (e3) {}
      try { find.MatchCase = false; } catch (e4) {}
      try { find.MatchWholeWord = false; } catch (e5) {}
      try { find.MatchSoundsLike = false; } catch (e6) {}
      try { find.MatchAllWordForms = false; } catch (e7) {}
      find.Font.Color = window.WpsRed.RED_COLOR;
    } catch (e8) { return false; }
    var runs = [], guard = 0, maxGuard = docEnd + 16;
    function step() {
      var t0 = Date.now();
      try {
        while (true) {
          if (++guard > maxGuard) { cb(null); return; } /* 异常死循环则回退 */
          if (!find.Execute()) { cb(runs); return; }
          var s = range.Start, e = range.End, txt = '';
          try { txt = range.Text || ''; } catch (e9) {}
          if (e > s && txt) {
            runs.push({ text: txt, start: s, red: true, fmt: null }); /* 字体格式替换时才按需读，扫描不逐段读 */
          }
          if (e >= docEnd) { cb(runs); return; }
          /* 推进到命中段之后继续找；空命中至少前进 1，避免原地打转 */
          var next = e > s ? e : s + 1;
          try { range.Collapse(0); } catch (e10) {} /* wdCollapseEnd */
          range.Start = next;
          range.End = docEnd;
          if (guard % 16 === 0 && Date.now() - t0 >= 40) {
            if (progress) progress(runs.length);
            setTimeout(step, 0);
            return;
          }
        }
      } catch (err) { cb(null); }
    }
    step();
    return true;
  }

  /* 兜底扫描（Find 不可用时）：逐段落判定，整段纯红/非红直接处理，
     颜色混合的段落再逐字钻取；按时间片分片，面板不冻结。 */
  function collectRedRunsFallback(doc, progress, cb) {
    var runs = [];
    var paras = doc.Paragraphs, pn = 0;
    try { pn = paras.Count; } catch (e) {}
    var indices = [];
    for (var i = 1; i <= pn; i++) indices.push(i);
    eachChunked(indices, function (idx) {
      var para;
      try { para = paras.Item(idx); } catch (e2) { return; }
      var range;
      try { range = para.Range; } catch (e3) { return; }
      var text = '', color = null;
      try { text = range.Text || ''; } catch (e4) {}
      if (!text) return;
      try { color = range.Font.Color; } catch (e5) { color = null; }
      if (window.WpsRed.isPureRed(color) && range.End - range.Start === text.length) {
        runs.push({ text: text, start: range.Start, red: true, fmt: fontFmt(range.Font) });
        return;
      }
      if (color !== null && color !== undefined &&
          !window.WpsRed.isPureRed(color) && Number(color) !== window.WpsRed.UNDEFINED_COLOR) {
        return; /* 整段统一的非纯红色，跳过 */
      }
      var chars, cn = 0;
      try { chars = range.Characters; cn = chars.Count; } catch (e6) { return; }
      for (var j = 1; j <= cn; j++) {
        var ch;
        try { ch = chars.Item(j); } catch (e7) { continue; }
        var ctext = '', ccolor = null;
        try { ctext = ch.Text || ''; } catch (e8) {}
        if (!ctext) continue;
        try { ccolor = ch.Font.Color; } catch (e9) {}
        var red = window.WpsRed.isPureRed(ccolor);
        runs.push({ text: ctext, start: ch.Start, red: red, fmt: red ? fontFmt(ch.Font) : null });
      }
    }, function () { cb(runs); }, function (doneN, totalN) {
      if (progress && doneN < totalN) progress(doneN, totalN);
    });
  }

  function renderRed(keepInputs) {
    var list = $('redList');
    while (list.firstChild) list.removeChild(list.firstChild);
    redState.inputs = [];
    if (!redState.classes.length) {
      $('btnRedApply').disabled = true;
      return;
    }
    $('btnRedApply').disabled = false;
    var table = document.createElement('table');
    table.className = 'redTable';
    redState.classes.forEach(function (cls) {
      var tr1 = document.createElement('tr');
      var tdOrig = document.createElement('td');
      tdOrig.className = 'redOrig';
      tdOrig.textContent = cls.text;
      var tdCount = document.createElement('td');
      tdCount.className = 'redCount';
      tdCount.textContent = '共 ' + cls.occurrences.length + ' 处';
      tr1.appendChild(tdOrig);
      tr1.appendChild(tdCount);
      table.appendChild(tr1);
      var tr2 = document.createElement('tr');
      var tdInput = document.createElement('td');
      tdInput.colSpan = 2;
      var input = document.createElement('input');
      input.type = 'text';
      input.placeholder = '替换为…（留空跳过）';
      if (keepInputs && keepInputs[cls.text]) input.value = keepInputs[cls.text];
      tdInput.appendChild(input);
      tr2.appendChild(tdInput);
      table.appendChild(tr2);
      redState.inputs.push(input);
    });
    list.appendChild(table);
  }
  var redScanning = false;
  function scanRed(doneCb) {
    if (HOST === 'et') { if (doneCb) doneCb(); return; }
    if (redScanning) { if (doneCb) doneCb(); return; }
    try {
      var a = app();
      if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档');
      var doc = a.ActiveDocument;
      /* 重新扫描时保留已填的替换内容（按原文对应） */
      var keep = {};
      if (redState && redState.classes) {
        redState.classes.forEach(function (cls, idx) {
          var v = redState.inputs[idx] && redState.inputs[idx].value;
          if (v) keep[cls.text] = v;
        });
      }
      redScanning = true;
      setBusy(['btnRedScan', 'btnRedApply'], true);
      var finish = function (runs) {
        redScanning = false;
        setBusy(['btnRedScan'], false);
        var segments = window.WpsRed.segmentsFromRuns(runs);
        var classes = window.WpsRed.groupSegments(segments);
        var docEnd = -1;
        try { docEnd = doc.Content.End; } catch (e) {}
        redState = { docKey: docKey(doc), docEnd: docEnd, classes: classes, inputs: [] };
        renderRed(keep); /* 内部按有无类别启用/禁用确定按钮 */
        if (!classes.length) {
          setStatus('redStatus', '没有找到纯红色字体。深红、玫红等其他红色不算，页眉页脚和文本框里的也不扫描；确认文档里有纯红文字后点“扫描标红文字”重试。');
        } else {
          setStatus('redStatus', '共找到 ' + classes.length + ' 类、' + segments.length +
            ' 处纯红文字。填好每类下面的替换内容（留空跳过），点“确定替换”一键替换全部。');
        }
        if (doneCb) doneCb();
      };
      var progress = function () { setStatus('redStatus', '正在扫描标红文字…'); };
      var started = collectRedRunsFind(doc, progress, function (runs) {
        if (runs === null) {
          /* Find 中途失败：回退逐段扫描（分片） */
          collectRedRunsFallback(doc, progress, finish);
        } else {
          finish(runs);
        }
      });
      if (!started) collectRedRunsFallback(doc, progress, finish);
    } catch (e) {
      redScanning = false;
      setBusy(['btnRedScan'], false);
      if (redState && redState.classes && redState.classes.length) setBusy(['btnRedApply'], false);
      setStatus('redStatus', e.message || String(e), true);
      if (doneCb) doneCb();
    }
  }
  function applyRedFmt(range, fmt) {
    try { range.Font.Color = window.WpsRed.RED_COLOR; } catch (e) {}
    if (!fmt) return;
    try { if (fmt.name) range.Font.Name = fmt.name; } catch (e2) {}
    try { if (fmt.size) range.Font.Size = fmt.size; } catch (e3) {}
    try { if (fmt.bold !== undefined) range.Font.Bold = fmt.bold; } catch (e4) {}
    try { if (fmt.italic !== undefined) range.Font.Italic = fmt.italic; } catch (e5) {}
    try { if (fmt.underline !== undefined) range.Font.Underline = fmt.underline; } catch (e6) {}
  }
  function applyRed() {
    try {
      if (!redState || !redState.classes.length) throw new Error('请先扫描标红文字');
      var inputs = redState.inputs.map(function (el) { return el.value; });
      var plan = window.WpsRed.planReplacements(redState.classes, inputs);
      if (!plan.jobs.length) {
        throw new Error(plan.skippedSame && !plan.skippedEmpty
          ? '填的替换内容与原文相同，没有需要替换的。'
          : '还没有填写任何替换内容：在每类标红原文下面的输入框里填替换成什么，留空的类会跳过。');
      }
      var a = app();
      if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档');
      var doc = a.ActiveDocument;
      if (docKey(doc) !== redState.docKey) throw new Error('当前文档与扫描时不是同一文档，请重新扫描');
      var docEnd = -1;
      try { docEnd = doc.Content.End; } catch (e) {}
      if (docEnd !== redState.docEnd) throw new Error('扫描后文档已改动，为避免换错位置，请重新扫描后再替换（已填的替换内容会保留）');
      /* 替换前逐处复核原文：整篇正文只读一次，本地切片比对，
         替代逐处 doc.Range().Text 跨 JSAPI 读取；读不到整篇时逐处读。 */
      var fullText = null;
      try { fullText = doc.Content.Text; } catch (e0) {}
      if (typeof fullText !== 'string' || fullText.length < docEnd - 1) fullText = null;
      for (var k = 0; k < plan.jobs.length; k++) {
        var job = plan.jobs[k], now = null;
        if (fullText !== null) {
          now = fullText.slice(job.start, job.end);
          if (now !== job.text) { /* 整篇文本偏移可能因域等元素错位，逐处复核确认 */
            try { now = doc.Range(job.start, job.end).Text; } catch (e2) {}
          }
        } else { try { now = doc.Range(job.start, job.end).Text; } catch (e2) {} }
        if (now !== job.text) {
          throw new Error('文档内容与扫描结果对不上（“' + job.text + '”处已变化），请重新扫描后再替换（已填的替换内容会保留）');
        }
      }
      setBusy(['btnRedApply', 'btnRedScan'], true);
      var batch = beginBatch({ undo: '标红替换' });
      var ok = 0, failN = 0, firstErr = '';
      eachChunked(plan.jobs, function (job) { /* 已按从后往前排，偏移互不影响 */
        try {
          var fmt = job.fmt;
          if (!fmt) { try { fmt = fontFmt(doc.Range(job.start, Math.min(job.end, job.start + 1)).Font); } catch (eF) {} }
          var range = doc.Range(job.start, job.end);
          range.Text = job.replacement;
          applyRedFmt(doc.Range(job.start, job.start + job.replacement.length), fmt);
          ok++;
        } catch (e4) { failN++; if (!firstErr) firstErr = e4.message || String(e4); }
      }, function () {
        var undoStarted = batch.undo;
        endBatch(batch);
        setBusy(['btnRedScan'], false);
        var msg = '已替换 ' + plan.classCount + ' 类、' + ok + ' 处' +
          (plan.skippedEmpty ? '，留空跳过 ' + plan.skippedEmpty + ' 类' : '') +
          (failN ? '，失败 ' + failN + ' 处（' + firstErr + '，文档可能被保护）' : '') +
          '。新文字保持红色，' + (undoStarted ? '整批可用 Ctrl+Z 一步撤销。' : '可用 Ctrl+Z 撤销。');
        scanRed(function () { /* 刷新列表（替换后的红色新文字会作为新类列出） */
          setStatus('redStatus', msg + (redState && redState.classes.length
            ? '列表已重新扫描刷新：共 ' + redState.classes.length + ' 类纯红文字。' : ''), failN > 0);
        });
      }, function (doneN, totalN) {
        if (doneN < totalN) setStatus('redStatus', '正在替换… ' + doneN + ' / ' + totalN + ' 处');
      });
    } catch (e) {
      setStatus('redStatus', e.message || String(e), true);
    }
  }
  $('btnRedScan').onclick = scanRed;
  $('btnRedApply').onclick = applyRed;

  /* ---------- 计算表模式（仅 WPS 表格） ---------- */
  var calcState = { key: '', template: null, sheetRef: null, sheetName: null };
  function activeSheet() {
    var a = app();
    if (!a || !a.ActiveWorkbook) throw new Error('当前没有打开的工作簿');
    var sheet = null;
    try { sheet = a.ActiveSheet; } catch (e) {}
    if (!sheet) throw new Error('无法获取当前工作表');
    return sheet;
  }
  function cellValue(sheet, addrStr) {
    var r = sheet.Range(addrStr);
    var v = r.Value2;
    if (v === undefined || v === null) { try { v = r.Text; } catch (e) {} }
    return v;
  }
  function identifyCalc(sheet) {
    var name = '';
    try { name = sheet.Name; } catch (e) {}
    return window.WpsCalc.identify(name, function (a) { return cellValue(sheet, a); });
  }
  /* 未识别时清空并禁用黑框输入，避免残留上次/默认数值误导；
     识别成功后启用（碳化深度仅第三表显示并启用，其余清空禁用）。 */
  function setCalcInputs(t) {
    var ids = ['calcMin', 'calcMax', 'calcCarbon'];
    for (var i = 0; i < ids.length; i++) {
      var el = $(ids[i]);
      var on = !!t && (ids[i] !== 'calcCarbon' || !!t.black.carbon);
      if (!on) el.value = '';
      el.disabled = !on;
    }
    $('calcCarbonRow').style.display = t && t.black.carbon ? '' : 'none';
  }
  function refreshCalc(force) {
    if (HOST !== 'et') return null;
    try {
      var sheet = activeSheet();
      if (!force && calcState.template && calcState.sheetRef === sheet &&
          calcState.sheetName === sheet.Name) {
        return calcState.template; /* 同一张表已识别，切页签不重复读标签 */
      }
      var res = identifyCalc(sheet);
      var t = res.template;
      calcState.sheetRef = sheet;
      try { calcState.sheetName = sheet.Name; } catch (e0) { calcState.sheetName = null; }
      var key = '';
      try { key = (t ? t.id : 'none') + '|' + sheet.Name; } catch (e) { key = t ? t.id : 'none'; }
      calcState.template = t;
      if (!t) {
        $('calcTemplate').textContent = res.hint;
        setCalcInputs(null);
        $('btnCalcGen').disabled = true;
        $('btnCalcCopy').disabled = true;
        calcState.key = key;
        return null;
      }
      $('calcTemplate').textContent = '已识别：' + t.name + '（红框 ' + t.redDesc + '）';
      setCalcInputs(t);
      $('btnCalcGen').disabled = false;
      $('btnCalcCopy').disabled = false;
      if (force || calcState.key !== key) {
        /* 切换到新表/点重新识别时，黑框输入预填当前表里的现值 */
        $('calcMin').value = cellValue(sheet, t.black.min);
        $('calcMax').value = cellValue(sheet, t.black.max);
        if (t.black.carbon) $('calcCarbon').value = cellValue(sheet, t.black.carbon);
      }
      calcState.key = key;
      return t;
    } catch (e) {
      $('calcTemplate').textContent = e.message || String(e);
      calcState.template = null;
      setCalcInputs(null);
      $('btnCalcGen').disabled = true;
      $('btnCalcCopy').disabled = true;
      return null;
    }
  }
  function requireCalcTemplate() {
    var sheet = activeSheet();
    if (calcState.template && calcState.sheetRef === sheet && calcState.sheetName === sheet.Name) {
      return { sheet: sheet, template: calcState.template };
    }
    var res = identifyCalc(sheet);
    if (!res.template) {
      calcState.template = null; calcState.sheetRef = sheet;
      try { calcState.sheetName = sheet.Name; } catch (e) { calcState.sheetName = null; }
      $('calcTemplate').textContent = res.hint;
      setCalcInputs(null);
      $('btnCalcGen').disabled = true;
      $('btnCalcCopy').disabled = true;
      throw new Error(res.hint);
    }
    calcState.template = res.template; calcState.sheetRef = sheet;
    try { calcState.sheetName = sheet.Name; } catch (e2) { calcState.sheetName = null; }
    /* 同步面板识别状态；换了表则按旧行为预填黑框现值 */
    var t = res.template;
    var key = t.id + '|' + calcState.sheetName;
    $('calcTemplate').textContent = '已识别：' + t.name + '（红框 ' + t.redDesc + '）';
    setCalcInputs(t);
    $('btnCalcGen').disabled = false;
    $('btnCalcCopy').disabled = false;
    if (calcState.key !== key) {
      $('calcMin').value = cellValue(sheet, t.black.min);
      $('calcMax').value = cellValue(sheet, t.black.max);
      if (t.black.carbon) $('calcCarbon').value = cellValue(sheet, t.black.carbon);
      calcState.key = key;
    }
    return { sheet: sheet, template: t };
  }
  function writeBlock(sheet, item) {
    var b = item.block, grid = item.grid;
    var done = false;
    try {
      sheet.Range(b.addr).Value2 = grid;
      /* 校验批量写是否生效（个别桥接层对二维数组赋值会静默失败） */
      done = Number(cellValue(sheet, b.start)) === grid[0][0];
    } catch (e) { done = false; }
    if (!done) {
      for (var r = 0; r < b.rows; r++) {
        for (var c = 0; c < b.cols; c++) {
          sheet.Cells.Item(b.r1 + r, b.c1 + c).Value2 = grid[r][c];
        }
      }
    }
  }
  function recalculate(sheet) {
    var a = app(), done = false;
    try { if (a && typeof a.Calculate === 'function') { a.Calculate(); done = true; } } catch (e) {}
    if (!done) { try { if (sheet && typeof sheet.Calculate === 'function') { sheet.Calculate(); done = true; } } catch (e2) {} }
    if (!done) {
      try {
        var wb = a && a.ActiveWorkbook;
        if (wb && typeof wb.Calculate === 'function') { wb.Calculate(); done = true; }
      } catch (e3) {}
    }
    return done;
  }
  /* 红框整块一次读回（Range.Value2 二维数组）；桥接层不返回数组时逐格兜底 */
  function readRedRows(sheet, t) {
    var rows = t.redRows.map(function () { return null; });
    window.WpsCalc.redBlocks(t).forEach(function (b) {
      var v = null, okBlock = false;
      if (!b.single) {
        try { v = sheet.Range(b.addr).Value2; } catch (e) { v = null; }
        if (Array.isArray(v) && v.length >= b.rows) {
          okBlock = true;
          for (var r = 0; r < b.rows; r++) {
            var rowArr = Array.isArray(v[r]) ? v[r] : (b.rows === 1 ? v : null);
            if (!rowArr || rowArr.length < b.cols) { okBlock = false; break; }
            rows[b.rowStart + r] = rowArr.slice(0, b.cols);
          }
        }
      }
      if (!okBlock) {
        for (var r2 = 0; r2 < b.rows; r2++) {
          var src = t.redRows[b.rowStart + r2];
          rows[b.rowStart + r2] = src.map(function (a) { return cellValue(sheet, a); });
        }
      }
    });
    return rows;
  }
  function copyText(text, previewId) {
    /* 先走 textarea+execCommand（用户点击手势内最稳），再尝试异步剪贴板 API */
    try {
      var ta = previewId ? $(previewId) : null;
      var temp = null;
      if (!ta && document.createElement && document.body) {
        temp = document.createElement('textarea');
        temp.style.position = 'fixed';
        temp.style.opacity = '0';
        document.body.appendChild(temp);
        ta = temp;
      }
      if (ta) {
        ta.value = text;
        ta.focus();
        ta.select();
        try { ta.setSelectionRange(0, text.length); } catch (e) {}
        var copied = document.execCommand && document.execCommand('copy');
        if (temp && temp.parentNode) temp.parentNode.removeChild(temp);
        if (copied) return Promise.resolve(true);
      }
    } catch (e2) {}
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard && navigator.clipboard.writeText) {
        return navigator.clipboard.writeText(text).then(function () { return true; }, function () { return false; });
      }
    } catch (e3) {}
    return Promise.resolve(false);
  }
  function presentRed(sheet, t, prefix) {
    presentRedData(readRedRows(sheet, t), t, prefix);
  }
  function presentRedData(rows, t, prefix) {
    var out = window.WpsCalc.rowsToTSV(rows, t.decimals);
    $('calcPreview').value = out.tsv;
    var previewTsv = out.tsv;
    var dims = rows.length + ' 行 × ' + t.decimals.length + ' 列';
    if (out.bad.length) {
      var first = out.bad.slice(0, 5).map(function (b) {
        return '第' + b.row + '行第' + b.col + '列=' + (b.value === null || b.value === undefined || b.value === '' ? '（空）' : b.value);
      }).join('、');
      setStatus('calcStatus', prefix + '警告：红框有 ' + out.bad.length + ' 个空值/错误值（' + first +
        (out.bad.length > 5 ? ' 等' : '') + '），已停止复制，请不要粘贴这批数据；请检查计算表公式后重新生成。', true);
      return;
    }
    copyText(previewTsv, 'calcPreview').then(function (copied) {
      setStatus('calcStatus', prefix + (copied
        ? '红框数据 ' + dims + ' 已复制到剪贴板，去文档表格选中起始单元格粘贴即可逐格落位。'
        : '红框数据 ' + dims + ' 已生成在上方预览框，但自动复制被拦截：请点进预览框按 Ctrl+A、Ctrl+C 手动复制，再去文档表格粘贴。'));
    });
  }
  function parseCalcInput(id, label) {
    var raw = String($(id).value).trim();
    if (raw === '' || !isFinite(Number(raw))) throw new Error(label + '必须是数字，当前填的是“' + $(id).value + '”');
    return Number(raw);
  }
  function generateCalc() {
    setStatus('calcStatus', '');
    try {
      var ctx = requireCalcTemplate();
      var sheet = ctx.sheet, t = ctx.template;
      var min = parseCalcInput('calcMin', '实测最低');
      var max = parseCalcInput('calcMax', '实测最高');
      var carbon = null;
      if (t.black.carbon) {
        carbon = parseCalcInput('calcCarbon', '一键碳化深度');
        if (carbon < 0) throw new Error('一键碳化深度不能小于 0');
      }
      var total = window.WpsCalc.rawCellCount(t);
      var gen = window.WpsCalc.generateValues(min, max, total, null, t.structure);
      setBusy(['btnCalcGen', 'btnCalcCopy'], true);
      /* 关刷新 + 手动计算整批写入，恢复计算模式后只重算一次，
         红框整块读回也在关刷新期间完成，最后才恢复画面 */
      var batch = beginBatch({ manualCalc: true });
      var redRows = null, recalced = false;
      try {
        sheet.Range(t.black.min).Value2 = min;
        sheet.Range(t.black.max).Value2 = max;
        if (t.black.carbon) sheet.Range(t.black.carbon).Value2 = carbon;
        window.WpsCalc.splitBlocks(t, gen.values).forEach(function (item) { writeBlock(sheet, item); });
        restoreCalc(batch);
        recalced = recalculate(sheet);
        redRows = readRedRows(sheet, t);
      } finally {
        endBatch(batch);
        setBusy(['btnCalcGen', 'btnCalcCopy'], false);
      }
      presentRedData(redRows, t, t.name + '：已生成 ' + total + ' 个原始测点并冻结为固定数值，实际最低 ' +
        gen.actualMin + '、实际最高 ' + gen.actualMax + '。' +
        (recalced ? '' : '（未能触发自动重算，若红框数值不对请按 F9 后点“仅复制红框数据”。）'));
    } catch (e) {
      setStatus('calcStatus', e.message || String(e), true);
    }
  }
  function copyCalcOnly() {
    setStatus('calcStatus', '');
    try {
      var ctx = requireCalcTemplate();
      var batch2 = beginBatch({});
      var redRows2;
      try {
        recalculate(ctx.sheet);
        redRows2 = readRedRows(ctx.sheet, ctx.template);
      } finally { endBatch(batch2); }
      presentRedData(redRows2, ctx.template, ctx.template.name + '：');
    } catch (e) {
      setStatus('calcStatus', e.message || String(e), true);
    }
  }
  $('btnCalcGen').onclick = generateCalc;
  $('btnCalcCopy').onclick = copyCalcOnly;
  $('btnCalcRefresh').onclick = function () {
    var t = refreshCalc(true);
    setStatus('calcStatus', t ? '已重新识别：' + t.name + '，黑框输入已预填当前表里的现值。' : '', !t);
  };

  /* ---------- 文字侧边栏内嵌计算表（仅 WPS 文字） ----------
     上填数据（类型/黑框/组数），下生成数据预览表；
     按原三张 Excel 表公式在插件内生成，可填入文档表格指定行/列。 */
  var wcalcState = { type: 'rebound', mode: 'grid', result: null, inputs: {}, decimals: 1, inited: false };
  var WCALC_KEY = 'WpsWorkTools_wcalc_v1';
  function wcalcType() { return window.WpsCalc.EMBED_TYPES[wcalcState.type]; }
  function saveWcalcInputs() {
    wcalcState.inputs[wcalcState.type] = {
      min: $('wcalcMin').value, max: $('wcalcMax').value,
      groups: $('wcalcGroups').value, carbon: $('wcalcCarbon').value,
      grade: $('wcalcGrade').value, design: $('wcalcDesign').value, style: $('wcalcStyle').value
    };
    wcalcState.decimals = parseInt($('wcalcDecimals').value, 10) === 2 ? 2 : 1;
    try {
      storageSet(WCALC_KEY, JSON.stringify({
        type: wcalcState.type, decimals: wcalcState.decimals, inputs: wcalcState.inputs
      }));
    } catch (e) {}
  }
  function loadWcalcInputs() {
    try {
      var raw = storageGet(WCALC_KEY);
      if (!raw) return;
      var saved = JSON.parse(raw);
      if (saved && window.WpsCalc.EMBED_TYPES[saved.type]) wcalcState.type = saved.type;
      if (saved && (saved.decimals === 1 || saved.decimals === 2)) wcalcState.decimals = saved.decimals;
      if (saved && saved.inputs) wcalcState.inputs = saved.inputs;
    } catch (e) {}
  }
  function applyWcalcType() {
    var t = wcalcType();
    var saved = wcalcState.inputs[wcalcState.type] || {};
    $('wcalcMin').value = saved.min !== undefined ? saved.min : (t.defaultMin !== undefined ? t.defaultMin : '');
    $('wcalcMax').value = saved.max !== undefined ? saved.max : (t.defaultMax !== undefined ? t.defaultMax : '');
    $('wcalcGroups').value = saved.groups !== undefined ? saved.groups : t.defaultGroups;
    $('wcalcCarbon').value = saved.carbon !== undefined ? saved.carbon : (t.defaultCarbon !== undefined ? t.defaultCarbon : 3);
    $('wcalcGrade').value = saved.grade !== undefined ? saved.grade : (t.defaultGrade || 'Q355B');
    $('wcalcDesign').value = saved.design !== undefined ? saved.design : (t.defaultDesign !== undefined ? t.defaultDesign : 100);
    $('wcalcStyle').value = saved.style !== undefined ? saved.style : (t.defaultStyle || 'B');
    $('wcalcDecimals').value = String(wcalcState.decimals);
    $('wcalcBlackRow').style.display = t.kind === 'black' ? '' : 'none';
    $('wcalcGradeRow').style.display = t.hasGrade ? '' : 'none';
    $('wcalcCarbonField').style.display = t.hasCarbon ? '' : 'none';
    $('wcalcDesignField').style.display = t.hasDesign ? '' : 'none';
    $('wcalcStyleField').style.display = t.hasStyle ? '' : 'none';
    $('wcalcGroupsLabel').textContent = t.groupLabel;
    $('wcalcNote').textContent = t.note + (t.kind === 'black'
      ? '原始测点分层生成（测区内接近、测区间有差异），实际最低、最高保证正好等于黑框端点。' : '');
  }
  function initWordCalc() {
    if (wcalcState.inited) return;
    wcalcState.inited = true;
    loadWcalcInputs();
    $('wcalcType').value = wcalcState.type;
    applyWcalcType();
    setWcalcMode(wcalcState.mode);
    setStatus('wcalcStatus', '选好类型、填好参数，点“生成数据”，下方会出现生成的数据表和汇总。');
  }
  $('wcalcType').onchange = function () {
    saveWcalcInputs();
    wcalcState.type = $('wcalcType').value;
    wcalcState.result = null;
    $('wcalcPreviewWrap').innerHTML = '';
    $('wcalcSummary').textContent = '';
    $('wcalcSummaryBtns').style.display = 'none';
    applyWcalcType();
    saveWcalcInputs();
    setStatus('wcalcStatus', '已切换到' + wcalcType().name + '，点“生成数据”生成。');
  };
  $('wcalcDecimals').onchange = function () {
    saveWcalcInputs();
    setStatus('wcalcStatus', '最终结果保留 ' + wcalcState.decimals + ' 位小数，重新点“生成数据”后按新小数位显示、填入和复制。');
  };
  function parseWcalcInput(id, label) {
    var raw = String($(id).value).trim();
    if (raw === '' || !isFinite(Number(raw))) throw new Error(label + '必须是数字，当前填的是“' + $(id).value + '”');
    return Number(raw);
  }
  var WCALC_PREVIEW_MAX = 100;
  function renderWcalcPreview(result) {
    var wrap = $('wcalcPreviewWrap');
    while (wrap.firstChild) wrap.removeChild(wrap.firstChild);
    var table = document.createElement('table');
    table.className = 'dataTable';
    var thead = document.createElement('thead');
    var htr = document.createElement('tr');
    if (result.indexLabel) {
      var th0 = document.createElement('th'); th0.textContent = result.indexLabel; htr.appendChild(th0);
    }
    result.headers.forEach(function (h) {
      var th = document.createElement('th'); th.textContent = h; htr.appendChild(th);
    });
    thead.appendChild(htr);
    table.appendChild(thead);
    var tbody = document.createElement('tbody');
    var total = result.texts.length;
    var show = Math.min(total, WCALC_PREVIEW_MAX);
    for (var i = 0; i < show; i++) {
      var tr = document.createElement('tr');
      if (result.indexLabel) {
        var tdIdx = document.createElement('td');
        tdIdx.className = 'idx'; tdIdx.textContent = String(i + 1);
        tr.appendChild(tdIdx);
      }
      result.texts[i].forEach(function (v) {
        var td = document.createElement('td'); td.textContent = v; tr.appendChild(td);
      });
      tbody.appendChild(tr);
    }
    if (total > show) {
      var trNote = document.createElement('tr');
      if (result.indexLabel) {
        var tdDots = document.createElement('td');
        tdDots.className = 'idx'; tdDots.textContent = '…';
        trNote.appendChild(tdDots);
      }
      var tdNote = document.createElement('td');
      tdNote.colSpan = result.headers.length;
      tdNote.textContent = '共 ' + total + ' 行，仅预览前 ' + show + ' 行，填入 / 复制为全部数据';
      trNote.appendChild(tdNote);
      tbody.appendChild(trNote);
    }
    table.appendChild(tbody);
    wrap.appendChild(table);
  }
  function generateWordCalc() {
    setStatus('wcalcStatus', '');
    try {
      saveWcalcInputs();
      var t = wcalcType();
      var groups = parseInt($('wcalcGroups').value, 10);
      var options = {
        decimals: wcalcState.decimals,
        grade: $('wcalcGrade').value,
        design: t.hasDesign ? parseWcalcInput('wcalcDesign', '设计厚度') : undefined,
        style: $('wcalcStyle').value
      };
      var result;
      if (t.kind === 'black') {
        var min = parseWcalcInput('wcalcMin', '实测最低');
        var max = parseWcalcInput('wcalcMax', '实测最高');
        var carbon = t.hasCarbon ? parseWcalcInput('wcalcCarbon', '碳化深度') : null;
        result = window.WpsCalc.generateData(t.id, min, max, groups, carbon, null, options);
      } else {
        result = window.WpsCalc.generateData(t.id, null, null, groups, null, null, options);
      }
      wcalcState.result = result;
      renderWcalcPreview(result);
      $('wcalcSummary').textContent = result.summary
        ? result.summary.title + '\n' + result.summary.text : '';
      $('wcalcSummaryBtns').style.display = result.summary ? '' : 'none';
      var extra = t.kind === 'black'
        ? '（原始测点 ' + result.rawCount + ' 个分层生成，实际最低 ' + result.actualMin +
          '、实际最高 ' + result.actualMax + '）'
        : '（原始测点 ' + result.rawCount + ' 个）';
      setStatus('wcalcStatus', '已生成 ' + t.name + '数据 ' + result.texts.length + ' 行 × ' +
        result.headers.length + ' 列' + extra + '。' +
        (HOST === 'et'
          ? '点选表格要填的第一个单元格，选填入方式后点“填入选中单元格”；'
          : '点进文档表格要填的第一个格子，选填入方式后点“填入文档表格”；') +
        '不满意可重新生成。');
    } catch (e) {
      setStatus('wcalcStatus', e.message || String(e), true);
    }
  }
  $('btnWcalcGen').onclick = generateWordCalc;
  function setWcalcMode(mode) {
    wcalcState.mode = mode;
    $('wcalcModeGrid').className = mode === 'grid' ? 'on' : '';
    $('wcalcModeRow').className = mode === 'row' ? 'on' : '';
    $('wcalcModeCol').className = mode === 'col' ? 'on' : '';
    var where = HOST === 'et' ? '先点选表格目标区域的第一个单元格。' : '先点进文档表格要填的第一个格子。';
    $('wcalcFillHint').textContent = mode === 'row'
      ? '填入一行：生成数据按行展开成一排，从当前格向右逐格填。' + where
      : mode === 'col'
        ? '填入一列：生成数据按行展开成一列，从当前格向下逐格填。' + where
        : '按行列填入：数据表原样填入，当前格为左上角，向右、向下逐格填。' + where;
  }
  $('wcalcModeGrid').onclick = function () { setWcalcMode('grid'); };
  $('wcalcModeRow').onclick = function () { setWcalcMode('row'); };
  $('wcalcModeCol').onclick = function () { setWcalcMode('col'); };
  function fillWordCalc() {
    setStatus('wcalcStatus', '');
    try {
      if (!wcalcState.result) throw new Error('请先点“生成数据”，下方出现数据表后再填入');
      var a = app();
      if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档');
      var doc = a.ActiveDocument;
      var sel = a.Selection;
      if (!sel) throw new Error('请先把光标点进文档表格要填的第一个格子');
      var inTable = false;
      try { inTable = !!sel.Information(enumVal('wdWithInTable', 12)); } catch (e) {}
      if (!inTable) throw new Error('光标不在文档表格里：请先点进文档表格要填的第一个格子，再点“填入文档表格”');
      var startCell = null;
      try { startCell = sel.Cells.Item(1); } catch (e2) {}
      if (!startCell) throw new Error('无法读取光标所在单元格，请点进表格格子后重试');
      var table = null;
      try { table = startCell.Range.Tables.Item(1); } catch (e3) {}
      if (!table) { try { table = sel.Tables.Item(1); } catch (e4) {} }
      if (!table) throw new Error('无法读取光标所在表格，请点进表格格子后重试');
      var startRow = startCell.RowIndex, startCol = startCell.ColumnIndex;
      var totalRows = table.Rows.Count, totalCols = table.Columns.Count;
      var availRows = totalRows - startRow + 1, availCols = totalCols - startCol + 1;
      var plan = window.WpsCalc.planFill(wcalcState.result.texts, wcalcState.mode, availRows, availCols);
      if (!plan.ok) throw new Error(plan.message);
      /* 先收集全部目标格再写：合并单元格会让多个位置指向同一格，
         发现重复或取格失败就整批拒绝，避免写乱。收集与写入都分片，
         写入期间关屏幕刷新、UndoRecord 整批保持打开，一步撤销不变。 */
      setBusy(['btnWcalcFill', 'btnWcalcGen'], true);
      var targets = [], seen = {}, collectErr = null;
      eachChunked(plan.cells, function (pc) {
        if (collectErr) return;
        var cell = null;
        try { cell = table.Cell(startRow + pc.dr, startCol + pc.dc); } catch (e5) {}
        if (!cell) {
          collectErr = new Error('目标区域第 ' + (pc.dr + 1) + ' 行第 ' + (pc.dc + 1) + ' 列取不到单元格（表格可能有合并单元格或结构不规则），未填入。请换一块规则区域，或用“复制数据”后手动粘贴。');
          return;
        }
        var start = null, end = null, key = null;
        try { var rg = cell.Range; start = rg.Start; end = rg.End; key = start + ':' + end; } catch (e6) {}
        if (key !== null) {
          if (seen[key]) {
            collectErr = new Error('目标区域含有合并单元格（多个位置是同一格），为避免写乱未填入。请先拆分合并单元格、换一块规则区域，或用“复制数据”后手动粘贴。');
            return;
          }
          seen[key] = 1;
        }
        targets.push({ cell: cell, text: pc.text, start: start, end: end });
      }, function () {
        if (collectErr) {
          setBusy(['btnWcalcFill', 'btnWcalcGen'], false);
          setStatus('wcalcStatus', collectErr.message, true);
          return;
        }
        var batch = beginBatch({ undo: '计算表填入文档表格' });
        var ok = 0, failN = 0, firstErr = '';
        eachChunked(targets.slice().reverse(), function (tg) {
          try { setCellText(doc, tg.cell, tg.text, tg); ok++; }
          catch (e8) { failN++; if (!firstErr) firstErr = e8.message || String(e8); }
        }, function () {
          var undoStarted = batch.undo;
          endBatch(batch);
          setBusy(['btnWcalcFill', 'btnWcalcGen'], false);
          var modeName = wcalcState.mode === 'row' ? '一行' : wcalcState.mode === 'col' ? '一列' : '按行列';
          setStatus('wcalcStatus', '已填入文档表格（' + modeName + '）共 ' + ok + ' 格' +
            (failN ? '，失败 ' + failN + ' 格（' + firstErr + '，文档可能被保护）' : '') +
            '。' + (undoStarted ? '整批可用 Ctrl+Z 一步撤销。' : '可用 Ctrl+Z 撤销。'), failN > 0);
        }, function (doneN, totalN) {
          if (doneN < totalN) setStatus('wcalcStatus', '正在填入文档表格… ' + doneN + ' / ' + totalN + ' 格');
        });
      }, function (doneN, totalN) {
        if (doneN < totalN) setStatus('wcalcStatus', '正在准备目标单元格… ' + doneN + ' / ' + totalN + ' 格');
      });
    } catch (e) {
      setBusy(['btnWcalcFill', 'btnWcalcGen'], false);
      setStatus('wcalcStatus', e.message || String(e), true);
    }
  }
  /* WPS 表格侧填入：以选中单元格为左上角，按同一填入规划写入工作表；
     目标含合并单元格整批拒绝，整块 Value2 写入、关屏幕刷新。 */
  function fillEtCalc() {
    setStatus('wcalcStatus', '');
    try {
      if (!wcalcState.result) throw new Error('请先点“生成数据”，下方出现数据表后再填入');
      var a = app();
      if (!a || !a.ActiveWorkbook) throw new Error('当前没有打开的工作簿');
      var sheet = a.ActiveSheet;
      var sel = a.Selection;
      if (!sel) throw new Error('请先点选表格要填的第一个单元格');
      var startRow = sel.Row, startCol = sel.Column;
      var maxRow = 1048576, maxCol = 16384;
      try { maxRow = sheet.Rows.Count; } catch (e) {}
      try { maxCol = sheet.Columns.Count; } catch (e2) {}
      var plan = window.WpsCalc.planFill(wcalcState.result.texts, wcalcState.mode,
        maxRow - startRow + 1, maxCol - startCol + 1);
      if (!plan.ok) throw new Error(plan.message);
      var endAddr = etColName(startCol + plan.needCols - 1) + (startRow + plan.needRows - 1);
      var range = sheet.Range(etColName(startCol) + startRow + ':' + endAddr);
      var merged = false;
      try { merged = range.MergeCells === true; } catch (e3) {}
      if (merged) {
        throw new Error('目标区域含有合并单元格，为避免写乱未填入。请先拆分合并单元格或换一块区域，或用“复制数据”后手动粘贴。');
      }
      var grid = [];
      for (var r = 0; r < plan.needRows; r++) {
        var row = [];
        for (var c = 0; c < plan.needCols; c++) row.push('');
        grid.push(row);
      }
      plan.cells.forEach(function (pc) {
        var n = Number(pc.text);
        grid[pc.dr][pc.dc] = pc.text !== '' && isFinite(n) ? n : pc.text;
      });
      var batch = beginBatch({ undo: '计算表填入表格', manualCalc: true });
      try { range.Value2 = grid; } finally { endBatch(batch); }
      var modeName = wcalcState.mode === 'row' ? '一行' : wcalcState.mode === 'col' ? '一列' : '按行列';
      setStatus('wcalcStatus', '已填入表格（' + modeName + '）共 ' + plan.cells.length +
        ' 格。' + (batch.undo ? '整批可用 Ctrl+Z 一步撤销。' : '可用 Ctrl+Z 撤销。'));
    } catch (e) {
      setStatus('wcalcStatus', e.message || String(e), true);
    }
  }
  $('btnWcalcFill').onclick = function () {
    if (HOST === 'et') fillEtCalc(); else fillWordCalc();
  };
  $('btnWcalcCopySummary').onclick = function () {
    setStatus('wcalcStatus', '');
    try {
      if (!wcalcState.result || !wcalcState.result.summary) throw new Error('请先点“生成数据”，下方出现汇总后再复制');
      var text = wcalcState.result.summary.title + '\r\n' + wcalcState.result.summary.text;
      copyText(text).then(function (copied) {
        setStatus('wcalcStatus', copied ? '已复制汇总，可粘贴到报告结论处。'
          : '自动复制被拦截：请手动选中下方汇总文字复制。', !copied);
      });
    } catch (e) {
      setStatus('wcalcStatus', e.message || String(e), true);
    }
  };
  $('btnWcalcCopy').onclick = function () {
    setStatus('wcalcStatus', '');
    try {
      if (!wcalcState.result) throw new Error('请先点“生成数据”，下方出现数据表后再复制');
      var tsv = wcalcState.result.texts.map(function (r) { return r.join('\t'); }).join('\r\n');
      copyText(tsv).then(function (copied) {
        setStatus('wcalcStatus', copied
          ? '已复制生成数据 ' + wcalcState.result.texts.length + ' 行 × ' + wcalcState.result.headers.length + ' 列，去文档表格选中起始格粘贴即可逐格落位。'
          : '自动复制被拦截：请改用“填入文档表格”直接填入。', !copied);
      });
    } catch (e) {
      setStatus('wcalcStatus', e.message || String(e), true);
    }
  };

  /* ---------- 报告汇总（v1.4.1）：批量只读提取 + 预览编辑 + 导出 Excel ---------- */
  var reportState = { rows: [], busy: false, cancel: false };
  function reportSummary(prefix) {
    var rows = reportState.rows;
    var fail = 0, missCells = 0;
    rows.forEach(function (r) {
      if (r._error) fail++;
      window.WpsReport.KEYS.forEach(function (k) { if (!r[k]) missCells++; });
    });
    setStatus('reportStatus', (prefix || '') + '已汇总 ' + rows.length + ' 份报告：成功 ' +
      (rows.length - fail) + ' 份，失败 ' + fail + ' 份，缺项 ' + missCells +
      ' 格（红底，可点进去补填）。确认后点“导出 Excel”。', fail > 0);
  }
  function renderReport() {
    var wrap = $('reportWrap');
    wrap.innerHTML = '';
    if (!reportState.rows.length) return;
    var table = document.createElement('table');
    table.className = 'reportTable';
    var thead = document.createElement('thead');
    var htr = document.createElement('tr');
    var thIdx = document.createElement('th'); thIdx.textContent = '#'; htr.appendChild(thIdx);
    window.WpsReport.HEADERS.forEach(function (h) {
      var th = document.createElement('th'); th.textContent = h; htr.appendChild(th);
    });
    var thDel = document.createElement('th'); thDel.textContent = ''; htr.appendChild(thDel);
    thead.appendChild(htr);
    table.appendChild(thead);
    var tbody = document.createElement('tbody');
    reportState.rows.forEach(function (row, ri) {
      var tr = document.createElement('tr');
      var tdIdx = document.createElement('td');
      tdIdx.className = 'idx'; tdIdx.textContent = String(ri + 1);
      if (row._error) tdIdx.title = '提取失败：' + row._error;
      tr.appendChild(tdIdx);
      window.WpsReport.KEYS.forEach(function (key) {
        var td = document.createElement('td');
        var input = document.createElement('input');
        input.type = 'text';
        input.value = row[key] || '';
        input.className = row[key] ? '' : 'miss';
        input.title = row._error && !row[key] ? '提取失败：' + row._error : '';
        input.oninput = function () {
          row[key] = input.value;
          input.className = input.value ? '' : 'miss';
          if (!reportState.busy) reportSummary('');
        };
        td.appendChild(input);
        tr.appendChild(td);
      });
      var tdDel = document.createElement('td');
      tdDel.className = 'del';
      var delBtn = document.createElement('button');
      delBtn.className = 'delBtn'; delBtn.textContent = '×'; delBtn.title = '删除这一行';
      delBtn.onclick = function () {
        reportState.rows.splice(ri, 1);
        renderReport();
        if (reportState.rows.length) reportSummary('');
        else setStatus('reportStatus', '已清空。点“选择报告文件”重新提取。');
      };
      tdDel.appendChild(delBtn);
      tr.appendChild(tdDel);
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    wrap.appendChild(table);
  }
  /* 读一份文档的正文全文 + 表格单元格（封顶防大文档卡顿，只读不改） */
  function readDocData(doc) {
    var text = '';
    try { text = doc.Content.Text || ''; } catch (e) {}
    var tables = [], cellBudget = 30000;
    try {
      var tCount = Math.min(doc.Tables.Count || 0, 80);
      for (var ti = 1; ti <= tCount && cellBudget > 0; ti++) {
        var tbl = doc.Tables.Item(ti);
        var rows = [];
        var rCount = Math.min(tbl.Rows.Count || 0, 300);
        for (var ri = 1; ri <= rCount && cellBudget > 0; ri++) {
          var cells = tbl.Rows.Item(ri).Cells;
          var cCount = Math.min(cells.Count || 0, 20);
          var row = [];
          for (var ci = 1; ci <= cCount; ci++) {
            var cellText = '';
            try { cellText = cells.Item(ci).Range.Text || ''; } catch (e2) {}
            row.push(String(cellText).replace(/[\r\a]+$/g, ''));
            cellBudget--;
          }
          rows.push(row);
        }
        tables.push(rows);
      }
    } catch (e3) {}
    return { text: text, tables: tables };
  }
  function findOpenDoc(path) {
    try {
      var docs = app().Documents;
      var target = String(path).toLowerCase();
      for (var i = 1; i <= (docs.Count || 0); i++) {
        var d = docs.Item(i);
        if (d && d.FullName && String(d.FullName).toLowerCase() === target) return d;
      }
    } catch (e) {}
    return null;
  }
  function processReportPaths(paths) {
    if (reportState.busy) return;
    if (!paths.length) {
      setStatus('reportStatus', '没有选到 .doc/.docx 报告文件，请重新选择。', true);
      return;
    }
    reportState.busy = true;
    reportState.cancel = false;
    setBusy(['btnReportPick', 'btnReportFolder', 'btnReportCurrent'], true);
    $('btnReportCancel').disabled = false;
    var batch = beginBatch({});
    var idx = 0, doneCount = 0;
    function finish(cancelled) {
      endBatch(batch);
      reportState.busy = false;
      setBusy(['btnReportPick', 'btnReportFolder', 'btnReportCurrent'], false);
      $('btnReportCancel').disabled = true;
      renderReport();
      reportSummary(cancelled ? '已取消（处理了 ' + doneCount + ' / ' + paths.length + ' 份）。' : '');
    }
    function step() {
      if (reportState.cancel || idx >= paths.length) { finish(reportState.cancel && idx < paths.length); return; }
      var path = paths[idx];
      setStatus('reportStatus', '正在处理 ' + (idx + 1) + ' / ' + paths.length + '：' +
        String(path).split(/[\\/]/).pop() + '（只读打开，提取后自动关闭，不改原文件）');
      var opened = null;
      try {
        var doc = findOpenDoc(path);
        if (!doc) {
          doc = app().Documents.Open(path, false, true, false); /* 只读、不加入最近文件 */
          opened = doc;
          try { if (doc.ActiveWindow) doc.ActiveWindow.Visible = false; } catch (e0) {}
        }
        var data = readDocData(doc);
        reportState.rows.push(window.WpsReport.extractReport({
          fileName: path, text: data.text, tables: data.tables
        }));
      } catch (e) {
        var errRow = window.WpsReport.extractReport({ fileName: path, text: '', tables: [] });
        errRow._error = (e && e.message) ? e.message : String(e);
        reportState.rows.push(errRow);
      } finally {
        if (opened) {
          try { opened.Close(enumVal('wdDoNotSaveChanges', 0)); } catch (e2) {}
        }
      }
      idx++; doneCount++;
      if (idx % 10 === 0) renderReport();
      setTimeout(step, 0); /* 分片让出主线程，面板不冻结、可取消 */
    }
    step();
  }
  function pickReportFiles(folder) {
    setStatus('reportStatus', '');
    try {
      var a = app();
      if (!a || typeof a.FileDialog !== 'function') {
        throw new Error('当前 WPS 不支持文件选择对话框，请打开报告后点“提取当前文档”逐份提取');
      }
      var dlg = a.FileDialog(enumVal(folder ? 'msoFileDialogFolderPicker' : 'msoFileDialogFilePicker', folder ? 4 : 3));
      try { dlg.Title = folder ? '选择报告所在文件夹' : '选择报告文件（可多选）'; } catch (e0) {}
      if (!folder) {
        try { dlg.AllowMultiSelect = true; } catch (e1) {}
        try {
          dlg.Filters.Clear();
          dlg.Filters.Add('Word 文档', '*.doc;*.docx');
          dlg.Filters.Add('所有文件', '*.*');
        } catch (e2) {}
      }
      var shown = dlg.Show();
      if (shown !== -1 && shown !== true) return; /* 用户取消 */
      var items = dlg.SelectedItems;
      var paths = [];
      for (var i = 1; i <= (items.Count || 0); i++) paths.push(String(items.Item(i)));
      if (!folder) {
        processReportPaths(paths.filter(function (p) { return /\.docx?$/i.test(p); }));
        return;
      }
      /* 文件夹：用 FSO 枚举其中 doc/docx（不含子文件夹与临时文件） */
      var folderPath = paths[0] || '';
      var fso = null;
      try { fso = new ActiveXObject('Scripting.FileSystemObject'); } catch (e3) {}
      if (!fso) {
        throw new Error('当前 WPS 不允许读取文件夹列表，请改用“选择报告文件（多选）”在文件夹里全选报告');
      }
      var files = [];
      var en = new Enumerator(fso.GetFolder(folderPath).Files);
      for (; !en.atEnd(); en.moveNext()) {
        var f = en.item();
        if (/\.docx?$/i.test(f.Name) && f.Name.indexOf('~$') !== 0) files.push(f.Path);
      }
      files.sort();
      processReportPaths(files);
    } catch (e) {
      setStatus('reportStatus', e.message || String(e), true);
    }
  }
  $('btnReportPick').onclick = function () { pickReportFiles(false); };
  $('btnReportFolder').onclick = function () { pickReportFiles(true); };
  $('btnReportCancel').onclick = function () { reportState.cancel = true; };
  $('btnReportCurrent').onclick = function () {
    setStatus('reportStatus', '');
    try {
      var a = app();
      if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档，请先打开一份报告');
      var doc = a.ActiveDocument;
      var data = readDocData(doc);
      reportState.rows.push(window.WpsReport.extractReport({
        fileName: doc.FullName || doc.Name || '当前文档',
        text: data.text, tables: data.tables
      }));
      renderReport();
      reportSummary('');
    } catch (e) {
      setStatus('reportStatus', e.message || String(e), true);
    }
  };
  $('btnReportExport').onclick = function () {
    setStatus('reportStatus', '');
    try {
      if (!reportState.rows.length) throw new Error('还没有提取结果，请先选择报告文件提取');
      var bytes = window.WpsReport.buildXlsx(reportState.rows);
      var now = new Date();
      function p2(n) { return (n < 10 ? '0' : '') + n; }
      var fileName = '报告汇总-' + now.getFullYear() + p2(now.getMonth() + 1) + p2(now.getDate()) + '.xlsx';
      if (typeof Blob === 'undefined' || typeof URL === 'undefined' || !URL.createObjectURL) {
        throw new Error('当前面板不支持直接保存文件，请点“复制表格”粘贴到 WPS 表格再另存');
      }
      var blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });
      var url = URL.createObjectURL(blob);
      var aEl = document.createElement('a');
      aEl.href = url;
      aEl.download = fileName;
      document.body.appendChild(aEl);
      aEl.click();
      if (aEl.parentNode) aEl.parentNode.removeChild(aEl);
      setTimeout(function () { try { URL.revokeObjectURL(url); } catch (e0) {} }, 4000);
      setStatus('reportStatus', '已导出 Excel：' + fileName + '（共 ' + reportState.rows.length +
        ' 行，一份报告一行）。若没看到保存提示，请到系统的“下载”文件夹里找；也可以点“复制表格”粘贴。');
    } catch (e) {
      setStatus('reportStatus', e.message || String(e), true);
    }
  };
  $('btnReportCopy').onclick = function () {
    setStatus('reportStatus', '');
    if (!reportState.rows.length) {
      setStatus('reportStatus', '还没有提取结果，请先选择报告文件提取', true);
      return;
    }
    copyText(window.WpsReport.rowsToTSV(reportState.rows)).then(function (copied) {
      setStatus('reportStatus', copied
        ? '已复制汇总表 ' + reportState.rows.length + ' 行，去 WPS 表格选中起始单元格粘贴即可逐格落位。'
        : '自动复制被拦截：请改用“导出 Excel”。', !copied);
    });
  };
  $('btnReportClear').onclick = function () {
    if (reportState.busy) return;
    reportState.rows = [];
    renderReport();
    setStatus('reportStatus', '已清空。点“选择报告文件”重新提取。');
  };

  /* ---------- AI助手与设置（v1.6.0，DeepSeek；配置在独立设置页） ----------
     流程：用户填密钥 → 插件查询该密钥可用模型 → 用户选 Pro/Flash →
     测试连接 → 带全文/选中文字对话。密钥只存本机 PluginStorage，
     不进安装包、不写日志、错误信息脱敏。AI 永不自动改文档。 */
  var AI_SETTINGS_KEY = 'WpsWorkTools_ai_v1';
  var aiState = {
    inited: false, scope: 'full', history: [], busy: false,
    abortCtrl: null, xhr: null, stopFlag: false, models: []
  };
  function aiEl(id) { return $(id); }
  function aiEffectiveModel() {
    var manual = aiEl('aiModelManual').value.replace(/^\s+|\s+$/g, '');
    if (manual) return manual;
    return String(aiEl('aiModel').value || '').replace(/^\s+|\s+$/g, '');
  }
  function aiRefreshModelInfo() {
    try {
      var m = aiEffectiveModel();
      var hasKey = !!aiEl('aiKey').value.replace(/^\s+|\s+$/g, '');
      aiEl('aiModelInfo').textContent = (hasKey && m)
        ? '当前模型：' + m + '（配置在“设置”页）'
        : 'AI 模型尚未配置，请到“设置”页填密钥并选择模型。';
    } catch (e) {}
  }
  function aiSaveSettings() {
    try {
      storageSet(AI_SETTINGS_KEY, JSON.stringify({
        base: aiEl('aiBase').value,
        apiKey: aiEl('aiKey').value,
        model: aiEl('aiModel').value,
        modelManual: aiEl('aiModelManual').value
      }));
    } catch (e) {}
    aiRefreshModelInfo();
  }
  function aiLoadSettings() {
    try {
      var raw = storageGet(AI_SETTINGS_KEY);
      if (!raw) return;
      var s = JSON.parse(raw);
      if (s.base) aiEl('aiBase').value = s.base;
      if (s.apiKey) aiEl('aiKey').value = s.apiKey;
      if (s.modelManual) aiEl('aiModelManual').value = s.modelManual;
      if (s.model) {
        aiState.models = [s.model];
        aiRenderModels([s.model], s.model);
      }
    } catch (e) {}
  }
  function aiRenderModels(ids, selected) {
    var sel = aiEl('aiModel');
    sel.innerHTML = '';
    if (!ids.length) {
      var o0 = document.createElement('option');
      o0.value = ''; o0.textContent = '先填密钥，点“获取可用模型”';
      sel.appendChild(o0);
      sel.value = '';
      return;
    }
    ids.forEach(function (id) {
      var o = document.createElement('option');
      o.value = id;
      o.textContent = id + (/pro/i.test(id) ? '（Pro，强）' : (/flash/i.test(id) ? '（Flash，快）' : ''));
      sel.appendChild(o);
    });
    sel.value = selected || ids[0];
  }
  function initAi() {
    if (aiState.inited) return;
    aiState.inited = true;
    aiLoadSettings();
    aiRefreshModelInfo();
    if (aiEl('aiKey').value && aiEffectiveModel()) {
      setStatus('aiStatus', '已载入本机保存的密钥与模型（' + aiEffectiveModel() + '），可直接对话；换模型请到“设置”页。');
    }
  }
  function aiRequireKey() {
    var key = aiEl('aiKey').value.replace(/^\s+|\s+$/g, '');
    if (!key) throw new Error('请先到“设置”页填 DeepSeek API 密钥（在 DeepSeek 平台申请，sk- 开头）');
    return key;
  }
  function aiRequireModel() {
    var m = aiEffectiveModel();
    if (!m) throw new Error('请先到“设置”页点“获取可用模型”，再选一个模型（Flash 或 Pro），或手动填模型名');
    return m;
  }
  function aiFail(err, status, bodyText, targetId) {
    var key = '';
    try { key = aiEl('aiKey').value; } catch (e) {}
    var c = window.WpsAi.classifyError(status || 0, bodyText || '', err);
    setStatus(targetId || 'aiStatus', window.WpsAi.redact(c.message, key), c.kind !== 'abort');
    return c;
  }
  /* JSON 请求：优先 fetch，不可用回退 XMLHttpRequest。返回 {status,json,text} */
  function aiRequestJson(method, url, key, bodyObj) {
    var headers = { 'Authorization': 'Bearer ' + key };
    if (bodyObj) headers['Content-Type'] = 'application/json';
    if (typeof fetch === 'function') {
      return fetch(url, {
        method: method, headers: headers,
        body: bodyObj ? JSON.stringify(bodyObj) : undefined
      }).then(function (resp) {
        return resp.text().then(function (text) {
          var json = null;
          try { json = text ? JSON.parse(text) : null; } catch (e) {}
          return { status: resp.status, json: json, text: text };
        });
      });
    }
    return new Promise(function (resolve, reject) {
      if (typeof XMLHttpRequest === 'undefined') { reject(new Error('面板不支持联网请求')); return; }
      var xhr = new XMLHttpRequest();
      xhr.open(method, url, true);
      Object.keys(headers).forEach(function (h) { xhr.setRequestHeader(h, headers[h]); });
      xhr.onload = function () {
        var json = null;
        try { json = xhr.responseText ? JSON.parse(xhr.responseText) : null; } catch (e) {}
        resolve({ status: xhr.status, json: json, text: xhr.responseText || '' });
      };
      xhr.onerror = function () { reject(new Error('XMLHttpRequest 网络错误')); };
      xhr.send(bodyObj ? JSON.stringify(bodyObj) : null);
    });
  }
  function aiSetBusy(busy) {
    aiState.busy = busy;
    setBusy(['btnAiSend', 'btnAiModels', 'btnAiTest',
      'aiQuickAnalyze', 'aiQuickSummary', 'aiQuickProofread', 'aiQuickPolish'], busy);
    aiEl('btnAiStop').disabled = !busy;
  }
  function aiFetchModels() {
    if (aiState.busy) return;
    var key;
    try { key = aiRequireKey(); } catch (e) { setStatus('settingsStatus', e.message, true); return; }
    aiSaveSettings();
    aiSetBusy(true);
    setStatus('settingsStatus', '正在向 DeepSeek 查询这把密钥可用的模型…');
    aiRequestJson('GET', window.WpsAi.modelsUrl(aiEl('aiBase').value), key, null)
      .then(function (r) {
        aiSetBusy(false);
        if (r.status < 200 || r.status >= 300) { aiFail(null, r.status, r.text, 'settingsStatus'); return; }
        var ids = window.WpsAi.parseModels(r.json);
        if (!ids.length) {
          setStatus('settingsStatus', '接口通了，但没返回模型列表。请手动填模型名（如 deepseek-v4-flash），再点“测试连接”。', true);
          return;
        }
        aiState.models = ids;
        var chosen = window.WpsAi.pickDefaultModel(ids, aiEffectiveModel());
        aiRenderModels(ids, chosen);
        aiSaveSettings();
        setStatus('settingsStatus', '已获取 ' + ids.length + ' 个可用模型：' + ids.join('、') +
          '。已默认选 ' + chosen + '，用 Flash 还是 Pro 由你在下拉框里决定，选好点“测试连接”。');
      })
      .catch(function (err) { aiSetBusy(false); aiFail(err, 0, '', 'settingsStatus'); });
  }
  function aiTestConnection() {
    if (aiState.busy) return;
    var key, model;
    try { key = aiRequireKey(); model = aiRequireModel(); }
    catch (e) { setStatus('settingsStatus', e.message, true); return; }
    aiSaveSettings();
    aiSetBusy(true);
    setStatus('settingsStatus', '正在测试连接（模型 ' + model + '）…');
    var body = window.WpsAi.buildChatBody({
      model: model, stream: false, maxTokens: 16,
      messages: [{ role: 'user', content: '请只回复：连接成功' }]
    });
    aiRequestJson('POST', window.WpsAi.chatUrl(aiEl('aiBase').value), key, body)
      .then(function (r) {
        aiSetBusy(false);
        if (r.status < 200 || r.status >= 300) { aiFail(null, r.status, r.text, 'settingsStatus'); return; }
        var reply = window.WpsAi.extractReply(r.json);
        var usage = window.WpsAi.usageText(reply.usage);
        setStatus('settingsStatus', '连接成功：模型 ' + model + ' 可用' +
          (reply.content ? '，回复“' + reply.content.replace(/\s+/g, ' ').slice(0, 30) + '”' : '') +
          (usage ? '（' + usage + '）' : '') + '。回到“AI助手”页即可分析文档或直接提问。');
      })
      .catch(function (err) { aiSetBusy(false); aiFail(err, 0, '', 'settingsStatus'); });
  }
  function aiSelectionText() {
    try {
      var a = app();
      if (!a || !a.Selection || !a.Selection.Range) return '';
      return String(a.Selection.Range.Text || '');
    } catch (e) { return ''; }
  }
  function aiHasSelection() {
    return aiSelectionText().replace(/[\r\n\v\f\a\t ]/g, '').length > 0;
  }
  function aiContext(scope) {
    if (scope === 'none') return { text: '', truncated: false, originalLength: 0 };
    var a = app();
    if (!a || !a.ActiveDocument) throw new Error('当前没有打开的文档，请先打开要分析的文档');
    var raw;
    if (scope === 'sel') {
      raw = aiSelectionText();
      if (!raw.replace(/[\r\n\v\f\a\t ]/g, '')) {
        throw new Error('还没有选中文字：请先在文档里选中一段，再点“润色选中文字”或把范围切到“全文”');
      }
    } else {
      raw = String(a.ActiveDocument.Content.Text || '');
      if (!raw.replace(/\s/g, '')) throw new Error('当前文档是空的，没有内容可分析');
    }
    return window.WpsAi.truncateContext(raw);
  }
  function aiScrollChat() {
    try { var c = aiEl('aiChat'); c.scrollTop = c.scrollHeight; } catch (e) {}
  }
  function aiRenderMsg(role, text) {
    aiEl('aiChatHint').style.display = 'none';
    var wrap = document.createElement('div');
    wrap.className = 'aiMsg' + (role === 'user' ? ' me' : '');
    var who = document.createElement('div');
    who.className = 'who';
    who.textContent = role === 'user' ? '我' : 'AI';
    wrap.appendChild(who);
    var think = null, thinkBody = null;
    if (role !== 'user') {
      think = document.createElement('details');
      think.className = 'think';
      think.style.display = 'none';
      var sum = document.createElement('summary');
      sum.textContent = '思考过程（点开看）';
      think.appendChild(sum);
      thinkBody = document.createElement('div');
      think.appendChild(thinkBody);
      wrap.appendChild(think);
    }
    var bubble = document.createElement('div');
    bubble.className = 'bubble';
    bubble.textContent = text || '';
    wrap.appendChild(bubble);
    aiEl('aiChat').appendChild(wrap);
    aiScrollChat();
    return { wrap: wrap, bubble: bubble, think: think, thinkBody: thinkBody };
  }
  function aiApplyText(text, mode) {
    var clean = window.WpsAi.cleanReply(text);
    if (!clean) { setStatus('aiStatus', '这条回复没有可写入的正文。', true); return; }
    try {
      var a = app();
      if (!a || !a.ActiveDocument || !a.Selection) throw new Error('当前没有打开的文档');
      var sel = a.Selection;
      if (mode === 'replace' && !aiHasSelection()) {
        setStatus('aiStatus', '当前没有选中文字，无法替换：请先在文档里选中要替换的那段，再点“替换选中文字”。', true);
        return;
      }
      var batch = beginBatch({ undo: mode === 'replace' ? 'AI替换选中文字' : 'AI插入文字' });
      try {
        if (mode === 'insert') {
          try { sel.Collapse(enumVal('wdCollapseEnd', 0)); } catch (e0) {}
        }
        sel.Range.Text = clean;
        try { sel.Collapse(enumVal('wdCollapseEnd', 0)); } catch (e1) {}
      } finally { endBatch(batch); }
      setStatus('aiStatus', mode === 'replace'
        ? '已替换选中文字（' + clean.length + ' 字），可用 Ctrl+Z 一步撤销。'
        : '已插入到光标处（' + clean.length + ' 字），可用 Ctrl+Z 一步撤销。');
    } catch (e) {
      setStatus('aiStatus', '写入文档失败：' + (e.message || String(e)) + '（文档可能被保护，可点“复制”手动粘贴）', true);
    }
  }
  function aiFinishAssistant(entry, fullText, usage) {
    entry.bubble.textContent = fullText || '（AI 没有返回内容）';
    var acts = document.createElement('div');
    acts.className = 'acts';
    function mkBtn(label, fn, disabled, title) {
      var b = document.createElement('button');
      b.className = 'btn secondary';
      b.textContent = label;
      if (title) b.title = title;
      if (disabled) b.disabled = true;
      b.onclick = fn;
      acts.appendChild(b);
      return b;
    }
    var hasSel = aiHasSelection();
    mkBtn('替换选中文字', function () { aiApplyText(fullText, 'replace'); }, !hasSel,
      hasSel ? '' : '先在文档里选中文字才能替换');
    mkBtn('插入到光标处', function () { aiApplyText(fullText, 'insert'); });
    mkBtn('复制', function () {
      copyText(window.WpsAi.cleanReply(fullText)).then(function (ok) {
        setStatus('aiStatus', ok ? '已复制这条回复。' : '自动复制被拦截，请手动选中回复文字复制。', !ok);
      });
    });
    entry.wrap.appendChild(acts);
    var u = window.WpsAi.usageText(usage);
    if (u) {
      var uEl = document.createElement('div');
      uEl.className = 'usage';
      uEl.textContent = u;
      entry.wrap.appendChild(uEl);
    }
    aiScrollChat();
  }
  /* 流式对话：fetch+ReadableStream 解析 SSE；不可用时 XHR 非流式兜底 */
  function aiStreamChat(key, body, handlers) {
    var url = window.WpsAi.chatUrl(aiEl('aiBase').value);
    var headers = { 'Authorization': 'Bearer ' + key, 'Content-Type': 'application/json' };
    if (typeof fetch === 'function') {
      var ctrl = null;
      try { if (typeof AbortController !== 'undefined') ctrl = new AbortController(); } catch (e) {}
      aiState.abortCtrl = ctrl;
      var opts = { method: 'POST', headers: headers, body: JSON.stringify(body) };
      if (ctrl) opts.signal = ctrl.signal;
      return fetch(url, opts).then(function (resp) {
        if (!resp.ok) {
          return resp.text().then(function (text) {
            var err = new Error('http ' + resp.status);
            err.status = resp.status; err.bodyText = text;
            throw err;
          });
        }
        if (!resp.body || !resp.body.getReader) {
          return resp.text().then(function (text) {
            var parser = window.WpsAi.createSseParser(handlers.onEvent);
            parser.push(text); parser.flush();
          });
        }
        var reader = resp.body.getReader();
        var decoder = typeof TextDecoder !== 'undefined' ? new TextDecoder('utf-8') : null;
        var parser2 = window.WpsAi.createSseParser(handlers.onEvent);
        function pump() {
          return reader.read().then(function (r) {
            if (r.done) { parser2.flush(); return; }
            var chunk = decoder ? decoder.decode(r.value, { stream: true }) : String(r.value || '');
            parser2.push(chunk);
            if (aiState.stopFlag) {
              try { if (reader.cancel) reader.cancel(); } catch (e2) {}
              return;
            }
            return pump();
          });
        }
        return pump();
      });
    }
    /* XHR 非流式兜底 */
    var body2 = window.WpsAi.buildChatBody({ model: body.model, messages: body.messages, stream: false });
    return aiRequestJson('POST', url, key, body2).then(function (r) {
      if (r.status < 200 || r.status >= 300) {
        var err = new Error('http ' + r.status);
        err.status = r.status; err.bodyText = r.text;
        throw err;
      }
      var reply = window.WpsAi.extractReply(r.json);
      if (reply.reasoning) handlers.onEvent({ type: 'delta', content: '', reasoning: reply.reasoning });
      if (reply.content) handlers.onEvent({ type: 'delta', content: reply.content, reasoning: '' });
      if (reply.usage) handlers.onEvent({ type: 'usage', usage: reply.usage });
      handlers.onEvent({ type: 'done' });
    });
  }
  function aiSend(instruction, scopeOverride) {
    if (aiState.busy) return;
    var key, model;
    try { key = aiRequireKey(); model = aiRequireModel(); }
    catch (e) { setStatus('aiStatus', e.message, true); return; }
    var ins = String(instruction == null ? '' : instruction).replace(/^\s+|\s+$/g, '');
    if (!ins) { setStatus('aiStatus', '请先输入问题，或点上面的快捷按钮。', true); return; }
    var scope = scopeOverride || aiState.scope;
    var ctx;
    try { ctx = aiContext(scope); }
    catch (e2) { setStatus('aiStatus', e2.message, true); return; }
    aiSaveSettings();
    aiRenderMsg('user', ins + (scope === 'full' ? '（带全文）' : scope === 'sel' ? '（带选中文字）' : ''));
    var entry = aiRenderMsg('assistant', '正在思考…');
    var full = '', think = '', usage = null, gotAny = false;
    aiState.stopFlag = false;
    aiSetBusy(true);
    setStatus('aiStatus', ctx.truncated
      ? '警告：文档共 ' + ctx.originalLength + ' 字，超过上限，已截断为前 ' + window.WpsAi.CONTEXT_LIMIT + ' 字发送，后面的内容 AI 看不到。'
      : '正在生成…（模型 ' + model + '，可点“停止生成”）');
    var userContent = window.WpsAi.composeUserMessage(ins, ctx.text, scope);
    var body = window.WpsAi.buildChatBody({
      model: model, stream: true,
      messages: window.WpsAi.buildMessages(aiState.history, userContent)
    });
    aiStreamChat(key, body, {
      onEvent: function (ev) {
        if (ev.type === 'delta') {
          if (ev.reasoning) {
            think += ev.reasoning;
            if (entry.think) { entry.think.style.display = ''; entry.thinkBody.textContent = think; }
          }
          if (ev.content) {
            if (!gotAny) { gotAny = true; entry.bubble.textContent = ''; }
            full += ev.content;
            entry.bubble.textContent = full;
            aiScrollChat();
          }
        } else if (ev.type === 'usage') {
          usage = ev.usage;
        }
      }
    }).then(function () {
      aiSetBusy(false);
      aiState.abortCtrl = null;
      if (aiState.stopFlag && !full) {
        entry.bubble.textContent = '（已停止生成）';
        setStatus('aiStatus', '已停止生成。');
        return;
      }
      aiState.history.push({ role: 'user', content: ins });
      aiState.history.push({ role: 'assistant', content: full });
      if (aiState.history.length > 12) aiState.history = aiState.history.slice(-12);
      aiFinishAssistant(entry, full, usage);
      if (!ctx.truncated) {
        setStatus('aiStatus', aiState.stopFlag ? '已停止生成，已保留生成出的部分。' : '已生成回复。点回复下的按钮可替换选中文字或插入到光标处。');
      }
    }).catch(function (err) {
      aiSetBusy(false);
      aiState.abortCtrl = null;
      if (aiState.stopFlag || (err && err.name === 'AbortError')) {
        if (full) {
          aiState.history.push({ role: 'user', content: ins });
          aiState.history.push({ role: 'assistant', content: full });
          aiFinishAssistant(entry, full, usage);
        } else {
          entry.bubble.textContent = '（已停止生成）';
        }
        setStatus('aiStatus', '已停止生成。');
        return;
      }
      entry.bubble.textContent = '（生成失败）';
      aiFail(err, err && err.status, err && err.bodyText);
    });
  }
  function aiSetScope(scope) {
    aiState.scope = scope;
    aiEl('aiScopeFull').className = scope === 'full' ? 'on' : '';
    aiEl('aiScopeSel').className = scope === 'sel' ? 'on' : '';
    aiEl('aiScopeNone').className = scope === 'none' ? 'on' : '';
  }
  aiEl('aiScopeFull').onclick = function () { aiSetScope('full'); };
  aiEl('aiScopeSel').onclick = function () { aiSetScope('sel'); };
  aiEl('aiScopeNone').onclick = function () { aiSetScope('none'); };
  ['analyze', 'summary', 'proofread', 'polish'].forEach(function (name) {
    var id = 'aiQuick' + name.charAt(0).toUpperCase() + name.slice(1);
    aiEl(id).onclick = function () {
      var act = window.WpsAi.QUICK_ACTIONS[name];
      aiSetScope(act.scope);
      aiSend(act.instruction, act.scope);
    };
  });
  aiEl('btnAiSend').onclick = function () {
    var v = aiEl('aiInput').value;
    if (String(v).replace(/\s/g, '')) aiEl('aiInput').value = '';
    aiSend(v);
  };
  try {
    aiEl('aiInput').addEventListener('keydown', function (ev) {
      if (ev && ev.key === 'Enter' && (ev.ctrlKey || ev.metaKey)) aiEl('btnAiSend').onclick();
    });
  } catch (eAiKey) {}
  aiEl('btnAiStop').onclick = function () {
    aiState.stopFlag = true;
    try { if (aiState.abortCtrl) aiState.abortCtrl.abort(); } catch (e) {}
    setStatus('aiStatus', '正在停止…');
  };
  aiEl('btnAiClearChat').onclick = function () {
    if (aiState.busy) return;
    aiState.history = [];
    aiEl('aiChat').innerHTML = '';
    aiEl('aiChatHint').style.display = '';
    setStatus('aiStatus', '已清空对话。');
  };
  aiEl('btnAiModels').onclick = aiFetchModels;
  aiEl('btnAiTest').onclick = aiTestConnection;
  aiEl('btnAiKeyToggle').onclick = function () {
    var inp = aiEl('aiKey');
    var show = inp.type === 'password';
    inp.type = show ? 'text' : 'password';
    aiEl('btnAiKeyToggle').textContent = show ? '隐藏密钥' : '显示密钥';
  };
  aiEl('btnAiKeyClear').onclick = function () {
    aiEl('aiKey').value = '';
    aiSaveSettings();
    setStatus('settingsStatus', '已清除本机保存的密钥。');
  };
  aiEl('btnAiGoSettings').onclick = function () { showTab('settings'); };
  ['aiBase', 'aiKey', 'aiModel', 'aiModelManual'].forEach(function (id) {
    try { aiEl(id).addEventListener('change', aiSaveSettings); } catch (e) {}
  });

  loadSettings();
  var initial = (window.location.hash || '').replace('#', '');
  if (initial !== 'photo' && initial !== 'random' && initial !== 'calc' && initial !== 'red' && initial !== 'report' && initial !== 'ai' && initial !== 'settings' && initial !== 'prefix') initial = storageGet('WpsWorkTools_active_tab') || 'random';
  showTab(initial);
  /* 面板已打开时功能区按钮 Navigate 只改 hash 的情况下，直接切页签不重载整页 */
  try {
    if (typeof window.addEventListener === 'function') {
      window.addEventListener('hashchange', function () {
        var t = (window.location.hash || '').replace('#', '');
        if (t === 'photo' || t === 'random' || t === 'calc' || t === 'red' || t === 'report' || t === 'ai' || t === 'settings' || t === 'prefix') showTab(t);
      });
    }
  } catch (e) {}
})();
