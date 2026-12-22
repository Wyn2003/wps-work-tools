/* 报告汇总核心逻辑：纯函数，浏览器与 Node 测试共用。
   从报告正文全文 + 表格单元格二维数组中提取 8 列：
   报告（文件名）/ 项目名称（工程名称）/ 工程地点 / 鉴定项目 /
   委托单位 / 委托人 / 检测日期 / 报告落款日期（封面优先）；并生成真正的 .xlsx（zip store + CRC32，
   inlineStr 单元格，表头加粗、列宽预设、日期为 YYYY-MM-DD 文本）。 */
(function (global) {
  'use strict';

  var HEADERS = ['报告', '项目名称（工程名称）', '工程地点', '鉴定项目', '委托单位', '委托人', '检测日期', '报告落款日期'];
  var KEYS = ['report', 'project', 'place', 'item', 'unit', 'person', 'testDate', 'signDate'];

  /* 正文里出现即视为“下一个字段开始”的已知标签，用于截断取值 */
  var KNOWN_LABELS = [
    '工程名称', '项目名称', '工程地点', '项目地点', '工程地址', '项目地址',
    '鉴定项目', '检测项目', '鉴定类别', '检测类别',
    '委托单位', '委托人', '委托方', '鉴定单位', '检测单位', '报告日期',
    '落款日期', '签发日期', '出具日期', '检测日期', '现场检测日期',
    '检查日期', '委托日期', '建设单位', '设计单位', '施工单位', '监理单位',
    '产权单位', '结构类型', '结构形式', '修建时间', '房屋层数', '建筑面积',
    '报告编号', '报告声明', '联系电话', '联系人', '工程概况', '基本情况'
  ];

  function cleanText(s) {
    return String(s == null ? '' : s)
      .replace(/[\r\n\v\f\a]+/g, '\n')
      .replace(/\u00A0/g, ' ');
  }
  /* 标签归一化：去全部空白、全半角冒号、括号注记（如“委托单位（个人）”→“委托单位”） */
  function normLabel(s) {
    return String(s == null ? '' : s)
      .replace(/[\s　]+/g, '')
      .replace(/[（(][^）)]*[）)]/g, '')
      .replace(/[：:]+$/g, '')
      .replace(/[：:]/g, '');
  }
  function cleanValue(s) {
    var v = String(s == null ? '' : s)
      .replace(/^[\s　：:]+/, '')
      .replace(/[\s　]+/g, ' ')
      .trim();
    v = v.replace(/[；;，,]+$/g, '').trim();
    if (/^(不详|无|暂无|—|-|／|\/)$/.test(v)) return '';
    return v;
  }
  /* 值是否像单位/人名：长度合理、不含句号长句、不含声明套话 */
  function looksLikeName(v) {
    if (!v || v.length > 60) return false;
    if (/[。；]/.test(v)) return false;
    if (/复印件|申请|负责|声明|无效|涂改|漏页|换页|盖章|公章|专用章/.test(v)) return false;
    return true;
  }

  /* ---- 表格标签取值：标签格（归一化相等）右邻值格优先，下邻兜底；
         标签与值同格（“工程名称：xxx”）也认。tables 为 [ [ [cell,...], ... ], ... ] ---- */
  function tableValue(tables, labels) {
    if (!tables) return '';
    var wanted = labels.map(normLabel);
    for (var ti = 0; ti < tables.length; ti++) {
      var rows = tables[ti] || [];
      for (var ri = 0; ri < rows.length; ri++) {
        var row = rows[ri] || [];
        for (var ci = 0; ci < row.length; ci++) {
          var cell = cleanText(row[ci]).replace(/\n+/g, ' ').trim();
          if (!cell) continue;
          var nl = normLabel(cell);
          if (wanted.indexOf(nl) >= 0) {
            var right = ci + 1 < row.length ? cleanValue(cleanText(row[ci + 1]).replace(/\n+/g, ' ')) : '';
            if (right && wanted.indexOf(normLabel(right)) < 0 &&
                KNOWN_LABELS.map(normLabel).indexOf(normLabel(right)) < 0) return right;
            var below = ri + 1 < rows.length && rows[ri + 1] && ci < rows[ri + 1].length
              ? cleanValue(cleanText(rows[ri + 1][ci]).replace(/\n+/g, ' ')) : '';
            if (below && KNOWN_LABELS.map(normLabel).indexOf(normLabel(below)) < 0) return below;
          }
          /* 同格“标签：值” */
          for (var li = 0; li < labels.length; li++) {
            var m = cell.match(new RegExp('^' + labelPattern(labels[li]) + '\\s*[：:]\\s*(.+)$'));
            if (m) {
              var v = cleanValue(m[1]);
              if (v) return v;
            }
          }
        }
      }
    }
    return '';
  }

  /* 标签正则：字间容忍空白，可带括号注记 */
  function labelPattern(label) {
    return label.split('').map(function (ch) {
      return ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }).join('[\\s　]*') + '(?:[\\s　]*[（(][^）)]*[）)])?';
  }

  /* 正文“标签：值”取值：值截到换行、下一个已知标签或句号处 */
  function textValue(text, labels) {
    var t = cleanText(text);
    for (var li = 0; li < labels.length; li++) {
      var re = new RegExp(labelPattern(labels[li]) + '[\\s　]*[：:][\\s　]*([^\\n。；;]{1,120})', 'g');
      var m;
      while ((m = re.exec(t)) !== null) {
        var v = m[1];
        /* 截断到下一个已知标签 */
        var cut = v.length;
        KNOWN_LABELS.forEach(function (k) {
          if (k === labels[li]) return;
          var idx = v.search(new RegExp(labelPattern(k) + '[\\s　]*[：:]'));
          if (idx > 0 && idx < cut) cut = idx;
        });
        v = cleanValue(v.slice(0, cut));
        if (v) return v;
      }
    }
    return '';
  }

  /* ---- 封面区：正文最前面约 3000 字，遇报告声明/基本情况等标记截断。
         项目名称、委托单位、检测日期优先取封面，基本情况表/正文作兜底，
         避免后面同名标签覆盖封面值。 ---- */
  function coverZone(text) {
    var t = cleanText(text).slice(0, 3000);
    var markers = ['报告声明', '基本情况', '鉴定依据', '工程概况', '结构概况', '目录'];
    var cut = t.length;
    markers.forEach(function (mk) {
      var idx = t.indexOf(mk);
      if (idx > 50 && idx < cut) cut = idx;
    });
    return t.slice(0, cut);
  }
  /* 封面标签取值：标签与值同行（“工程名称：xxx”）或封面大表格拍平后
     标签格、值格分行（“工程名称：\nxxx”）都认；取封面区内最早出现的。 */
  function coverValue(text, labels) {
    var zone = coverZone(text);
    var found = [];
    labels.forEach(function (label) {
      var patterns = [
        new RegExp(labelPattern(label) + '[\\s　]*[：:][\\s　]*(?:\\n[\\s　]*)?([^\\n。；;]{1,120})', 'g'),
        new RegExp('(?:^|\\n)[\\s　]*' + labelPattern(label) + '[\\s　]*\\n[\\s　]*([^\\n。；;]{1,120})', 'g')
      ];
      patterns.forEach(function (re) {
        var m;
        while ((m = re.exec(zone)) !== null) {
          var v = m[1];
          var cut = v.length;
          KNOWN_LABELS.forEach(function (k) {
            if (k === label) return;
            var idx = v.search(new RegExp(labelPattern(k) + '[\\s　]*[：:]'));
            if (idx > 0 && idx < cut) cut = idx;
          });
          v = cleanValue(v.slice(0, cut));
          if (!v) continue;
          if (KNOWN_LABELS.map(normLabel).indexOf(normLabel(v)) >= 0) continue;
          found.push({ idx: m.index, value: v });
        }
      });
    });
    found.sort(function (a, b) { return a.idx - b.idx; });
    return found.length ? found[0].value : '';
  }

  /* ---- 日期：阿拉伯数字与中文数字都认，如 2026年12月20日、
         二〇二六年十二月二十二日、二0二六年十二月二十二日（混排）、
         二零二六年12月22日；非法日期（十三月、2月30日等）不采。 ---- */
  var CN_DIGIT = { '零': 0, '〇': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9 };
  function cnYear(s) {
    var out = '';
    for (var i = 0; i < s.length; i++) {
      var ch = s.charAt(i);
      out += /\d/.test(ch) ? ch : String(CN_DIGIT[ch]);
    }
    return +out;
  }
  /* 月/日中文数：一~九、十、十一~十九、二十、二十一~二十九、三十、三十一 */
  function cnSmallNum(s) {
    if (/^\d+$/.test(s)) return +s;
    var ten = s.indexOf('十');
    if (ten < 0) return CN_DIGIT[s];
    var tens = ten === 0 ? 1 : CN_DIGIT[s.charAt(0)];
    var ones = ten === s.length - 1 ? 0 : CN_DIGIT[s.charAt(ten + 1)];
    if (tens == null || ones == null) return NaN;
    return tens * 10 + ones;
  }
  function validDateStr(y, mo, d) {
    if (!(y >= 1900 && y <= 2099) || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
    var dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return '';
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return y + '-' + p(mo) + '-' + p(d);
  }
  function findDates(s) {
    if (!s) return [];
    var monthPat = '(\\d{1,2}|[一二三四五六七八九]十[一二三四五六七八九]?|十[一二三四五六七八九]?|[一二三四五六七八九])';
    var dayPat = '(\\d{1,2}|[一二三]十[一二三四五六七八九]?|十[一二三四五六七八九]?|[一二三四五六七八九])';
    var re = new RegExp(
      '([零〇0一二三四五六七八九]{4}|(?:19|20)\\d{2})\\s*年\\s*' + monthPat + '\\s*月\\s*' + dayPat + '\\s*日?' +
      '|((?:19|20)\\d{2})\\s*[-/.]\\s*(\\d{1,2})\\s*[-/.]\\s*(\\d{1,2})', 'g');
    var out = [], m;
    var str = String(s);
    while ((m = re.exec(str)) !== null) {
      var date = m[4] != null
        ? validDateStr(+m[4], +m[5], +m[6])
        : validDateStr(cnYear(m[1]), cnSmallNum(m[2]), cnSmallNum(m[3]));
      if (date) out.push({ idx: m.index, raw: m[0], date: date });
    }
    return out;
  }
  function parseDate(s) {
    var found = findDates(s);
    return found.length ? found[0].date : '';
  }
  function labeledDatesInText(text, labels) {
    var t = cleanText(text);
    var found = [];
    labels.forEach(function (label) {
      var re = new RegExp(labelPattern(label) + '[\\s　]*[：:]?[\\s　]*(?:\\n[\\s　]*)?([^\\n]{0,40})', 'g');
      var m;
      while ((m = re.exec(t)) !== null) {
        var d = parseDate(m[1]);
        if (d) found.push({ idx: m.index, date: d });
      }
    });
    found.sort(function (a, b) { return a.idx - b.idx; });
    return found;
  }
  /* 标签后日期：takeLast=true 取最后一个带标签的合理日期（落款在签名处） */
  function labeledDate(text, tables, labels, takeLast) {
    var fromTable = tableValue(tables, labels);
    var d0 = parseDate(fromTable);
    if (d0 && !takeLast) return d0;
    var found = labeledDatesInText(text, labels);
    if (found.length) return takeLast ? found[found.length - 1].date : found[0].date;
    return d0 || '';
  }
  /* 落款兜底：封面底部检测单位名下一行常是无标签日期（中文数字居多）。
     只认封面区内独立成行/成格的日期，优先检测单位名之后的第一个，
     且不等于检测日期；报告编号等数字串不是独立日期行，不会误取。 */
  function coverStandaloneDate(text, testDate) {
    var lines = coverZone(text).split('\n');
    var candidates = [];
    var lastUnitLine = -1;
    var prevNonEmpty = '';
    lines.forEach(function (line, li) {
      var trimmed = line.replace(/^[\s　]+|[\s　]+$/g, '');
      if (!trimmed) return;
      if (trimmed.length <= 40 && !/委托/.test(trimmed) &&
          /(有限公司|检测中心|鉴定中心|研究院|研究所|检测站)/.test(trimmed)) {
        lastUnitLine = li;
      }
      var stripped = trimmed.replace(/[\s　]/g, '');
      var dates = findDates(stripped);
      if (dates.length === 1 && dates[0].raw.replace(/[\s　]/g, '') === stripped) {
        var prevLabel = normLabel(prevNonEmpty);
        var prevIsDateLabel = ['检测日期', '现场检测日期', '检查日期', '委托日期']
          .map(normLabel).indexOf(prevLabel) >= 0;
        if (!prevIsDateLabel && dates[0].date !== testDate) {
          candidates.push({ line: li, date: dates[0].date });
        }
      }
      prevNonEmpty = trimmed;
    });
    if (!candidates.length) return '';
    for (var i = 0; i < candidates.length; i++) {
      if (candidates[i].line > lastUnitLine && lastUnitLine >= 0) return candidates[i].date;
    }
    return candidates[candidates.length - 1].date;
  }

  function fileBaseName(path) {
    var name = String(path || '').split(/[\\/]/).pop() || '';
    return name.replace(/\.(docx?|DOCX?)$/, '');
  }

  /* input: {fileName, text, tables} → {report, project, place, item, unit, person, testDate, signDate, missing:[key]} */
  function extractReport(input) {
    input = input || {};
    var text = input.text || '';
    var tables = input.tables || [];

    /* 封面优先：先取首页封面区标签值，基本情况表/正文作兜底 */
    var project = cleanValue(coverValue(text, ['工程名称', '项目名称'])) ||
      cleanValue(tableValue(tables, ['工程名称', '项目名称'])) ||
      cleanValue(textValue(text, ['工程名称', '项目名称']));

    var placeLabels = ['工程地点', '项目地点', '工程地址', '项目地址'];
    var place = cleanValue(coverValue(text, placeLabels)) ||
      cleanValue(tableValue(tables, placeLabels)) ||
      cleanValue(textValue(text, placeLabels));

    var itemLabels = ['鉴定项目', '检测项目', '鉴定类别', '检测类别'];
    var item = cleanValue(coverValue(text, itemLabels)) ||
      cleanValue(tableValue(tables, itemLabels)) ||
      cleanValue(textValue(text, itemLabels));

    var unit = '';
    var unitCandidates = [
      coverValue(text, ['委托单位']),          /* 封面“委托单位：…”/“委托单位（个人）：…” */
      tableValue(tables, ['委托单位']),        /* 基本情况表 */
      textValue(text, ['委托单位']),
      textValue(text, ['委托方'])
    ];
    for (var i = 0; i < unitCandidates.length; i++) {
      var uv = cleanValue(unitCandidates[i]);
      if (looksLikeName(uv)) { unit = uv; break; }
    }

    var person = '';
    var personCandidates = [
      tableValue(tables, ['委托人', '委托方']),
      textValue(text, ['委托人'])
    ];
    for (var j = 0; j < personCandidates.length; j++) {
      var pv = cleanValue(personCandidates[j]);
      if (looksLikeName(pv)) { person = pv; break; }
    }

    /* 检测日期封面优先；落款先认带标签的（取签名处最后一个），
       无标签时兜底封面底部检测单位名下的独立日期行 */
    var testLabels = ['现场检测日期', '检测日期', '检查日期'];
    var coverTest = labeledDatesInText(coverZone(text), testLabels);
    var testDate = (coverTest.length ? coverTest[0].date : '') ||
      labeledDate(text, tables, testLabels, false);
    var signDate = labeledDate(text, tables, ['报告日期', '落款日期', '签发日期', '出具日期'], true) ||
      coverStandaloneDate(text, testDate);

    var row = {
      report: fileBaseName(input.fileName),
      project: project,
      place: place,
      item: item,
      unit: unit,
      person: person,
      testDate: testDate,
      signDate: signDate
    };
    row.missing = KEYS.filter(function (k) { return !row[k]; });
    return row;
  }

  function rowsToTSV(rows) {
    var lines = [HEADERS.join('\t')];
    (rows || []).forEach(function (r) {
      lines.push(KEYS.map(function (k) {
        return String(r[k] == null ? '' : r[k]).replace(/[\t\r\n]+/g, ' ');
      }).join('\t'));
    });
    return lines.join('\r\n');
  }

  /* ---- 最小 XLSX 生成（zip store + CRC32，inlineStr） ---- */
  var CRC_TABLE = null;
  function crc32(bytes) {
    if (!CRC_TABLE) {
      CRC_TABLE = [];
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
        CRC_TABLE[n] = c >>> 0;
      }
    }
    var crc = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }
  function utf8(str) {
    var out = [];
    for (var i = 0; i < str.length; i++) {
      var c = str.charCodeAt(i);
      if (c < 0x80) out.push(c);
      else if (c < 0x800) out.push(0xC0 | (c >> 6), 0x80 | (c & 0x3F));
      else if (c >= 0xD800 && c <= 0xDBFF && i + 1 < str.length) {
        var c2 = str.charCodeAt(++i);
        var cp = 0x10000 + ((c - 0xD800) << 10) + (c2 - 0xDC00);
        out.push(0xF0 | (cp >> 18), 0x80 | ((cp >> 12) & 0x3F), 0x80 | ((cp >> 6) & 0x3F), 0x80 | (cp & 0x3F));
      } else out.push(0xE0 | (c >> 12), 0x80 | ((c >> 6) & 0x3F), 0x80 | (c & 0x3F));
    }
    return out;
  }
  function escXml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  }
  function colLetter(n) { /* 1->A */
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function sheetXml(rows) {
    var widths = [38, 46, 44, 22, 26, 18, 14, 16];
    var cols = widths.map(function (w, i) {
      return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
    }).join('');
    function rowXml(rIdx, values, isHeader) {
      var cells = values.map(function (v, ci) {
        var ref = colLetter(ci + 1) + rIdx;
        var style = isHeader ? ' s="1"' : '';
        return '<c r="' + ref + '" t="inlineStr"' + style + '><is><t xml:space="preserve">' +
          escXml(v) + '</t></is></c>';
      }).join('');
      return '<row r="' + rIdx + '">' + cells + '</row>';
    }
    var body = rowXml(1, HEADERS, true);
    (rows || []).forEach(function (r, i) {
      body += rowXml(i + 2, KEYS.map(function (k) { return r[k] == null ? '' : r[k]; }), false);
    });
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      '<cols>' + cols + '</cols><sheetData>' + body + '</sheetData></worksheet>';
  }

  function buildXlsx(rows) {
    var files = [
      ['[Content_Types].xml',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
      ['_rels/.rels',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="报告汇总" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="2"><font><sz val="11"/><name val="微软雅黑"/></font>' +
        '<font><b/><sz val="11"/><name val="微软雅黑"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border/></borders>' +
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellXfs></styleSheet>'],
      ['xl/worksheets/sheet1.xml', sheetXml(rows)]
    ];

    var out = [], central = [];
    function push16(v) { out.push(v & 0xFF, (v >> 8) & 0xFF); }
    function push32(v) { out.push(v & 0xFF, (v >> 8) & 0xFF, (v >> 16) & 0xFF, (v >> 24) & 0xFF); }
    files.forEach(function (f) {
      var nameBytes = utf8(f[0]);
      var data = utf8(f[1]);
      var crc = crc32(data);
      var offset = out.length;
      push32(0x04034b50); push16(20); push16(0x0800); push16(0); /* UTF-8 flag, store */
      push16(0); push16(0x21); /* time, date 1980-01-01 */
      push32(crc); push32(data.length); push32(data.length);
      push16(nameBytes.length); push16(0);
      nameBytes.forEach(function (b) { out.push(b); });
      data.forEach(function (b) { out.push(b); });
      central.push({ name: nameBytes, crc: crc, size: data.length, offset: offset });
    });
    var centralStart = out.length;
    central.forEach(function (c) {
      push32(0x02014b50); push16(20); push16(20); push16(0x0800); push16(0);
      push16(0); push16(0x21);
      push32(c.crc); push32(c.size); push32(c.size);
      push16(c.name.length); push16(0); push16(0); push16(0); push16(0);
      push32(0); push32(c.offset);
      c.name.forEach(function (b) { out.push(b); });
    });
    var centralSize = out.length - centralStart;
    push32(0x06054b50); push16(0); push16(0);
    push16(central.length); push16(central.length);
    push32(centralSize); push32(centralStart); push16(0);
    return new Uint8Array(out);
  }

  var api = {
    HEADERS: HEADERS, KEYS: KEYS,
    normLabel: normLabel, cleanValue: cleanValue, looksLikeName: looksLikeName,
    tableValue: tableValue, textValue: textValue,
    coverZone: coverZone, coverValue: coverValue,
    parseDate: parseDate, findDates: findDates, labeledDate: labeledDate,
    coverStandaloneDate: coverStandaloneDate,
    fileBaseName: fileBaseName, extractReport: extractReport,
    rowsToTSV: rowsToTSV, buildXlsx: buildXlsx, crc32: crc32
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.WpsReport = api;
})(typeof window !== 'undefined' ? window : globalThis);
