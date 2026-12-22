/* 报告汇总提取规则 + XLSX 生成测试。
   样本：用户报告 docx（正文与表格由 python3 解包喂给提取函数）；
   变体：表格标签式、委托人存在、日期不同格式、声明句防误提。 */
'use strict';
const assert = require('assert');
const { execFileSync } = require('child_process');
const path = require('path');
const R = require('../addon/js/report.js');

let passed = 0;
function ok(name, fn) { fn(); passed++; console.log('ok - ' + name); }

ok('样本报告提取：工程名称/委托单位/检查日期/报告日期，委托人为空', () => {
  const sample = path.join(__dirname, '..', '..', 'user', 'files', '_____0_6sgu.docx');
  const py = [
    'import zipfile, xml.etree.ElementTree as ET, json, sys',
    "NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}",
    "W='{%s}'%NS['w']",
    'root=ET.fromstring(zipfile.ZipFile(sys.argv[1]).read("word/document.xml"))',
    "txt=lambda el:''.join(t.text or '' for t in el.iter(W+'t'))",
    "text='\\r'.join(txt(p) for p in root.iter(W+'p'))",
    'tables=[[[txt(c) for c in r.findall("w:tc",NS)] for r in t.findall("w:tr",NS)] for t in root.findall(".//w:tbl",NS)]',
    'print(json.dumps({"text":text,"tables":tables},ensure_ascii=False))',
  ].join('\n');
  const data = JSON.parse(execFileSync('python3', ['-c', py, sample], { encoding: 'utf8', maxBuffer: 1 << 24 }));
  const row = R.extractReport({ fileName: '_____0_6sgu.docx', text: data.text, tables: data.tables });
  assert.strictEqual(row.report, '_____0_6sgu');
  assert.strictEqual(row.project, '示例房屋安全性鉴定报告');
  assert.ok(row.place.indexOf('华兴西路') >= 0, '样本工程地点应从封面工程地址提取，实际：' + row.place);
  assert.ok(row.item.indexOf('安全性') >= 0, '样本鉴定项目应从封面鉴定类别提取，实际：' + row.item);
  assert.strictEqual(row.unit, '示例委托单位');
  assert.strictEqual(row.person, '', '样本无委托人字段应留空，不拿委托单位冒充');
  assert.strictEqual(row.testDate, '2026-10-19');
  assert.strictEqual(row.signDate, '2026-10-21');
  assert.deepStrictEqual(row.missing, ['person']);
});

ok('变体一：封面标签式 + 基本情况表委托人 + 斜杠日期', () => {
  const row = R.extractReport({
    fileName: 'C:\\报告\\某大厦鉴定报告.docx',
    text: '工程名称：某大厦安全性鉴定报告 工程地址：成都市某路1号 鉴定类别：房屋安全性鉴定 ' +
      '委托单位（个人）：张三 鉴定单位：某某鉴定有限公司 报告日期： 2026 年 10 月 21 日 ' +
      '报告声明：本报告复印件不够由鉴定委托人向鉴定公司申请加印。',
    tables: [[['委托人', '李四'], ['检测日期', '2026/10/19']]],
  });
  assert.strictEqual(row.report, '某大厦鉴定报告');
  assert.strictEqual(row.project, '某大厦安全性鉴定报告');
  assert.strictEqual(row.place, '成都市某路1号', '工程地址同义词应提取为工程地点');
  assert.strictEqual(row.item, '房屋安全性鉴定', '鉴定类别同义词应提取为鉴定项目');
  assert.strictEqual(row.unit, '张三');
  assert.strictEqual(row.person, '李四', '声明句里的委托人不得误提');
  assert.strictEqual(row.testDate, '2026-10-19');
  assert.strictEqual(row.signDate, '2026-10-21');
  assert.deepStrictEqual(row.missing, []);
});

ok('变体二：纯表格标签 + 点号/横线日期 + 落款取最后一个', () => {
  const row = R.extractReport({
    fileName: '厂房检测.doc',
    text: '现场检测日期 2026.10.5\n签发日期：2026-11-1\n（签名）落款日期：2026年11月2日',
    tables: [[
      ['项 目 名 称', '某厂房结构检测'],
      ['委托单位', '某某制造有限公司', '委托人', '王五'],
    ]],
  });
  assert.strictEqual(row.project, '某厂房结构检测');
  assert.strictEqual(row.unit, '某某制造有限公司');
  assert.strictEqual(row.person, '王五');
  assert.strictEqual(row.testDate, '2026-10-05');
  assert.strictEqual(row.signDate, '2026-11-02');
});

ok('变体三：不详视为缺项、非法日期不采、标签空格冒号容忍', () => {
  const row = R.extractReport({
    fileName: 'x.docx',
    text: '工程名称 ： 某仓库鉴定\n委托单位：不详\n检测日期：2026年13月40日\n报告日期：2026年2月30日',
    tables: [],
  });
  assert.strictEqual(row.project, '某仓库鉴定');
  assert.strictEqual(row.unit, '');
  assert.strictEqual(row.testDate, '');
  assert.strictEqual(row.signDate, '');
  assert.ok(row.missing.includes('unit') && row.missing.includes('testDate'));
});

ok('日期归一化四种格式', () => {
  assert.strictEqual(R.parseDate('2026年10月19日'), '2026-10-19');
  assert.strictEqual(R.parseDate('2026-10-19'), '2026-10-19');
  assert.strictEqual(R.parseDate('2026/10/9'), '2026-10-09');
  assert.strictEqual(R.parseDate('2026.10.19'), '2026-10-19');
  assert.strictEqual(R.parseDate('无日期'), '');
});

ok('截图封面样例：封面大表格标签 + 底部中文数字落款日期', () => {
  const coverTable = [
    ['报告编号：', 'QJ202617602150039'],
    ['工程名称：', '示例锅炉房'],
    ['工程地点：', '示例县示例镇示例公司院内'],
    ['鉴定项目：', '房屋危险性鉴定'],
    ['委托单位：', '示例粮库有限公司'],
    ['检测日期：', '2026年12月20日'],
    ['示例检测有限公司'],
    ['二0二六年十二月二十二日'],
  ];
  /* 正文为封面大表格拍平后的样子，之后基本情况表有同名标签不同值，不得覆盖封面 */
  const text = [
    '示例检测有限公司检测报告', '报告编号：QJ202617602150039',
    '鉴定报告', '报告编号：', 'QJ202617602150039', '扫码查询真伪',
    '工程名称：', '示例锅炉房',
    '工程地点：', '示例县示例镇示例公司院内',
    '鉴定项目：', '房屋危险性鉴定',
    '委托单位：', '示例粮库有限公司',
    '检测日期：', '2026年12月20日',
    '示例检测有限公司',
    '二0二六年十二月二十二日',
    '基本情况', '工程名称：基本情况表里的旧名称', '委托单位：基本情况表里的旧单位',
    '检查日期：2026年12月18日',
  ].join('\n');
  const basicTable = [['工程名称', '基本情况表里的旧名称'], ['委托单位', '基本情况表里的旧单位'], ['检查日期', '2026年12月18日']];
  const row = R.extractReport({ fileName: '示例锅炉房鉴定报告.docx', text, tables: [coverTable, basicTable] });
  assert.strictEqual(row.project, '示例锅炉房');
  assert.strictEqual(row.place, '示例县示例镇示例公司院内');
  assert.strictEqual(row.item, '房屋危险性鉴定');
  assert.strictEqual(row.unit, '示例粮库有限公司');
  assert.strictEqual(row.person, '', '封面无委托人应留空，不编造');
  assert.strictEqual(row.testDate, '2026-12-20');
  assert.strictEqual(row.signDate, '2026-12-22', '无标签中文落款日期应从封面底部兜底提取');
});

ok('中文数字日期解析：二〇/二0/二零、十月、二十日、三十一日、混排、非法不采', () => {
  assert.strictEqual(R.parseDate('二〇二六年十二月二十二日'), '2026-12-22');
  assert.strictEqual(R.parseDate('二0二六年十二月二十二日'), '2026-12-22');
  assert.strictEqual(R.parseDate('二零二六年十月二十日'), '2026-10-20');
  assert.strictEqual(R.parseDate('二〇二六年一月三十一日'), '2026-01-31');
  assert.strictEqual(R.parseDate('二零二六年12月22日'), '2026-12-22', '中文年+阿拉伯月日混排');
  assert.strictEqual(R.parseDate('2026年十二月二十二日'), '2026-12-22', '阿拉伯年+中文月日混排');
  assert.strictEqual(R.parseDate('二〇二六年十三月一日'), '', '十三月非法不采');
  assert.strictEqual(R.parseDate('二〇二六年二月三十日'), '', '2月30日非法不采');
  assert.strictEqual(R.parseDate('QJ202617602150039'), '', '报告编号数字串不得误作日期');
});

ok('落款有标签时以标签为准，不被封面独立日期覆盖', () => {
  const row = R.extractReport({
    fileName: 'x.docx',
    text: '工程名称：某楼鉴定\n委托单位：某某公司\n检测日期：2026年12月20日\n' +
      '某某检测有限公司\n二〇二六年十二月二十二日\n报告日期：2026年12月25日',
    tables: [],
  });
  assert.strictEqual(row.testDate, '2026-12-20');
  assert.strictEqual(row.signDate, '2026-12-25');
});

ok('XLSX 生成：zip 结构、表头加粗、数据行、CRC 校验', () => {
  const rows = [
    { report: '报告甲', project: '项目<一>&', unit: '某某公司', person: '张三', testDate: '2026-10-19', signDate: '2026-10-21' },
    { report: '报告乙', project: '', unit: '', person: '', testDate: '', signDate: '' },
  ];
  const bytes = R.buildXlsx(rows);
  assert.strictEqual(bytes[0], 0x50); assert.strictEqual(bytes[1], 0x4B); /* PK */
  /* 解析本地文件头（store 无压缩）取出各文件 */
  const files = {};
  let off = 0;
  const u16 = o => bytes[o] | (bytes[o + 1] << 8);
  const u32 = o => (bytes[o] | (bytes[o + 1] << 8) | (bytes[o + 2] << 16) | (bytes[o + 3] << 24)) >>> 0;
  while (u32(off) === 0x04034b50) {
    const crc = u32(off + 14), size = u32(off + 18);
    const nameLen = u16(off + 26), extraLen = u16(off + 28);
    const name = Buffer.from(bytes.slice(off + 30, off + 30 + nameLen)).toString('utf8');
    const data = bytes.slice(off + 30 + nameLen + extraLen, off + 30 + nameLen + extraLen + size);
    assert.strictEqual(R.crc32(data), crc, name + ' CRC 应一致');
    files[name] = Buffer.from(data).toString('utf8');
    off += 30 + nameLen + extraLen + size;
  }
  assert.ok(files['[Content_Types].xml'].includes('sheet1.xml'));
  assert.ok(files['xl/workbook.xml'].includes('报告汇总'));
  const sheet = files['xl/worksheets/sheet1.xml'];
  R.HEADERS.forEach(h => assert.ok(sheet.includes(h), '表头缺 ' + h));
  assert.ok(sheet.includes('s="1"'), '表头应带加粗样式');
  assert.ok(files['xl/styles.xml'].includes('<b/>'), '样式应含加粗字体');
  assert.ok(sheet.includes('报告甲') && sheet.includes('项目&lt;一&gt;&amp;'), '数据与 XML 转义');
  assert.ok(sheet.includes('2026-10-19') && sheet.includes('2026-10-21'));
  assert.ok(sheet.includes('报告乙'));
  assert.ok(sheet.includes('customWidth="1"'), '应预设列宽');
  assert.ok(sheet.includes('state="frozen"'), '应冻结表头行');
});

ok('TSV 复制含表头、一行一份', () => {
  const tsv = R.rowsToTSV([{ report: 'a', project: 'p', unit: 'u', person: '', testDate: '2026-01-01', signDate: '' }]);
  const lines = tsv.split('\r\n');
  assert.strictEqual(lines[0], R.HEADERS.join('\t'));
  assert.strictEqual(lines[1], 'a\tp\t\t\tu\t\t2026-01-01\t');
});

console.log(passed + ' report tests passed');
