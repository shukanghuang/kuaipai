'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../src/core/core.js');
const { MockDoc, MockApp, makeSelection } = require('./mock-wps.js');

global.window = global;
global.SXCore = C;
delete require.cache[require.resolve('../src/wps/js/engine-wps.js')];
require('../src/wps/js/engine-wps.js');
const SXWps = global.SXWps;
const PT = 28.3464566929;

const SAMPLE = [
  { text: 'XX市人民政府文件' },
  { text: 'X政发〔2026〕1号' },
  { text: '关于进一步加强XX工作的通知', align: 1 },
  { text: '各区县人民政府，市政府各部门：' },
  { text: '为深入贯彻落实有关精神，现将有关事项通知如下：' },
  { text: '一、总体要求' },
  { text: '（一）提高政治站位' },
  { text: '1. 加强组织领导' },
  { text: '一是强化责任落实。二是加强督促检查；其他事项。' },
  { text: '表格里的文字', inTable: true },
  { text: 'XX市人民政府办公室' },
  { text: '2026年12月30日' }
];

function setup(texts, opts) {
  const doc = new MockDoc(texts || SAMPLE, opts);
  const app = new MockApp(doc);
  global.Application = app;
  return { doc, app };
}

test('一键排版：红头、主标题、各级标题、正文、落款样式正确', () => {
  const { doc, app } = setup();
  const state = C.defaultState();
  const res = SXWps.formatAll(doc, C.getActiveParams(state), state);
  assert.equal(res.ok, true, res.message);
  assert.deepEqual(app.undoRecords[0], ['start', '一键排版']);
  assert.deepEqual(app.undoRecords[1], ['end']);

  const P = doc.paras;

  // 红头
  assert.equal(P[0].font.Color, 255);
  assert.equal(P[0].font.NameFarEast, '方正小标宋简体');
  assert.equal(P[0].font.Size, 36);
  assert.equal(P[0].Format.Alignment, 1);
  assert.equal(P[1].font.NameFarEast, '仿宋_GB2312');
  assert.equal(P[1].font.Size, 16);
  assert.equal(P[1].Format.Alignment, 1);

  // 主标题
  assert.equal(P[2].font.NameFarEast, '方正小标宋简体');
  assert.equal(P[2].font.Size, 22);
  assert.equal(P[2].font.Bold, 0);
  assert.equal(P[2].font.Color, -16777216);
  assert.equal(P[2].Format.Alignment, 1);
  assert.equal(P[2].Format.LineSpacingRule, 4);
  assert.equal(P[2].Format.LineSpacing, 32);
  assert.equal(P[2].Format.FirstLineIndent, 0);

  // 主送机关
  assert.equal(P[3].font.NameFarEast, '楷体_GB2312');
  assert.equal(P[3].font.Size, 16);
  assert.equal(P[3].Format.FirstLineIndent, 0);

  // 正文 & 关键词加粗（默认 一是至十是 整句加粗）
  assert.equal(P[4].font.NameFarEast, '仿宋_GB2312');
  assert.equal(P[4].font.NameAscii, 'Times New Roman');
  assert.equal(P[4].font.Size, 16);
  assert.equal(P[4].Format.LineSpacing, 28);
  assert.equal(P[4].Format.CharacterUnitFirstLineIndent, 2);

  // 一级 黑体 / 二级 楷体 / 三级 仿宋加粗
  assert.equal(P[5].font.NameFarEast, '黑体');
  assert.equal(P[5].font.Bold, 0);
  assert.equal(P[5].Format.CharacterUnitFirstLineIndent, 2);
  assert.equal(P[6].font.NameFarEast, '楷体_GB2312');
  assert.equal(P[7].font.NameFarEast, '仿宋_GB2312');
  assert.equal(P[7].font.Bold, -1);

  // 关键词加粗：第 9 段（index 8）整句加粗，覆盖前两句，不覆盖"其他事项。"
  const start8 = doc.startOf(P[8]);
  const kwOps = doc.boldOps.filter(o => o.bold === -1);
  assert.equal(kwOps.length, 1);
  assert.equal(kwOps[0].start, start8);
  assert.equal(kwOps[0].end, start8 + '一是强化责任落实。二是加强督促检查；'.length);

  // 表格内段落保持原样
  assert.equal(P[9].font.Size, 10.5);
  assert.equal(P[9].font.NameFarEast, '宋体');
  assert.equal(P[9].Format.LineSpacing, 12);

  // 落款：署名与日期均为仿宋三号、右对齐、右空二字（w:ind right=640 twips = 2 字 × 16pt）
  assert.equal(P[10].Format.Alignment, 2);
  assert.equal(P[10].Format.RightIndent, 32);
  assert.equal(P[10].Format.FirstLineIndent, 0);
  assert.equal(P[10].Format.CharacterUnitFirstLineIndent, 0);
  assert.equal(P[10].font.NameFarEast, '仿宋_GB2312');
  assert.equal(P[10].font.Size, 16);
  assert.equal(P[11].Format.Alignment, 2);
  assert.equal(P[11].Format.RightIndent, 32);
  assert.equal(P[11].Format.FirstLineIndent, 0);
  assert.equal(P[11].Format.CharacterUnitFirstLineIndent, 0);
  assert.equal(P[11].font.NameFarEast, '仿宋_GB2312');
  assert.equal(P[11].font.Size, 16);
  assert.equal(P[11].Format.LineSpacing, 28);
});

test('一键排版：页面设置、页码与清理调用', () => {
  const { doc } = setup();
  const state = C.defaultState();
  const res = SXWps.formatAll(doc, C.getActiveParams(state), state);
  assert.equal(res.ok, true);

  const ps = doc.sections[0].PageSetup;
  assert.equal(ps.PaperSize, 7);
  assert.ok(Math.abs(ps.TopMargin - 3.7 * PT) < 0.01);
  assert.ok(Math.abs(ps.BottomMargin - 3.5 * PT) < 0.01);
  assert.ok(Math.abs(ps.LeftMargin - 2.8 * PT) < 0.01);
  assert.ok(Math.abs(ps.RightMargin - 2.6 * PT) < 0.01);
  assert.ok(Math.abs(ps.HeaderDistance - 1.5 * PT) < 0.01);
  assert.ok(Math.abs(ps.FooterDistance - 2.5 * PT) < 0.01);
  assert.equal(ps.LayoutMode, 2, '默认不开启标准网格时不应改动 LayoutMode');
  assert.equal(ps.OddAndEvenPagesHeaderFooter, true);

  // 清理：默认删除 # * --- 及半角/全角空格
  const finds = doc.findCalls.map(c => c.args[0]);
  for (const pat of ['#', '*', '-{2,}', ' ', '\u3000']) assert.ok(finds.includes(pat), '缺少清理规则 ' + pat);

  // 页码：奇偶不同；单页右对齐右缩进一字(14pt)，双页左对齐左缩进一字
  const odd = doc.sections[0].footers[0];
  const even = doc.sections[0].footers[2];
  assert.equal(odd.fieldsAdded, 1);
  assert.equal(even.fieldsAdded, 1);
  assert.ok(odd.text.includes('—') && odd.text.includes('1'));
  assert.equal(odd.pf.Alignment, 2);
  assert.equal(odd.pf.RightIndent, 14);
  assert.equal(odd.pf.LeftIndent, 0);
  assert.equal(even.pf.Alignment, 0);
  assert.equal(even.pf.LeftIndent, 14);
  assert.equal(even.pf.RightIndent, 0);
  assert.equal(odd.font.NameFarEast, '宋体');
  assert.equal(odd.font.Size, 14);
  // 对齐函数在 buildFooter 里通过 ft.Range.ParagraphFormat 返回的 footer.pf 对象
  assert.equal(odd.pf.Alignment, 2);
});

test('自定义参数：网格 22×28、关闭页码、关闭清理、印章居中、仅关键词加粗、不加拉丁字体', () => {
  const { doc } = setup();
  const state = C.defaultState();
  const p = C.defaultParams();
  p.standardGrid = true;
  p.sealCenter = true;
  p.cleanup = { aiSymbols: false, spaces: false, latinFont: false };
  p.pageNumber.enabled = false;
  p.keywords = { shi: 'none', yao: 'keyword', di: 'none' };
  p.fonts.body.font = '仿宋';
  state.custom['自定义'] = p;
  state.current = '自定义';

  const res = SXWps.formatAll(doc, C.getActiveParams(state), state);
  assert.equal(res.ok, true, res.message);

  const ps = doc.sections[0].PageSetup;
  assert.equal(ps.LayoutMode, 1);
  assert.equal(ps.LinesPage, 22);
  assert.equal(ps.CharsLine, 28);
  assert.equal(doc.findCalls.length, 0);
  assert.equal(doc.sections[0].footers[0].text, '');
  assert.equal(doc.paras[4].font.NameFarEast, '仿宋');
  assert.equal(doc.paras[4].font.NameAscii, '仿宋');
  // 印章居中：署名与日期居中、无右缩进
  assert.equal(doc.paras[10].Format.Alignment, 1);
  assert.equal(doc.paras[11].Format.Alignment, 1);
  assert.equal(doc.paras[11].Format.RightIndent, 0);
});

test('选中快排：只处理选中段落，不改页面设置与页码，首段不误判为主标题', () => {
  const texts = [
    '一、总则',
    '这是正文第一段，不是标题。',
    '（一）二级标题',
    '这是第二段正文，包含一要抓落实。',
    '2026年12月30日'
  ];
  const { doc, app } = setup(texts);
  makeSelection(app, doc, 2, 4);
  const state = C.defaultState();
  const res = SXWps.formatSelection(doc, C.getActiveParams(state), state);
  assert.equal(res.ok, true, res.message);

  // 第 1 段（未选中）不变
  assert.equal(doc.paras[0].font.Size, 10.5);
  assert.equal(doc.paras[0].font.NameFarEast, '宋体');
  // 选中首段按正文（不是主标题）
  assert.equal(doc.paras[1].font.NameFarEast, '仿宋_GB2312');
  assert.equal(doc.paras[1].font.Size, 16);
  assert.equal(doc.paras[1].Format.Alignment, 3);
  assert.equal(doc.paras[1].Format.CharacterUnitFirstLineIndent, 2);
  // 选中的二级标题
  assert.equal(doc.paras[2].font.NameFarEast, '楷体_GB2312');
  // 页面设置、页码均未改动
  const ps = doc.sections[0].PageSetup;
  assert.equal(ps.TopMargin, 72);
  assert.equal(ps.OddAndEvenPagesHeaderFooter, 0);
  assert.equal(doc.sections[0].footers[0].text, '');
  // 选区内清理调用带 sel 标记
  assert.ok(doc.findCalls.some(c => c.range === 'sel'));
  // 关键词加粗只在选区内生效
  assert.ok(doc.boldOps.some(o => o.bold === -1));
});

test('选中快排：未选中文字时提示', () => {
  const { doc, app } = setup();
  app.Selection.Type = 1;
  const res = SXWps.formatSelection(doc, C.defaultParams(), C.defaultState());
  assert.equal(res.ok, false);
  assert.match(res.message, /选中/);
});

test('选中快排：从文档开头选中时首段仍可识别为主标题', () => {
  const { doc, app } = setup(['关于XX工作的意见', '一、总体要求', '正文内容。']);
  makeSelection(app, doc, 1, 3);
  const res = SXWps.formatSelection(doc, C.defaultParams(), C.defaultState());
  assert.equal(res.ok, true);
  assert.equal(doc.paras[0].font.NameFarEast, '方正小标宋简体');
  assert.equal(doc.paras[0].font.Size, 22);
  assert.equal(doc.paras[0].Format.Alignment, 1);
});

test('红头：文首无红头时插入完整红头块，再次执行幂等', () => {
  const doc = new MockDoc(['关于XX工作的通知', '正文内容。']);
  const app = new MockApp(doc);
  global.Application = app;
  const state = C.defaultState();
  state.redhead = C.normalizeRedhead({
    organ: 'XX市人民政府文件', docNo: 'X政发〔2026〕1号', issuer: '张三',
    organSize: 36, organLine: 44, redLineEnabled: true, redLineWeight: 12, blankAfterLine: 2
  });
  const res = SXWps.applyRedhead(doc, state);
  assert.equal(res.ok, true, res.message);
  // 新增段落：机关、文号、签发人、红线、2空行 = 6
  assert.equal(doc.paras.length, 2 + 6);
  assert.equal(doc.paras[0].text, 'XX市人民政府文件');
  assert.equal(doc.paras[1].text, 'X政发〔2026〕1号');
  assert.equal(doc.paras[2].text, '签发人：张三');
  assert.equal(doc.paras[3].text, '');
  assert.equal(doc.paras[4].text, '');
  assert.equal(doc.paras[5].text, '');
  assert.equal(doc.paras[6].text, '关于XX工作的通知');
  // 样式
  assert.equal(doc.paras[0].font.Color, 255);
  assert.equal(doc.paras[0].font.NameFarEast, '方正小标宋简体');
  assert.equal(doc.paras[0].Format.Alignment, 1);
  assert.equal(doc.paras[1].font.NameFarEast, '仿宋_GB2312');
  assert.equal(doc.paras[1].font.Size, 16);
  assert.equal(doc.paras[1].Format.Alignment, 1);
  assert.equal(doc.paras[2].Format.Alignment, 2);
  // 红线段落带红色下边框
  assert.equal(doc.paras[3].Format.Borders.bottom.Color, 255);
  assert.equal(doc.paras[3].Format.Borders.bottom.LineWidth, 12);
  assert.equal(doc.paras[3].Format.Borders.bottom.LineStyle, 1);
  // 再次执行：识别已有红头，不再插入
  const res2 = SXWps.applyRedhead(doc, state);
  assert.equal(res2.ok, true, res2.message);
  assert.equal(doc.paras.length, 8);
});

test('红头：已有红头要素时就地套红（幂等，不插入）', () => {
  const doc = new MockDoc(['XX市人民政府文件', 'X政发〔2026〕1号', '', '关于XX工作的通知', '正文内容。']);
  const app = new MockApp(doc);
  global.Application = app;
  const state = C.defaultState();
  state.redhead = C.normalizeRedhead({ organ: 'XX市人民政府文件', docNo: 'X政发〔2026〕1号', redLineWeight: 18, blankAfterLine: 2 });
  const res = SXWps.applyRedhead(doc, state);
  assert.equal(res.ok, true, res.message);
  assert.equal(doc.paras.length, 5);
  assert.equal(doc.paras[0].font.Color, 255);
  assert.equal(doc.paras[0].Format.Alignment, 1);
  assert.equal(doc.paras[1].font.NameFarEast, '仿宋_GB2312');
  assert.equal(doc.paras[2].Format.Borders.bottom.Color, 255);
  assert.equal(doc.paras[2].Format.Borders.bottom.LineWidth, 18);
});

test('红头：未配置（机关标志与发文字号都清空）时返回 needConfig', () => {
  const { doc } = setup();
  const st = C.defaultState();
  st.redhead.organ = '';
  st.redhead.docNo = '';
  const res = SXWps.applyRedhead(doc, st);
  assert.equal(res.ok, false);
  assert.equal(res.needConfig, true);
  assert.equal(doc.paras.length, SAMPLE.length, '未配置时不应改动文档');
});

test('红头：默认示例可直接生成红头（XX政府文件 / XX政府〔2027〕XX号 / 签发人：XXX）且可编辑', () => {
  const doc = new MockDoc(['关于XX工作的通知', '正文内容。']);
  const app = new MockApp(doc);
  global.Application = app;
  const st = C.defaultState();
  assert.equal(st.redhead.organ, 'XX政府文件');
  assert.equal(st.redhead.docNo, 'XX政府〔2027〕XX号');
  assert.equal(st.redhead.issuer, 'XXX');
  const res = SXWps.applyRedhead(doc, st);
  assert.equal(res.ok, true, res.message);
  const texts = doc.paras.map(p => p.text);
  assert.ok(texts.includes('XX政府文件'), '生成机关标志示例');
  assert.ok(texts.includes('XX政府〔2027〕XX号'), '生成发文字号示例');
  assert.ok(texts.includes('签发人：XXX'), '生成签发人示例');
  // 修改示例文字后按修改后的内容生成
  const doc2 = new MockDoc(['关于XX工作的通知', '正文内容。']);
  global.Application = new MockApp(doc2);
  const st2 = C.defaultState();
  st2.redhead.organ = 'XX市人民政府文件';
  st2.redhead.docNo = 'X政发〔2026〕1号';
  st2.redhead.issuer = '';
  assert.equal(SXWps.applyRedhead(doc2, st2).ok, true);
  const t2 = doc2.paras.map(p => p.text);
  assert.ok(t2.includes('XX市人民政府文件'));
  assert.ok(t2.includes('X政发〔2026〕1号'));
  assert.ok(!t2.some(t => /签发人/.test(t)), '签发人留空则不生成');
  // 示例默认值下再次执行幂等（识别为已有红头，不重复插入）
  const before = doc.paras.length;
  const res2 = SXWps.applyRedhead(doc, st);
  assert.equal(res2.ok, true, res2.message);
  assert.equal(doc.paras.length, before, '默认示例红头二次执行不重复插入');
});

test('标题句内嵌正文：二级标题只把标题句套楷体，句号后正文恢复仿宋且关键词只加粗正文', () => {
  const para = '（一）提高政治站位。各部门要深刻认识这项工作的重要意义。';
  const doc = new MockDoc(['关于XX工作的通知', para, '（二）强化保障']);
  global.Application = new MockApp(doc);
  const st = C.defaultState();
  const res = SXWps.formatAll(doc, C.getActiveParams(st), st);
  assert.equal(res.ok, true, res.message);
  const p1 = doc.paras[1];
  const raw = para + '\r';
  const cut = raw.indexOf('。') + 1;
  const pStart = 0 + ('关于XX工作的通知'.length + 1) + 0; // 首段 '关于XX工作的通知' + '\r'
  assert.equal(p1.Range.Start, pStart);
  // 整段先按标题套楷体
  assert.equal(p1.font.NameFarEast, '楷体_GB2312');
  // 句号后的正文子区间被显式改回仿宋
  const bodyOps = doc.fontOps.filter(o => o.start === pStart + cut && o.end === pStart + raw.length - 1);
  const fonts = bodyOps.filter(o => o.prop === 'NameFarEast').map(o => o.value);
  assert.ok(fonts.includes('仿宋_GB2312'), '句号后正文 NameFarEast=仿宋_GB2312，实际: ' + JSON.stringify(fonts));
  assert.ok(bodyOps.some(o => o.prop === 'NameAscii' && o.value === 'Times New Roman'));
  assert.ok(bodyOps.some(o => o.prop === 'Bold' && o.value === 0), '正文不加粗');
  // 标题句本身没有被改成仿宋
  assert.ok(!doc.fontOps.some(o => o.prop === 'NameFarEast' && o.start === pStart + 0 && o.value === '仿宋_GB2312'));
  // 独立的二级标题（整段为标题）不产生正文覆盖
  const p2 = doc.paras[2];
  const p2Start = p1.Range.Start === 0 ? 0 : pStart + raw.length;
  assert.equal(p2.Range.Start, p2Start);
  assert.equal(p2.font.NameFarEast, '楷体_GB2312');
  assert.equal(doc.fontOps.filter(o => o.start >= p2Start && o.end <= p2Start + 20 && o.prop === 'NameFarEast').length, 0, '整段标题不产生正文字体覆盖');
});

test('标题句内嵌正文：手动换行截止 + 三级标题句号后正文取消加粗并按整句加粗关键词', () => {
  const paraA = '（一）加强组织领导\u000b各部门主要负责同志要亲自抓。';
  const paraB = '1. 落实责任。一是明确分工。二是加强督查。';
  const doc = new MockDoc(['关于XX工作的通知', paraA, paraB]);
  global.Application = new MockApp(doc);
  const st = C.defaultState();
  const res = SXWps.formatAll(doc, C.getActiveParams(st), st);
  assert.equal(res.ok, true, res.message);

  // 手动换行：标题只到换行前；换行后的正文恢复仿宋
  const p1 = doc.paras[1];
  const rawA = paraA + '\r';
  const brk = rawA.indexOf('\u000b');
  assert.equal(p1.font.NameFarEast, '楷体_GB2312');
  const startA = '关于XX工作的通知'.length + 1;
  const opsA = doc.fontOps.filter(o => o.start === startA + brk + 1 && o.end === startA + rawA.length - 1);
  assert.ok(opsA.some(o => o.prop === 'NameFarEast' && o.value === '仿宋_GB2312'), '换行后正文改回仿宋');
  assert.ok(!doc.fontOps.some(o => o.prop === 'NameFarEast' && o.start === startA && o.value === '仿宋_GB2312'), '标题（换行前）保持楷体');

  // 三级标题：标题句保持加粗，句号后正文取消加粗；关键词整句加粗只作用于句号后的正文
  const p2 = doc.paras[2];
  const rawB = paraB + '\r';
  const startB = startA + rawA.length;
  const cutB = rawB.indexOf('。') + 1;
  assert.equal(p2.Range.Start, startB);
  assert.equal(p2.font.NameFarEast, '仿宋_GB2312');
  assert.equal(p2.font.Bold, -1, '整段先套三级标题加粗');
  const bodyB = doc.fontOps.filter(o => o.start === startB + cutB && o.end === startB + rawB.length - 1);
  assert.ok(bodyB.some(o => o.prop === 'Bold' && o.value === 0), '句号后正文取消加粗');
  // 关键词加粗：正文 '一是明确分工。二是加强督查。' 整句连续，合并为一个加粗区间
  const bodyText = '一是明确分工。二是加强督查。';
  const bStart = startB + cutB;
  assert.ok(doc.boldOps.some(o => o.start === bStart && o.end === bStart + bodyText.length && o.bold === -1),
    '正文整句加粗区间正确，实际 boldOps: ' + JSON.stringify(doc.boldOps));
  // 标题句不参与关键词加粗
  assert.ok(!doc.boldOps.some(o => o.start >= startB && o.start < startB + cutB && o.end <= startB + cutB), '标题句内不加粗');
});


test('红头：先插入红头后一键排版，标题识别从红头之后开始', () => {
  const doc = new MockDoc(['关于XX工作的通知', '正文内容。']);
  const app = new MockApp(doc);
  global.Application = app;
  const state = C.defaultState();
  state.redhead = C.normalizeRedhead({ organ: 'XX市人民政府文件', docNo: 'X政发〔2026〕1号', blankAfterLine: 2 });
  assert.equal(SXWps.applyRedhead(doc, state).ok, true);
  const res = SXWps.formatAll(doc, C.getActiveParams(state), state);
  assert.equal(res.ok, true, res.message);
  const titleIdx = doc.paras.findIndex(p => p.text === '关于XX工作的通知');
  assert.equal(doc.paras[titleIdx].font.Size, 22);
  assert.equal(doc.paras[titleIdx].font.NameFarEast, '方正小标宋简体');
});

test('落款：占位日期与待填日期均按落款排版（仿宋三号、右对齐、右空二字、无首行缩进）', () => {
  const mk = (sig, date) => {
    const doc = new MockDoc(['关于XX工作的汇报', '县委、县政府：', '特此报告。', sig, date]);
    global.Application = new MockApp(doc);
    const st = C.defaultState();
    const res = SXWps.formatAll(doc, C.getActiveParams(st), st);
    assert.equal(res.ok, true, res.message);
    return doc;
  };
  for (const date of ['XXXX年X月X日', '2026年　月　日', '2026年月日', '2026年12月30日']) {
    const doc = mk('XX县退役军人事务局', date);
    const sig = doc.paras[3], dt = doc.paras[4];
    assert.equal(sig.font.NameFarEast, '仿宋_GB2312', '署名仿宋');
    assert.equal(sig.font.Size, 16);
    assert.equal(sig.Format.Alignment, 2, '署名右对齐');
    assert.equal(sig.Format.RightIndent, 32, '署名右空二字');
    assert.equal(sig.Format.CharacterUnitFirstLineIndent, 0, '署名无首行缩进');
    assert.equal(dt.font.NameFarEast, '仿宋_GB2312', '日期仿宋');
    assert.equal(dt.font.Size, 16);
    assert.equal(dt.Format.Alignment, 2, '日期右对齐: ' + date);
    assert.equal(dt.Format.RightIndent, 32, '日期右空二字: ' + date);
    assert.equal(dt.Format.CharacterUnitFirstLineIndent, 0, '日期无首行缩进: ' + date);
    assert.equal(dt.Format.LineSpacing, 28);
  }
  // 正文段落仍是正文格式：两端对齐 + 首行缩进 2 字符
  const doc = mk('XX县退役军人事务局', 'XXXX年X月X日');
  assert.equal(doc.paras[2].Format.Alignment, 3);
  assert.equal(doc.paras[2].Format.CharacterUnitFirstLineIndent, 2);
});
