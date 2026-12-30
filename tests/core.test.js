'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../src/core/core.js');

test('默认参数与参考截图一致', () => {
  const d = C.defaultParams();
  assert.deepEqual(d.margins, { top: 3.7, bottom: 3.5, left: 2.8, right: 2.6, header: 1.5, footer: 2.5 });
  assert.equal(d.standardGrid, false);
  assert.equal(d.fixSemicolon, false);
  assert.equal(d.sealCenter, false);
  assert.deepEqual(d.fonts.mainTitle, { font: '方正小标宋简体', size: 22, bold: false, lineHeight: 32, indent: 0 });
  assert.deepEqual(d.fonts.h1, { font: '黑体', size: 16, bold: false, lineHeight: 28, indent: 2 });
  assert.deepEqual(d.fonts.h2, { font: '楷体_GB2312', size: 16, bold: false, lineHeight: 28, indent: 2 });
  assert.deepEqual(d.fonts.h3, { font: '仿宋_GB2312', size: 16, bold: true, lineHeight: 28, indent: 2 });
  assert.deepEqual(d.fonts.body, { font: '仿宋_GB2312', size: 16, bold: false, lineHeight: 28, indent: 2 });
  assert.deepEqual(d.fonts.pageNumber, { font: '宋体', size: 14, bold: false });
  assert.equal(d.latinFont, 'Times New Roman');
  assert.deepEqual(d.keywords, { shi: 'whole', yao: 'whole', di: 'none' });
  assert.deepEqual(d.pageNumber, { enabled: true, align: 'oddEven', leftSymbol: '—', rightSymbol: '—' });
  assert.deepEqual(d.cleanup, { aiSymbols: true, spaces: true, latinFont: true });
});

test('参数规范化：缺省合并、越界钳制、非法值回退', () => {
  const p = C.normalizeParams({
    margins: { top: 99, left: -3 },
    fonts: { body: { font: '', size: 999, bold: 'true' }, pageNumber: { font: '宋体' } },
    keywords: { shi: 'keyword', di: 'bogus' },
    pageNumber: { align: 'wat', leftSymbol: '' },
    cleanup: { spaces: '否' }
  });
  assert.equal(p.margins.top, 15);
  assert.equal(p.margins.left, 0);
  assert.equal(p.margins.bottom, 3.5);
  assert.equal(p.fonts.body.font, '仿宋_GB2312');
  assert.equal(p.fonts.body.size, 72);
  assert.equal(p.fonts.body.bold, true);
  assert.equal(p.fonts.body.lineHeight, 28);
  assert.equal(p.fonts.pageNumber.size, 14);
  assert.equal(p.keywords.shi, 'keyword');
  assert.equal(p.keywords.di, 'none');
  assert.equal(p.pageNumber.align, 'oddEven');
  assert.equal(p.pageNumber.leftSymbol, '');
  assert.equal(p.cleanup.spaces, false);
  assert.equal(C.normalizeParams(null).margins.top, 3.7);
});

test('模板管理：新建 / 切换 / 重命名 / 删除 / 系统默认保护', () => {
  let st = C.defaultState();
  assert.deepEqual(C.templateNames(st), ['系统默认']);
  assert.equal(C.getActiveParams(st).margins.top, 3.7);

  const p = C.defaultParams();
  p.margins.top = 3.0;
  p.fonts.body.font = '仿宋';
  C.upsertTemplate(st, '我的公文', p);
  assert.equal(st.current, '我的公文');
  assert.deepEqual(C.templateNames(st), ['系统默认', '我的公文']);
  assert.equal(C.getActiveParams(st).margins.top, 3.0);

  assert.throws(() => C.upsertTemplate(st, '系统默认', p));
  assert.throws(() => C.deleteTemplate(st, '系统默认'));

  C.renameTemplate(st, '我的公文', '市委公文');
  assert.equal(st.current, '市委公文');
  assert.ok(st.custom['市委公文']);
  assert.ok(!st.custom['我的公文']);

  C.upsertTemplate(st, '第二套', p);
  st.current = '第二套';
  C.deleteTemplate(st, '第二套');
  assert.equal(st.current, '系统默认');
  assert.equal(C.getActiveParams(st).margins.top, 3.7);

  st = C.normalizeState({ current: '不存在的模板', custom: { '系统默认': p, A: p } });
  assert.equal(st.current, '系统默认');
  assert.ok(st.custom.A && !st.custom['系统默认']);
});

test('段落识别：完整公文', () => {
  const texts = [
    'XX市人民政府文件',
    'X政发〔2026〕1号',
    '关于进一步加强XX工作的通知',
    '各区县人民政府，市政府各部门：',
    '为深入贯彻落实有关精神，现将有关事项通知如下：',
    '一、总体要求',
    '（一）提高政治站位',
    '1. 加强组织领导',
    '一是强化责任落实。二是加强督促检查；',
    '（1）细化工作举措',
    '1.5亿元的专项资金要专款专用。',
    '特此通知。',
    'XX市人民政府办公室',
    '2026年12月30日'
  ];
  const roles = C.classify(texts);
  assert.deepEqual(roles, [
    'redOrg', 'redDocNo', 'mainTitle', 'addressee', 'body',
    'h1', 'h2', 'h3', 'body', 'h3', 'body',
    'body', 'signature', 'date'
  ]);
});

test('段落识别：无红头 & 空段落 & 选中快排不允许标题', () => {
  const texts = ['', '关于开展某项工作的报告', '', '省教育厅：', '现将有关情况报告如下：', '一、基本情况', '（一）主要成效', '2026年12月30日'];
  const roles = C.classify(texts);
  assert.deepEqual(roles, ['empty', 'mainTitle', 'empty', 'addressee', 'body', 'h1', 'h2', 'date']);

  // 选中快排：不允许识别主标题（首段是普通正文）
  const sel = ['这是正文第一段，不是标题。', '一、一级标题', '正文内容。'];
  const r2 = C.classify(sel, { allowTitle: false });
  assert.deepEqual(r2, ['body', 'h1', 'body']);

  // 多行居中标题
  const r3 = C.classify(['关于开展XX工作的通知', '（第二行）', '正文。'], { aligns: [1, 1, 3] });
  assert.equal(r3[0], 'mainTitle');
  assert.equal(r3[1], 'mainTitle');
  assert.equal(r3[2], 'body');
});

test('段落识别：签发人 / 附件 / 落款 / 印章居中不影响识别', () => {
  const roles = C.classify([
    'XX省人民政府办公厅',
    'X政办发〔2026〕8号',
    '签发人：李四',
    '关于印发XX方案的通知',
    '各市、县人民政府：',
    '现将《XX方案》印发给你们，请认真贯彻执行。',
    '附件：XX方案',
    'XX省人民政府办公厅',
    '2026年12月1日'
  ]);
  assert.deepEqual(roles, ['redOrg', 'redDocNo', 'redIssuer', 'mainTitle', 'addressee', 'body', 'attachment', 'signature', 'date']);
});

test('段落识别：简单正文（无标题）不会误判标题', () => {
  const roles = C.classify([
    '为做好年终总结工作，现将有关事项通知如下：',
    '一是要高度重视。',
    '二是要抓好落实。'
  ]);
  assert.equal(roles[0], 'body');
  assert.equal(roles[1], 'body');
  assert.equal(C.classify(['这是一句没有标点的普通文字'], { allowTitle: false })[0], 'body');
});

test('关键词加粗范围：整句 / 仅关键词 / 不加粗', () => {
  const text = '一是强化责任落实。二是加强督促检查；其他事项。三是做好总结。';
  const whole = C.findKeywordRanges(text, { shi: 'whole', yao: 'none', di: 'none' });
  assert.deepEqual(whole.map(r => text.slice(r.start, r.end)), ['一是强化责任落实。二是加强督促检查；', '三是做好总结。']);

  const kw = C.findKeywordRanges(text, { shi: 'keyword', yao: 'none', di: 'none' });
  assert.deepEqual(kw.map(r => text.slice(r.start, r.end)), ['一是', '二是', '三是']);
  assert.deepEqual(C.findKeywordRanges(text, { shi: 'none', yao: 'none', di: 'none' }), []);

  // 一要至十要
  const t2 = '一要抓好学习，二要抓好落实。其他内容。';
  const k2 = C.findKeywordRanges(t2, { shi: 'none', yao: 'whole', di: 'none' });
  assert.equal(t2.slice(k2[0].start, k2[0].end), '一要抓好学习，二要抓好落实。');

  // 第一至第十：第十一不匹配；整句模式
  const t3 = '第一，坚持问题导向。第十一，不在范围。第十，做好总结。';
  const k3 = C.findKeywordRanges(t3, { shi: 'none', yao: 'none', di: 'whole' });
  assert.deepEqual(k3.map(r => t3.slice(r.start, r.end)), ['第一，坚持问题导向。', '第十，做好总结。']);

  const k4 = C.findKeywordRanges('第一和第十一', { di: 'keyword' });
  assert.deepEqual(k4.map(r => '第一和第十一'.slice(r.start, r.end)), ['第一']);
});

test('清理规则：AI 符号与空格', () => {
  assert.equal(C.cleanText('# 标题 **加粗** --- 内容 A B　C', { aiSymbols: true, spaces: true }), '标题加粗内容ABC');
  assert.equal(C.cleanText('# 标题 * 内容', { aiSymbols: true, spaces: false }), ' 标题  内容');
  assert.equal(C.cleanText('A B　C', { aiSymbols: false, spaces: true }), 'ABC');
  assert.equal(C.cleanText('保留 # 和 * 以及 ---', { aiSymbols: false, spaces: false }), '保留 # 和 * 以及 ---');
});

test('红头识别与配置规范化', () => {
  assert.ok(C.isDocNo('X政发〔2026〕1号'));
  assert.ok(C.isDocNo('国办发[2026]12号'));
  assert.ok(!C.isDocNo('详见X政发〔2026〕1号文件。'));
  assert.ok(C.isOrganLine('XX市人民政府文件'));
  assert.ok(C.isOrganLine('中共XX市委办公室'));
  assert.ok(!C.isOrganLine('关于XX工作的通知'));
  assert.ok(C.isDateLine('2026年12月30日'));
  assert.ok(C.isDateLine('二〇二六年十二月三十日'));
  assert.ok(C.isDateLine('2026年12月'));

  const rh = C.normalizeRedhead({ organ: '  XX市人民政府文件  ', organSize: 48, blankAfterLine: 99, redLineEnabled: '否' });
  assert.equal(rh.organ, 'XX市人民政府文件');
  assert.equal(rh.organSize, 48);
  assert.equal(rh.blankAfterLine, 10);
  assert.equal(rh.redLineEnabled, false);
  assert.equal(rh.organFont, '方正小标宋简体');
});

test('红头默认值为可编辑示例；显式清空保持为空', () => {
  const d = C.defaultRedhead();
  assert.equal(d.organ, 'XX政府文件');
  assert.equal(d.docNo, 'XX政府〔2027〕XX号');
  assert.equal(d.issuer, 'XXX');
  // 占位示例应能被识别为红头要素（用于「自动红头」二次执行幂等）
  assert.ok(C.isDocNo(d.docNo));
  assert.ok(C.isOrganLine(d.organ));
  assert.ok(C.isIssuerLine('签发人：XXX'));

  // undefined → 示例默认值；显式空串 → 保持为空（用户清空）
  const fromEmpty = C.normalizeRedhead({});
  assert.equal(fromEmpty.organ, 'XX政府文件');
  assert.equal(fromEmpty.docNo, 'XX政府〔2027〕XX号');
  assert.equal(fromEmpty.issuer, 'XXX');
  const cleared = C.normalizeRedhead({ organ: '', docNo: '', issuer: '' });
  assert.equal(cleared.organ, '');
  assert.equal(cleared.docNo, '');
  assert.equal(cleared.issuer, '');
});

test('标题句内嵌正文的切分：句号或换行截止', () => {
  // 句号截止：标题含句号，后半句为正文
  const a = '（一）提高政治站位。各部门要切实加强领导。';
  const r1 = C.inlineHeadingSplit(a + '\r');
  assert.ok(r1);
  assert.equal(r1.headEnd, a.indexOf('。') + 1);
  assert.equal(a.slice(0, r1.headEnd), '（一）提高政治站位。');
  assert.equal(r1.bodyStart, a.indexOf('。') + 1);
  assert.equal(r1.bodyEnd, a.length);
  assert.equal(r1.bodyText, '各部门要切实加强领导。');

  // 手动换行截止（换行早于句号）
  const b = '（二）加强组织领导\u000b各部门主要负责同志要亲自抓。';
  const r2 = C.inlineHeadingSplit(b + '\r');
  assert.ok(r2);
  assert.equal(b.slice(0, r2.headEnd), '（二）加强组织领导');
  assert.equal(r2.bodyStart, b.indexOf('\u000b') + 1);
  assert.equal(r2.bodyText, '各部门主要负责同志要亲自抓。');

  // 整段都是标题（没有句号/换行）→ null（整段套标题字体）
  assert.equal(C.inlineHeadingSplit('一、总体要求\r'), null);
  // 句号后没有正文 → null
  assert.equal(C.inlineHeadingSplit('（三）强化保障。\r'), null);
  assert.equal(C.inlineHeadingSplit('（三）强化保障。  \r'), null);
  // 段末换行 → null
  assert.equal(C.inlineHeadingSplit('（四）落实责任\r'), null);
});

test('落款日期识别：占位、月日留空与真实公文文末落款', () => {
  ['2026年12月30日', '2026年12月', '2026年　月　日', '2026年月日', 'XXXX年X月X日', 'XX年XX月XX日', '2026年X月X日', '二〇二六年十二月三十日']
    .forEach(s => assert.ok(C.isDateLine(s), '应识别为日期: ' + s));
  ['2026年', '2026年12月30日召开会议', '详见2026年12月30日']
    .forEach(s => assert.ok(!C.isDateLine(s), '不应识别为日期: ' + s));

  // 真实公文文末：占位日期
  const r1 = C.classify(['关于XX工作的汇报', '县委、县政府：', '特此报告。', 'XX县退役军人事务局', 'XXXX年X月X日'], { allowTitle: true });
  assert.deepEqual(r1, ['mainTitle', 'addressee', 'body', 'signature', 'date']);

  // 真实公文文末：月日留空待填（全角空格）
  const r2 = C.classify(['关于XX事项的答复', 'LYX同志：', '综上，现将有关情况答复如下。', '鹿寨县退役军人事务局', '2026年　月　日'], { allowTitle: true });
  assert.deepEqual(r2, ['mainTitle', 'addressee', 'body', 'signature', 'date']);
});
