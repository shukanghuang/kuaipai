/*
 * core.js —— 快排助手 · 纯逻辑内核（不依赖宿主环境，可在浏览器 / WPS / Word / Node 中运行）
 *
 * 包含：
 *   1. 默认参数模板（严格对应参考截图「一键排版自定义参数设置」中的系统默认值）
 *   2. 参数规范化 / 模板存储（新增、保存、重命名、删除、切换）
 *   3. 段落角色识别（红头 / 主标题 / 一至三级标题 / 正文 / 主送机关 / 落款 / 日期 / 附件）
 *   4. 关键词加粗范围计算（一是至十是 / 一要至十要 / 第一至第十）
 *   5. 清理规则（AI 符号、空格）
 *   6. 红头识别与配置
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  if (root) root.SXCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  /* ------------------------------------------------------------------ *
   * 常量
   * ------------------------------------------------------------------ */

  // 中文字号 → 磅值
  var SIZES = {
    '初号': 42, '小初': 36, '一号': 26, '小一': 24, '二号': 22, '小二': 18,
    '三号': 16, '小三': 15, '四号': 14, '小四': 12, '五号': 10.5, '小五': 9
  };
  var SIZE_OPTIONS = ['初号', '小初', '一号', '小一', '二号', '小二', '三号', '小三', '四号', '小四', '五号', '小五'];
  var FONT_OPTIONS = [
    '方正小标宋简体', '方正小标宋_GBK', '黑体', '楷体_GB2312', '楷体', '仿宋_GB2312', '仿宋',
    '宋体', '微软雅黑', '方正仿宋_GBK', '华文中宋', 'Times New Roman', 'Arial'
  ];

  var ROLE_DEFS = [
    { key: 'mainTitle', label: '主标题' },
    { key: 'h1', label: '一级标题' },
    { key: 'h2', label: '二级标题' },
    { key: 'h3', label: '三级标题' },
    { key: 'body', label: '正文' },
    { key: 'pageNumber', label: '页码字体' }
  ];

  // 关键词加粗规则：id → 匹配正则（顺序敏感：先长后短）
  var KEYWORD_DEFS = [
    { id: 'shi', label: '一是至十是', re: /十[一二三四五六七八九]?是|[一二三四五六七八九]是/g, test: /(?:十[一二三四五六七八九]?|[一二三四五六七八九])是/ },
    { id: 'yao', label: '一要至十要', re: /十[一二三四五六七八九]?要|[一二三四五六七八九]要/g, test: /(?:十[一二三四五六七八九]?|[一二三四五六七八九])要/ },
    { id: 'di', label: '第一至第十', re: /第十(?![一二三四五六七八九])|第[一二三四五六七八九]/g, test: /第十(?![一二三四五六七八九])|第[一二三四五六七八九]/ }
  ];
  var KEYWORD_MODES = [
    { value: 'whole', label: '整句加粗' },
    { value: 'keyword', label: '仅关键词加粗' },
    { value: 'none', label: '不加粗' }
  ];

  var TEMPLATE_DEFAULT = '系统默认';

  /* ------------------------------------------------------------------ *
   * 默认参数（对照参考截图）
   * ------------------------------------------------------------------ */

  function defaultParams() {
    return {
      // 页边距参数（厘米）
      margins: { top: 3.7, bottom: 3.5, left: 2.8, right: 2.6, header: 1.5, footer: 2.5 },
      standardGrid: false,   // 标准网格设置（22×28）
      fixSemicolon: false,   // 修正分号（二是/三是前加分号）
      sealCenter: false,     // 落款加盖公章（印章居中）
      // 字体参数：size 为磅值，lineHeight 为固定行距（磅），indent 为首行缩进（字符）
      fonts: {
        mainTitle: { font: '方正小标宋简体', size: 22, bold: false, lineHeight: 32, indent: 0 },
        h1: { font: '黑体', size: 16, bold: false, lineHeight: 28, indent: 2 },
        h2: { font: '楷体_GB2312', size: 16, bold: false, lineHeight: 28, indent: 2 },
        h3: { font: '仿宋_GB2312', size: 16, bold: true, lineHeight: 28, indent: 2 },
        body: { font: '仿宋_GB2312', size: 16, bold: false, lineHeight: 28, indent: 2 },
        pageNumber: { font: '宋体', size: 14, bold: false }
      },
      latinFont: 'Times New Roman',
      // 关键词加粗：whole=整句加粗 keyword=仅关键词加粗 none=不加粗
      keywords: { shi: 'whole', yao: 'whole', di: 'none' },
      // 页码设置
      pageNumber: { enabled: true, align: 'oddEven', leftSymbol: '—', rightSymbol: '—' },
      // 清理选项
      cleanup: { aiSymbols: true, spaces: true, latinFont: true }
    };
  }

  function defaultRedhead() {
    return {
      organ: 'XX政府文件',            // 发文机关标志示例（红头设置中可直接修改）
      docNo: 'XX政府〔2027〕XX号',    // 发文字号示例（红头设置中可直接修改）
      issuer: 'XXX',                  // 签发人示例（可选；清空则不生成签发人）
      organFont: '方正小标宋简体',
      organSize: 36,             // 小初
      organLine: 44,             // 固定行距（磅）
      organSpacing: 0,           // 字间距（磅）
      organScale: 100,           // 横向缩放（%）
      docNoFont: '仿宋_GB2312',
      docNoSize: 16,             // 三号
      docNoLine: 28,
      redLineEnabled: true,      // 红色分隔线
      redLineWeight: 12,         // 线宽枚举：12=1.5pt
      blankAfterLine: 2          // 红线后空行数
    };
  }

  function defaultState() {
    return {
      version: 1,
      current: TEMPLATE_DEFAULT,
      custom: {},                 // { 模板名: params }
      redhead: defaultRedhead()
    };
  }

  /* ------------------------------------------------------------------ *
   * 基础工具
   * ------------------------------------------------------------------ */

  function clone(v) { return JSON.parse(JSON.stringify(v)); }
  function isObj(v) { return v && typeof v === 'object' && !Array.isArray(v); }
  function str(v) { return v == null ? '' : String(v); }
  function num(v, def, min, max) {
    var n = parseFloat(v);
    if (isNaN(n)) n = def;
    if (typeof min === 'number' && n < min) n = min;
    if (typeof max === 'number' && n > max) n = max;
    return Math.round(n * 100) / 100;
  }
  function bool(v, def) {
    if (v === true || v === 1 || v === '1' || v === 'true' || v === '是') return true;
    if (v === false || v === 0 || v === '0' || v === 'false' || v === '否') return false;
    return !!def;
  }
  function pickFont(v, def) {
    var s = str(v).trim();
    return s || def;
  }

  /* ------------------------------------------------------------------ *
   * 参数规范化
   * ------------------------------------------------------------------ */

  function normalizeParams(raw) {
    var d = defaultParams();
    raw = isObj(raw) ? raw : {};
    var out = d;

    var m = isObj(raw.margins) ? raw.margins : {};
    out.margins = {
      top: num(m.top, d.margins.top, 0, 15),
      bottom: num(m.bottom, d.margins.bottom, 0, 15),
      left: num(m.left, d.margins.left, 0, 15),
      right: num(m.right, d.margins.right, 0, 15),
      header: num(m.header, d.margins.header, 0, 15),
      footer: num(m.footer, d.margins.footer, 0, 15)
    };
    out.standardGrid = bool(raw.standardGrid, d.standardGrid);
    out.fixSemicolon = bool(raw.fixSemicolon, d.fixSemicolon);
    out.sealCenter = bool(raw.sealCenter, d.sealCenter);

    var f = isObj(raw.fonts) ? raw.fonts : {};
    ROLE_DEFS.forEach(function (rd) {
      var k = rd.key, src = isObj(f[k]) ? f[k] : {}, def = d.fonts[k];
      var item = {
        font: pickFont(src.font, def.font),
        size: num(src.size, def.size, 5, 72),
        bold: bool(src.bold, def.bold)
      };
      if (k !== 'pageNumber') {
        item.lineHeight = num(src.lineHeight, def.lineHeight, 5, 120);
        item.indent = num(src.indent, def.indent, 0, 10);
      }
      out.fonts[k] = item;
    });

    out.latinFont = pickFont(raw.latinFont, d.latinFont);

    var kw = isObj(raw.keywords) ? raw.keywords : {};
    var defKeywords = defaultParams().keywords;
    out.keywords = {};
    KEYWORD_DEFS.forEach(function (kd) {
      var mode = str(kw[kd.id]);
      out.keywords[kd.id] = (mode === 'whole' || mode === 'keyword' || mode === 'none') ? mode : defKeywords[kd.id];
    });

    var pn = isObj(raw.pageNumber) ? raw.pageNumber : {};
    var align = str(pn.align || d.pageNumber.align);
    if (['oddEven', 'center', 'right', 'left'].indexOf(align) < 0) align = d.pageNumber.align;
    out.pageNumber = {
      enabled: bool(pn.enabled, d.pageNumber.enabled),
      align: align,
      leftSymbol: pn.leftSymbol == null ? d.pageNumber.leftSymbol : str(pn.leftSymbol),
      rightSymbol: pn.rightSymbol == null ? d.pageNumber.rightSymbol : str(pn.rightSymbol)
    };

    var c = isObj(raw.cleanup) ? raw.cleanup : {};
    out.cleanup = {
      aiSymbols: bool(c.aiSymbols, d.cleanup.aiSymbols),
      spaces: bool(c.spaces, d.cleanup.spaces),
      latinFont: bool(c.latinFont, d.cleanup.latinFont)
    };
    return out;
  }

  function normalizeRedhead(raw) {
    var d = defaultRedhead();
    raw = isObj(raw) ? raw : {};
    var out = {
      // 未提供（undefined / null）时使用示例默认值；显式传空串 "" 表示用户清空，保持为空
      organ: (raw.organ === undefined || raw.organ === null) ? d.organ : str(raw.organ).trim(),
      docNo: (raw.docNo === undefined || raw.docNo === null) ? d.docNo : str(raw.docNo).trim(),
      issuer: (raw.issuer === undefined || raw.issuer === null) ? d.issuer : str(raw.issuer).trim(),
      organFont: pickFont(raw.organFont, d.organFont),
      organSize: num(raw.organSize, d.organSize, 10, 96),
      organLine: num(raw.organLine, d.organLine, 10, 150),
      organSpacing: num(raw.organSpacing, d.organSpacing, -5, 30),
      organScale: num(raw.organScale, d.organScale, 50, 200),
      docNoFont: pickFont(raw.docNoFont, d.docNoFont),
      docNoSize: num(raw.docNoSize, d.docNoSize, 8, 48),
      docNoLine: num(raw.docNoLine, d.docNoLine, 8, 100),
      redLineEnabled: bool(raw.redLineEnabled, d.redLineEnabled),
      redLineWeight: num(raw.redLineWeight, d.redLineWeight, 2, 48),
      blankAfterLine: Math.round(num(raw.blankAfterLine, d.blankAfterLine, 0, 10))
    };
    return out;
  }

  function normalizeState(raw) {
    var out = defaultState();
    if (!isObj(raw)) return out;
    if (isObj(raw.custom)) {
      Object.keys(raw.custom).forEach(function (name) {
        var nm = str(name).trim();
        if (!nm || nm === TEMPLATE_DEFAULT) return;
        out.custom[nm] = normalizeParams(raw.custom[name]);
      });
    }
    if (raw.current === TEMPLATE_DEFAULT || out.custom.hasOwnProperty(raw.current)) {
      out.current = raw.current;
    } else {
      out.current = TEMPLATE_DEFAULT;
    }
    out.redhead = normalizeRedhead(raw.redhead);
    return out;
  }

  function getActiveParams(state) {
    state = normalizeState(state);
    if (state.current !== TEMPLATE_DEFAULT && state.custom[state.current]) {
      return state.custom[state.current];
    }
    return defaultParams();
  }

  function templateNames(state) {
    state = normalizeState(state);
    return [TEMPLATE_DEFAULT].concat(Object.keys(state.custom));
  }

  function upsertTemplate(state, name, params) {
    var nm = str(name).trim();
    if (!nm || nm === TEMPLATE_DEFAULT) throw new Error('模板名称无效（不能使用系统保留名"系统默认"）');
    state.custom[nm] = normalizeParams(params);
    state.current = nm;
    return state;
  }

  function renameTemplate(state, oldName, newName) {
    var nn = str(newName).trim();
    if (!state.custom.hasOwnProperty(oldName)) throw new Error('模板不存在：' + oldName);
    if (!nn || nn === TEMPLATE_DEFAULT) throw new Error('模板名称无效');
    if (nn !== oldName && state.custom.hasOwnProperty(nn)) throw new Error('模板名称已存在：' + nn);
    if (nn === oldName) return state;
    var rebuilt = {};
    Object.keys(state.custom).forEach(function (k) {
      rebuilt[k === oldName ? nn : k] = state.custom[k];
    });
    state.custom = rebuilt;
    if (state.current === oldName) state.current = nn;
    return state;
  }

  function deleteTemplate(state, name) {
    if (name === TEMPLATE_DEFAULT) throw new Error('系统默认模板不能删除');
    if (!state.custom.hasOwnProperty(name)) return state;
    delete state.custom[name];
    if (state.current === name) state.current = TEMPLATE_DEFAULT;
    return state;
  }

  /* ------------------------------------------------------------------ *
   * 文本工具
   * ------------------------------------------------------------------ */

  // 去掉段落结束符 / 软回车 / 表格单元格标记，并修剪首尾空白（含全角空格）
  function normText(t) {
    return str(t).replace(/[\r\n\u000b\u0007]/g, '').replace(/^[\s\u3000\u00a0]+|[\s\u3000\u00a0]+$/g, '');
  }

  // 判断一个数值字号对应的中文字号名
  function sizeLabel(pt) {
    for (var i = 0; i < SIZE_OPTIONS.length; i++) {
      if (Math.abs(SIZES[SIZE_OPTIONS[i]] - pt) < 0.01) return SIZE_OPTIONS[i];
    }
    return null;
  }

  /* ------------------------------------------------------------------ *
   * 红头 / 角色识别
   * ------------------------------------------------------------------ */

  // 年份可为 19xx/20xx；序号支持数字，也支持 XX / ×× 这类占位写法（如「XX政府〔2027〕XX号」示例）
  var DOC_NO_RE = /[〔\[【（(]\s*(?:19|20)\d{2}\s*[〕\]】）)]\s*第?\s*(?:\d+|[XxＸ×]{1,6})\s*号/;

  function isDocNo(t) {
    t = normText(t);
    return t.length > 0 && t.length <= 40 && DOC_NO_RE.test(t) && !/[。；;，,]/.test(t);
  }

  function isIssuerLine(t) {
    return /^签发人\s*[:：]/.test(normText(t));
  }

  var ORGAN_SUFFIX_RE = /(文件|委员会|人民政府|政府|办公厅|办公室|管理局|监督局|局|厅|部|委|院|署|公司|集团|中心|协会|学会|学校|大学|学院|医院|银行|支部|总支|党委|党组|指挥部|领导小组|联合会|基金会|事务所|研究院|研究所)$/;

  function isOrganLine(t) {
    t = normText(t);
    if (t.length < 2 || t.length > 40) return false;
    if (/[。；;，,！？!?：:]/.test(t)) return false;
    if (isDocNo(t) || isIssuerLine(t)) return false;
    if (/^(关于|通知|公告|通报|报告|请示|批复|函|纪要|决定|意见)/.test(t)) return false;
    return ORGAN_SUFFIX_RE.test(t);
  }

  // 成文日期（参照 GB/T 9704 与真实公文写法）：
  //   2026年12月30日 / 2026年12月 / 二〇二六年十二月三十日
  //   占位待填：XXXX年X月X日、XX年XX月XX日、2026年X月X日
  //   月日留空待填：2026年　月　日（清理空格后为 2026年月日）
  var DATE_YEAR = '(?:[0-9０-９]{4}|[XxＸ×]{2,4}|[〇零○ＯO一二三四五六七八九]{2,4})';
  var DATE_MD = '(?:[0-9０-９]{1,2}|[XxＸ×]{1,2}|[一二三四五六七八九十]{1,3})';
  var DATE_RE = new RegExp('^' + DATE_YEAR + '\\s*年\\s*' + DATE_MD + '?\\s*月(?:\\s*' + DATE_MD + '?\\s*日)?$');

  function isDateLine(t) {
    return DATE_RE.test(normText(t));
  }

  function isNumberedHeading(t) {
    t = normText(t);
    return /^[一二三四五六七八九十百零〇]+[、.．]/.test(t) ||
      /^[（(][一二三四五六七八九十百零〇]+[）)]/.test(t) ||
      /^\d{1,2}[.．、](?!\d)/.test(t) ||
      /^[（(]\d{1,2}[）)]/.test(t);
  }

  function isAddressee(t) {
    t = normText(t);
    if (!t || t.length > 80) return false;
    if (!/[：:]$/.test(t)) return false;
    if (/(如下|以下)[：:]$/.test(t)) return false;
    if (/^附件/.test(t)) return false;
    if (/[。；;！？!?]/.test(t)) return false;
    if (isNumberedHeading(t)) return false;
    return true;
  }

  function isTitleCandidate(t) {
    t = normText(t);
    if (t.length < 2 || t.length > 80) return false;
    if (/[。；;，,！？!?]/.test(t)) return false;
    if (/[：:]$/.test(t)) return false;
    if (isDateLine(t) || isDocNo(t)) return false;
    if (/^附件/.test(t)) return false;
    if (isNumberedHeading(t)) return false;
    if (isAddressee(t)) return false;
    if (/^(说明|目录|正文|附录)$/.test(t)) return false;
    return true;
  }

  var SIGNATURE_STOP_RE = /^(特此|以上|妥否|当否|请|附件|抄送|印发|主题词)/;

  function isSignatureLine(t) {
    t = normText(t);
    if (t.length < 2 || t.length > 30) return false;
    if (/[。；;：:，,！？!?]/.test(t)) return false;
    if (isDateLine(t) || isDocNo(t) || isNumberedHeading(t)) return false;
    if (SIGNATURE_STOP_RE.test(t)) return false;
    if (/^(特此通知|特此报告|特此公告|特此函告|特此批复|特此请示)$/.test(t)) return false;
    return true;
  }

  function isAttachmentLine(t) {
    return /^附件\s*\d*\s*[:：]/.test(normText(t)) || /^附件\s*\d+$/.test(normText(t));
  }

  /**
   * 识别段落角色。
   * @param {string[]} texts 每个段落的纯文本
   * @param {object} [opts]
   *   - allowTitle {boolean} 是否允许把首个候选段落识别为主标题（默认 true；选中快排若未从文档开头开始则传 false）
   *   - aligns {number[]} 可选，各段对齐方式（0 左 1 中 2 右 3 两端），用于识别多行居中标题
   *   - detectRedhead {boolean} 是否在文档开头识别红头（默认 true）
   * @returns {string[]} roles 取值：empty redOrg redDocNo redIssuer mainTitle addressee h1 h2 h3 attachment body signature date
   */
  function classify(texts, opts) {
    opts = opts || {};
    var n = texts.length;
    var t = new Array(n), roles = new Array(n);
    var i;
    for (i = 0; i < n; i++) { t[i] = normText(texts[i]); roles[i] = t[i] ? 'body' : 'empty'; }

    var ne = [];
    for (i = 0; i < n; i++) if (t[i]) ne.push(i);
    if (!ne.length) return roles;

    var pos = 0;

    // —— 1. 文档开头红头块：发文机关标志 → 发文字号 → 签发人 ——
    if (opts.detectRedhead !== false) {
      var first = ne[pos], firstTx = t[first];
      var nextTx = pos + 1 < ne.length ? t[ne[pos + 1]] : '';
      var organOk = false;
      if (isOrganLine(firstTx)) {
        if (isDocNo(nextTx)) organOk = true;
        else if (/文件$/.test(firstTx)) organOk = true;
      }
      if (organOk) { roles[first] = 'redOrg'; pos++; }
      if (pos < ne.length && isDocNo(t[ne[pos]])) { roles[ne[pos]] = 'redDocNo'; pos++; }
      while (pos < ne.length && isIssuerLine(t[ne[pos]])) { roles[ne[pos]] = 'redIssuer'; pos++; }
      // 红头块内其他居中短行（如联合发文机关多行）不强制处理
    }

    // —— 2. 主标题 ——
    var titleIdx = -1;
    if (opts.allowTitle !== false && pos < ne.length && isTitleCandidate(t[ne[pos]])) {
      titleIdx = ne[pos];
      roles[titleIdx] = 'mainTitle';
      pos++;
      // 多行居中的标题（对齐为居中且仍像标题）一并识别
      if (opts.aligns) {
        while (pos < ne.length) {
          var ci = ne[pos];
          if (Number(opts.aligns[ci]) === 1 && isTitleCandidate(t[ci]) && !isAddressee(t[ci])) {
            roles[ci] = 'mainTitle';
            pos++;
          } else break;
        }
      }
    }

    // —— 3. 主送机关（标题后、正文前，以冒号结尾的短段）——
    if (pos < ne.length && isAddressee(t[ne[pos]])) {
      roles[ne[pos]] = 'addressee';
      pos++;
    }

    // —— 4. 落款（从文末倒推：日期 + 署名）——
    var sigIdx = -1, dateIdx = -1;
    var scanned = 0;
    for (var k = ne.length - 1; k >= 0 && scanned < 6; k--) {
      var idx = ne[k];
      if (roles[idx] !== 'body') continue; // 只从未分配角色且非空段落找
      scanned++;
      var tx = t[idx];
      if (dateIdx < 0 && isDateLine(tx)) { roles[idx] = 'date'; dateIdx = idx; continue; }
      if (dateIdx >= 0 && sigIdx < 0) {
        if (isSignatureLine(tx)) { roles[idx] = 'signature'; sigIdx = idx; }
        break; // 日期前只找一段署名
      }
    }
    // 日期必须位于正文之后：若日期出现在标题之前等异常情况则还原
    if (dateIdx >= 0 && titleIdx >= 0 && dateIdx <= titleIdx) { roles[dateIdx] = 'body'; dateIdx = -1; }
    if (sigIdx >= 0 && titleIdx >= 0 && sigIdx <= titleIdx) { roles[sigIdx] = 'body'; sigIdx = -1; }

    // —— 5. 剩余段落：标题目录 / 层级标题 / 附件 / 正文 ——
    for (; pos < ne.length; pos++) {
      var p = ne[pos];
      if (roles[p] !== 'body') continue;
      var s = t[p];
      if (isAttachmentLine(s)) { roles[p] = 'attachment'; continue; }
      if (/^[一二三四五六七八九十百零〇]+[、.．]/.test(s)) { roles[p] = 'h1'; continue; }
      if (/^[（(][一二三四五六七八九十百零〇]+[）)]/.test(s)) { roles[p] = 'h2'; continue; }
      if (/^\d{1,2}[.．、](?!\d)/.test(s) || /^[（(]\d{1,2}[）)]/.test(s)) { roles[p] = 'h3'; continue; }
    }

    return roles;
  }

  /* ------------------------------------------------------------------ *
   * 关键词加粗
   * ------------------------------------------------------------------ */

  // 把段落按句末标点拆成句子，返回 [{start,end}]
  function splitSentences(text) {
    var out = [], start = 0, i, ch;
    for (i = 0; i < text.length; i++) {
      ch = text.charAt(i);
      if (ch === '。' || ch === '！' || ch === '？' || ch === '!' || ch === '?' || ch === '；' || ch === ';') {
        // 句末标点连续（如 "？！"）并入同一句
        while (i + 1 < text.length && '。！？!?；;'.indexOf(text.charAt(i + 1)) >= 0) i++;
        out.push({ start: start, end: i + 1 });
        start = i + 1;
      }
    }
    if (start < text.length) out.push({ start: start, end: text.length });
    return out;
  }

  /**
   * 计算段落中需要加粗的字符范围（下标相对段落纯文本，0 起始，end 不含）。
   * @param {string} text 段落纯文本（不含段落结束符）
   * @param {object} keywordModes 如 {shi:'whole',yao:'whole',di:'none'}
   * @returns {{start:number,end:number}[]}
   */
  function findKeywordRanges(text, keywordModes) {
    text = str(text);
    if (!text) return [];
    keywordModes = keywordModes || {};
    var raw = [];
    var sents = splitSentences(text);

    KEYWORD_DEFS.forEach(function (kd) {
      var mode = keywordModes[kd.id] || 'none';
      if (mode === 'none') return;
      if (mode === 'whole') {
        sents.forEach(function (s) {
          var seg = text.slice(s.start, s.end);
          if (kd.test.test(seg)) raw.push({ start: s.start, end: s.end });
        });
      } else if (mode === 'keyword') {
        kd.re.lastIndex = 0;
        var m;
        while ((m = kd.re.exec(text)) !== null) {
          raw.push({ start: m.index, end: m.index + m[0].length });
          if (m[0].length === 0) kd.re.lastIndex++;
        }
        kd.re.lastIndex = 0;
      }
    });

    if (!raw.length) return [];
    // 去除首尾空白范围、排序并合并重叠
    raw.forEach(function (r) {
      while (r.start < r.end && /\s/.test(text.charAt(r.start))) r.start++;
      while (r.end > r.start && /\s/.test(text.charAt(r.end - 1))) r.end--;
    });
    raw = raw.filter(function (r) { return r.end > r.start; });
    raw.sort(function (a, b) { return a.start - b.start || a.end - b.end; });
    var merged = [];
    raw.forEach(function (r) {
      var last = merged[merged.length - 1];
      if (last && r.start <= last.end) last.end = Math.max(last.end, r.end);
      else merged.push({ start: r.start, end: r.end });
    });
    return merged;
  }

  /* ------------------------------------------------------------------ *
   * 清理规则（纯函数；WPS 端用 Find/Replace 实现同样规则，Word 端直接用本函数）
   * ------------------------------------------------------------------ */

  function cleanText(text, cleanup) {
    var s = str(text);
    cleanup = cleanup || {};
    if (bool(cleanup.aiSymbols, false)) {
      s = s.replace(/\*+/g, '').replace(/#+/g, '').replace(/-{2,}/g, '');
    }
    if (bool(cleanup.spaces, false)) {
      s = s.replace(/[ \t\u00a0\u3000]+/g, '');
    }
    return s;
  }

  /* ------------------------------------------------------------------ *
   * 导出
   * ------------------------------------------------------------------ */

  /**
   * 标题句内嵌正文的切分：一级/二级/三级标题段若在句号后（或手动换行后）还有正文，
   * 只把开头的标题句套标题字体，其余部分套回正文字体。
   * @param {string} raw 段落原始文本（未裁剪，可能带段末 \r 与手动换行 \u000b）
   * @returns {{headEnd:number, bodyStart:number, bodyEnd:number, bodyText:string}|null}
   *          整段都是标题（没有句号/换行）或句号后没有正文时返回 null。
   */
  function inlineHeadingSplit(raw) {
    raw = str(raw);
    var n = raw.length, term = -1, termCh = '';
    for (var i = 0; i < n; i++) {
      var ch = raw.charAt(i);
      if (ch === '。') { term = i; termCh = ch; break; }
      if (ch === '\r' || ch === '\n' || ch === '\u000b' || ch === '\u000c') { term = i; termCh = ch; break; }
    }
    if (term < 0) return null;
    var headEnd = (termCh === '。') ? term + 1 : term;
    while (headEnd > 0 && /[\s\u3000\u00a0]/.test(raw.charAt(headEnd - 1))) headEnd--;
    if (headEnd <= 0) return null;
    var bodyStart = term + 1;
    var bodyEnd = n;
    while (bodyEnd > bodyStart && /[\s\u3000\u00a0\r\n\u000b\u000c]/.test(raw.charAt(bodyEnd - 1))) bodyEnd--;
    if (bodyEnd <= bodyStart) return null;
    var bodyText = raw.slice(bodyStart, bodyEnd);
    if (!/[0-9A-Za-z\u4e00-\u9fa5\uff10-\uff19]/.test(bodyText)) return null;
    return { headEnd: headEnd, bodyStart: bodyStart, bodyEnd: bodyEnd, bodyText: bodyText };
  }

  return {
    SIZES: SIZES,
    SIZE_OPTIONS: SIZE_OPTIONS,
    FONT_OPTIONS: FONT_OPTIONS,
    ROLE_DEFS: ROLE_DEFS,
    KEYWORD_DEFS: KEYWORD_DEFS,
    KEYWORD_MODES: KEYWORD_MODES,
    TEMPLATE_DEFAULT: TEMPLATE_DEFAULT,
    defaultParams: defaultParams,
    defaultRedhead: defaultRedhead,
    defaultState: defaultState,
    normalizeParams: normalizeParams,
    normalizeRedhead: normalizeRedhead,
    normalizeState: normalizeState,
    getActiveParams: getActiveParams,
    templateNames: templateNames,
    upsertTemplate: upsertTemplate,
    renameTemplate: renameTemplate,
    deleteTemplate: deleteTemplate,
    clone: clone,
    normText: normText,
    sizeLabel: sizeLabel,
    isDocNo: isDocNo,
    isOrganLine: isOrganLine,
    isIssuerLine: isIssuerLine,
    isDateLine: isDateLine,
    isAddressee: isAddressee,
    isTitleCandidate: isTitleCandidate,
    classify: classify,
    splitSentences: splitSentences,
    findKeywordRanges: findKeywordRanges,
    cleanText: cleanText,
    inlineHeadingSplit: inlineHeadingSplit
  };
});
