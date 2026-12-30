/*
 * engine-word.js —— 快排助手 · Microsoft Word 排版引擎（Office.js / WordApi 1.3+）
 *
 * 与 WPS 版共享 core.js 的参数模板、角色识别、关键词与清理规则。
 * 说明（Office.js 能力边界）：
 *   - 段落/字体/行距/缩进/页边距/页眉页脚距：原生支持；
 *   - 页码：通过页脚 OOXML 写入 PAGE 域；
 *   - 红头：通过 OOXML 在文首插入机关标志、发文字号、签发人与红色分隔线；
 *   - 标准网格（22×28）在 Office.js 中未开放，Word 版忽略该项；
 *   - 关键词「整句加粗」在 Word 版按整段加粗处理。
 */
(function (root) {
  'use strict';

  var C = root.SXCore;
  var PT_PER_CM = 28.3464566929;

  function cm(v) { return (parseFloat(v) || 0) * PT_PER_CM; }

  var ALIGN = {
    left: { api: 'left', core: 0 },
    center: { api: 'centered', core: 1 },
    right: { api: 'right', core: 2 },
    justify: { api: 'justified', core: 3 }
  };

  function xmlEscape(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  // 段落角色 → 样式（颜色用 16 进制字符串，对齐用 Office.js 枚举名）
  function specForRole(role, params, state) {
    var f = params.fonts;
    var latin = params.cleanup.latinFont ? params.latinFont : null;
    var rh = (state && state.redhead) || C.defaultRedhead();
    function col(hex) { return hex; }
    switch (role) {
      case 'redOrg':
        return { font: rh.organFont, size: rh.organSize, bold: false, color: '#FF0000', line: rh.organLine, indent: 0, align: 'center', spacing: rh.organSpacing };
      case 'redDocNo':
        return { font: rh.docNoFont, size: rh.docNoSize, bold: false, color: '#000000', line: rh.docNoLine, indent: 0, align: 'center' };
      case 'redIssuer':
        return { font: f.h2.font, size: f.h2.size, bold: false, color: '#000000', line: f.body.lineHeight, indent: 0, align: 'right' };
      case 'mainTitle':
        return { font: f.mainTitle.font, size: f.mainTitle.size, bold: f.mainTitle.bold, color: '#000000', line: f.mainTitle.lineHeight, indent: 0, align: 'center' };
      case 'h1':
        return { font: f.h1.font, size: f.h1.size, bold: f.h1.bold, color: '#000000', line: f.h1.lineHeight, indent: f.h1.indent, align: 'justify' };
      case 'h2':
        return { font: f.h2.font, size: f.h2.size, bold: f.h2.bold, color: '#000000', line: f.h2.lineHeight, indent: f.h2.indent, align: 'justify' };
      case 'h3':
        return { font: f.h3.font, size: f.h3.size, bold: f.h3.bold, color: '#000000', line: f.h3.lineHeight, indent: f.h3.indent, align: 'justify' };
      case 'addressee':
        return { font: f.h2.font, size: f.h2.size, bold: false, color: '#000000', line: f.body.lineHeight, indent: 0, align: 'justify' };
      case 'attachment':
        return { font: f.body.font, size: f.body.size, bold: false, color: '#000000', line: f.body.lineHeight, indent: 0, align: 'left' };
      case 'signature':
        if (params.sealCenter) return { font: f.body.font, size: f.body.size, bold: false, color: '#000000', line: f.body.lineHeight, indent: 0, align: 'center' };
        return { font: f.body.font, size: f.body.size, bold: false, color: '#000000', line: f.body.lineHeight, indent: 0, align: 'right', rightChars: 2 };
      case 'date':
        if (params.sealCenter) return { font: f.body.font, size: f.body.size, bold: false, color: '#000000', line: f.body.lineHeight, indent: 0, align: 'center' };
        return { font: f.body.font, size: f.body.size, bold: false, color: '#000000', line: f.body.lineHeight, indent: 0, align: 'right', rightChars: 2 };
      case 'body':
      default:
        return { font: f.body.font, size: f.body.size, bold: f.body.bold, color: '#000000', line: f.body.lineHeight, indent: f.body.indent, align: 'justify' };
    }
  }

  function styleParagraphApi(p, spec) {
    p.font.name = spec.font;
    p.font.size = spec.size;
    p.font.bold = !!spec.bold;
    try { p.font.color = spec.color; } catch (e) {}
    try { p.alignment = spec.align; } catch (e2) {}
    try { p.lineSpacing = spec.line; } catch (e3) {}
    try { p.spaceBefore = 0; p.spaceAfter = 0; } catch (e4) {}
    try { p.leftIndent = 0; } catch (e5) {}
    try { p.firstLineIndent = (spec.align === 'center' || spec.align === 'right') ? 0 : (Number(spec.indent) || 0) * spec.size; } catch (e6) {}
    try { p.rightIndent = spec.rightChars ? spec.rightChars * spec.size : 0; } catch (e7) {}
  }

  /* ---------------- OOXML 构造 ---------------- */

  function rPr(font, sizePt, bold, colorHex, spacingTwips) {
    var half = Math.round(sizePt * 2);
    return '<w:rPr><w:rFonts w:ascii="' + xmlEscape(font) + '" w:hAnsi="' + xmlEscape(font) + '" w:eastAsia="' + xmlEscape(font) + '" w:cs="' + xmlEscape(font) + '"/>' +
      (bold ? '<w:b/><w:bCs/>' : '') +
      '<w:color w:val="' + colorHex.replace('#', '') + '"/>' +
      (spacingTwips ? '<w:spacing w:val="' + spacingTwips + '"/>' : '') +
      '<w:sz w:val="' + half + '"/><w:szCs w:val="' + half + '"/></w:rPr>';
  }

  function pXml(opts) {
    // opts: text, font, size, bold, color, line(pts), align('center'...), indentChars, rightChars, borderBottom{sz,color}, before(pts), after(pts)
    var jc = opts.align === 'center' ? 'center' : opts.align === 'right' ? 'right' : opts.align === 'left' ? 'left' : 'both';
    var pPr = '<w:pPr><w:spacing w:before="' + Math.round((opts.before || 0) * 20) + '" w:after="' + Math.round((opts.after || 0) * 20) + '" w:line="' + Math.round((opts.line || 28) * 20) + '" w:lineRule="exact"/>' +
      (opts.indentChars ? '<w:ind w:firstLineChars="' + Math.round(opts.indentChars * 100) + '" w:firstLine="' + Math.round(opts.indentChars * opts.size * 20) + '"/>' : '') +
      (opts.rightChars ? '<w:ind w:right="' + Math.round(opts.rightChars * opts.size * 20) + '"/>' : '') +
      '<w:jc w:val="' + jc + '"/>' +
      (opts.borderBottom ? '<w:pBdr><w:bottom w:val="single" w:sz="' + opts.borderBottom.sz + '" w:space="1" w:color="' + opts.borderBottom.color + '"/></w:pBdr>' : '') +
      '</w:pPr>';
    var run = opts.text ? '<w:r>' + rPr(opts.font || '仿宋_GB2312', opts.size || 16, !!opts.bold, opts.color || '#000000', opts.spacingTwips) + '<w:t xml:space="preserve">' + xmlEscape(opts.text) + '</w:t></w:r>' : '';
    return '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + pPr + run + '</w:p>';
  }

  function redLinePXml(cfg) {
    var pPr = '<w:pPr><w:pBdr><w:bottom w:val="single" w:sz="' + Math.round(cfg.redLineWeight) + '" w:space="1" w:color="FF0000"/></w:pBdr>' +
      '<w:spacing w:before="0" w:after="0" w:line="160" w:lineRule="exact"/><w:jc w:val="center"/></w:pPr>';
    return '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + pPr + '</w:p>';
  }

  function blankPXml(linePt, sizePt) {
    return '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing w:before="0" w:after="0" w:line="' +
      Math.round(linePt * 20) + '" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="' + Math.round(sizePt * 2) + '"/></w:rPr></w:r></w:p>';
  }

  function footerPXml(align, cfg, params) {
    var fc = params.fonts.pageNumber;
    var jc = align === 'center' ? 'center' : align === 'right' ? 'right' : 'left';
    var half = Math.round(fc.size * 2);
    var indent = Math.round(fc.size * 20); // 1 字 = 字号磅值
    var ind = jc === 'right' ? '<w:ind w:right="' + indent + '"/>' : jc === 'left' ? '<w:ind w:left="' + indent + '"/>' : '';
    var font = xmlEscape(fc.font);
    var rp = '<w:rPr><w:rFonts w:ascii="' + font + '" w:hAnsi="' + font + '" w:eastAsia="' + font + '"/>' + (fc.bold ? '<w:b/>' : '') + '<w:sz w:val="' + half + '"/><w:szCs w:val="' + half + '"/></w:rPr>';
    var pre = cfg.leftSymbol ? xmlEscape(cfg.leftSymbol + ' ') : '';
    var post = cfg.rightSymbol ? xmlEscape(' ' + cfg.rightSymbol) : '';
    return '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr>' + ind + '<w:jc w:val="' + jc + '"/><w:pStyle w:val="Footer"/></w:pPr>' +
      (pre ? '<w:r>' + rp + '<w:t xml:space="preserve">' + pre + '</w:t></w:r>' : '') +
      '<w:fldSimple w:instr=" PAGE "><w:r>' + rp + '<w:t>1</w:t></w:r></w:fldSimple>' +
      (post ? '<w:r>' + rp + '<w:t xml:space="preserve">' + post + '</w:t></w:r>' : '') +
      '</w:p>';
  }

  /* ---------------- 清理与关键词（Word） ---------------- */

  function applyKeywordBoldParagraph(p, text, params) {
    // Word 版：整句/仅关键词模式统一按整段加粗（Office.js 不支持按字符区间精准加粗）
    var kw = params.keywords || {};
    for (var i = 0; i < C.KEYWORD_DEFS.length; i++) {
      var kd = C.KEYWORD_DEFS[i], mode = kw[kd.id] || 'none';
      if (mode === 'none') continue;
      if (kd.test.test(text)) { try { p.font.bold = true; } catch (e) {} return; }
    }
  }

  /* ---------------- 核心：排版一组段落 ---------------- */

  async function processParagraphs(context, paras, allowTitle, params, state, cleanup, isSelection) {
    paras.load('text');
    await context.sync();
    var items = paras.items;
    var texts = items.map(function (p) { return C.normText(p.text); });

    // 清理：改写文本（仅在内容变化时）
    if (cleanup) {
      for (var i = 0; i < items.length; i++) {
        var cleaned = C.cleanText(texts[i], params.cleanup);
        var extra = '';
        if (cleaned !== texts[i]) {
          try {
            items[i].getRange().insertText(cleaned, Word.InsertLocation.replace);
            texts[i] = cleaned;
          } catch (e) {}
        }
        if (params.fixSemicolon) {
          // 修正分号在 Word 版中同样按文本规则处理
          var fixed = texts[i].replace(/[。，]([一二三四五六七八九十][是要])/g, '；$1');
          if (fixed !== texts[i]) {
            try {
              items[i].getRange().insertText(fixed, Word.InsertLocation.replace);
              texts[i] = fixed;
            } catch (e2) {}
          }
        }
      }
      if (items.length) await context.sync();
    }

    var roles = C.classify(texts, { allowTitle: allowTitle });
    for (var k = 0; k < items.length; k++) {
      var role = roles[k];
      if (role === 'empty') continue;
      var spec = specForRole(role, params, state);
      styleParagraphApi(items[k], spec);
    }

    // 关键词加粗（整段 / 仅关键词）
    if (!isSelection) {
      for (var q = 0; q < items.length; q++) {
        var r2 = roles[q];
        if (r2 === 'empty' || r2 === 'mainTitle' || r2 === 'redOrg' || r2 === 'redDocNo' || r2 === 'redIssuer' || r2 === 'date' || r2 === 'signature' || r2 === 'attachment') continue;
        applyKeywordBoldParagraph(items[q], texts[q], params);
      }
    }
    await context.sync();
    return roles;
  }

  /* ---------------- 对外：一键排版 ---------------- */

  async function formatAll(params, state) {
    params = C.normalizeParams(params);
    state = C.normalizeState(state);
    return Word.run(async function (context) {
      var doc = context.document;
      var body = doc.body;
      await processParagraphs(context, body.paragraphs, true, params, state, true, false);

      // 页面设置
      var sections = doc.sections;
      sections.load('items');
      await context.sync();
      sections.items.forEach(function (sec) {
        var ps = sec.pageSetup;
        try { ps.topMargin = cm(params.margins.top); } catch (e1) {}
        try { ps.bottomMargin = cm(params.margins.bottom); } catch (e2) {}
        try { ps.leftMargin = cm(params.margins.left); } catch (e3) {}
        try { ps.rightMargin = cm(params.margins.right); } catch (e4) {}
        try { ps.headerDistance = cm(params.margins.header); } catch (e5) {}
        try { ps.footerDistance = cm(params.margins.footer); } catch (e6) {}
      });
      await context.sync();

      // 页码
      var pn = params.pageNumber;
      if (pn.enabled) {
        var oddEven = pn.align === 'oddEven';
        for (var i = 0; i < sections.items.length; i++) {
          var sec = sections.items[i];
          try { sec.pageSetup.oddAndEvenPagesHeaderFooter = oddEven; } catch (e7) {}
          try { sec.pageSetup.differentFirstPageHeaderFooter = false; } catch (e8) {}
          var primaryAlign = oddEven ? 'right' : (pn.align === 'center' ? 'center' : pn.align === 'left' ? 'left' : 'right');
          try {
            var f1 = sec.getFooter(Word.HeaderFooterType.primary);
            f1.range.insertOoxml(footerPXml(primaryAlign, pn, params), Word.InsertLocation.replace);
          } catch (e9) {}
          if (oddEven) {
            try {
              var f2 = sec.getFooter(Word.HeaderFooterType.evenPages);
              f2.range.insertOoxml(footerPXml('left', pn, params), Word.InsertLocation.replace);
            } catch (e10) {}
          }
        }
        await context.sync();
      }
      return { ok: true, message: '排版完成' };
    });
  }

  async function formatSelection(params, state) {
    params = C.normalizeParams(params);
    state = C.normalizeState(state);
    return Word.run(async function (context) {
      var doc = context.document;
      var sel = doc.getSelection();
      var selParas = sel.paragraphs;
      var allParas = doc.body.paragraphs;
      selParas.load('text');
      await context.sync();
      if (!selParas.items.length) return { ok: false, message: '请先选中需要快排的文字。' };

      // 若选区段落数与全文段落数一致，视为从文档开头排版，可识别主标题
      var total = 0;
      try {
        allParas.load('text');
        await context.sync();
        total = allParas.items.length;
      } catch (e) {}
      var allowTitle = selParas.items.length === total;

      await processParagraphs(context, selParas, allowTitle, params, state, true, true);
      await context.sync();
      return { ok: true, message: '选中区域排版完成' };
    });
  }

  /* ---------------- 红头 ---------------- */

  function buildRedheadXml(cfg, params) {
    // 返回从下往上的段落 XML 数组（逐段 insertOoxml 到文首）
    var items = [];
    var body = params.fonts.body;
    var blanks = parseInt(cfg.blankAfterLine, 10) || 0;
    for (var b = 0; b < blanks; b++) items.push(blankPXml(body.lineHeight, body.size));
    if (cfg.redLineEnabled) items.push(redLinePXml(cfg));
    if (cfg.issuer) {
      items.push(pXml({ text: /^签发人/.test(cfg.issuer) ? cfg.issuer : ('签发人：' + cfg.issuer), font: params.fonts.h2.font, size: params.fonts.h2.size, align: 'right', line: body.lineHeight }));
    }
    if (cfg.docNo) {
      items.push(pXml({ text: cfg.docNo, font: cfg.docNoFont, size: cfg.docNoSize, align: 'center', line: cfg.docNoLine, color: '#000000' }));
    }
    if (cfg.organ) {
      items.push(pXml({ text: cfg.organ, font: cfg.organFont, size: cfg.organSize, bold: false, color: '#FF0000', align: 'center', line: cfg.organLine, spacingTwips: Math.round((cfg.organSpacing || 0) * 20), before: 24 }));
    }
    return items;
  }

  async function applyRedhead(state) {
    state = C.normalizeState(state);
    var cfg = state.redhead;
    var params = C.getActiveParams(state);
    if (!cfg.organ && !cfg.docNo) return { ok: false, needConfig: true, message: '请先在「红头设置」中填写发文机关标志或发文字号。' };

    return Word.run(async function (context) {
      var doc = context.document;
      var body = doc.body;
      var paras = body.paragraphs;
      paras.load('text');
      await context.sync();

      // 取前 6 个非空段落判断是否已有红头
      var top = [];
      for (var i = 0; i < paras.items.length && top.length < 6; i++) {
        var tx = C.normText(paras.items[i].text);
        if (tx) top.push({ p: paras.items[i], text: tx, index: i });
      }

      var organItem = null, docNoItem = null, issuerItem = null;
      for (var k = 0; k < top.length && k < 4; k++) {
        var it = top[k];
        if (!docNoItem && (C.isDocNo(it.text) || (cfg.docNo && it.text === cfg.docNo))) docNoItem = it;
        else if (!organItem && (C.isOrganLine(it.text) || (cfg.organ && it.text === cfg.organ) || (/文件$/.test(it.text) && it.text.length <= 40 && !/[。；;，,！？!?：:]/.test(it.text)))) organItem = it;
        else if (!issuerItem && /^签发人\s*[:：]/.test(it.text)) issuerItem = it;
      }

      if (organItem || docNoItem) {
        // 就地套红已有要素
        if (organItem) styleParagraphApi(organItem.p, specForRole('redOrg', params, state));
        if (docNoItem) styleParagraphApi(docNoItem.p, specForRole('redDocNo', params, state));
        if (issuerItem) styleParagraphApi(issuerItem.p, specForRole('redIssuer', params, state));
        // 若最后一个红头要素的下一段为空段落，替换为红色分隔线（含边框）
        if (cfg.redLineEnabled) {
          var lastIdx = Math.max(organItem ? organItem.index : -1, docNoItem ? docNoItem.index : -1, issuerItem ? issuerItem.index : -1);
          if (lastIdx >= 0 && lastIdx + 1 < paras.items.length) {
            var nextP = paras.items[lastIdx + 1];
            if (!C.normText(nextP.text)) {
              try { nextP.getRange().insertOoxml(redLinePXml(cfg), Word.InsertLocation.replace); } catch (e) {}
            }
          }
        }
        await context.sync();
        return { ok: true, message: '已按当前红头模板设置红头。' };
      }

      // 在文首插入红头块（从下往上插，保证顺序）
      var list = buildRedheadXml(cfg, params);
      for (var j = 0; j < list.length; j++) {
        body.insertOoxml(list[j], Word.InsertLocation.start);
        await context.sync();
      }
      return { ok: true, message: '已在文首生成红头。' };
    });
  }

  root.SXWordEngine = {
    formatAll: formatAll,
    formatSelection: formatSelection,
    applyRedhead: applyRedhead,
    _internal: { pXml: pXml, footerPXml: footerPXml, specForRole: specForRole }
  };
})(typeof window !== 'undefined' ? window : globalThis);
