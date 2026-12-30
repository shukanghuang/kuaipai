/*
 * engine-wps.js —— 快排助手 · WPS 文字排版引擎（JSAPI / COM 对象模型）
 *
 * 依赖：SXCore（core.js）
 * 入口：
 *   SXWps.formatAll(doc, params, state)       全文一键排版
 *   SXWps.formatSelection(doc, params, state) 选中区域快排
 *   SXWps.applyRedhead(doc, state)            自动设置红头
 * 所有对外函数返回 { ok, message, needConfig? }，不主动弹窗（由 ribbon.js 提示）。
 */
(function (root) {
  'use strict';

  var C = root.SXCore;

  /* ---------------- Word / WPS 枚举常量 ---------------- */
  var wdAlignLeft = 0, wdAlignCenter = 1, wdAlignRight = 2, wdAlignJustify = 3;
  var wdLineSpaceSingle = 0, wdLineSpaceExactly = 4;
  var wdColorAutomatic = -16777216, wdColorRed = 255, wdColorBlack = 0;
  var wdFieldPage = 33;
  var wdHF_Primary = 1, wdHF_First = 2, wdHF_Even = 3;
  var wdWithInTable = 12;
  var wdPaperA4 = 7;
  var wdLayoutDefault = 0, wdLayoutGrid = 1;
  var wdLineStyleSingle = 1, wdBorderBottom = -3;
  var wdSelectionIP = 1;
  var wdReplaceAll = 2;
  var wdFindStop = 0;

  /* ---------------- 基础工具 ---------------- */

  function getApp() {
    try { if (typeof Application !== 'undefined' && Application) return Application; } catch (e) {}
    try {
      if (typeof wps !== 'undefined' && wps && typeof wps.WpsApplication === 'function') {
        var a = wps.WpsApplication();
        if (a) return a;
      }
    } catch (e2) {}
    return null;
  }

  function cm(app, v) {
    var n = parseFloat(v);
    if (isNaN(n)) n = 0;
    try { if (app && typeof app.CentimetersToPoints === 'function') return app.CentimetersToPoints(n); } catch (e) {}
    return n * 28.3465;
  }

  function errMsg(e) {
    if (!e) return '未知错误';
    return e.message ? e.message : String(e);
  }

  function isInTable(para) {
    try { if (para.Range.Information(wdWithInTable)) return true; } catch (e) {}
    try { if (para.Range.Tables && para.Range.Tables.Count > 0) return true; } catch (e2) {}
    return false;
  }

  function paraText(para) {
    try { return C.normText(para.Range.Text); } catch (e) { return ''; }
  }

  /* ---------------- 字体与段落格式 ---------------- */

  function applyFont(range, fontName, latinName, size, bold, color) {
    var f;
    try { f = range.Font; } catch (e) { return; }
    try { f.NameFarEast = fontName; } catch (e1) {}
    try { f.NameAscii = latinName; } catch (e2) {}
    try { f.NameOther = latinName; } catch (e3) {}
    try { f.Size = size; } catch (e4) {}
    try { f.Bold = bold ? -1 : 0; } catch (e5) {}
    try { f.Color = (color == null ? wdColorAutomatic : color); } catch (e6) {}
  }

  function setLineSpacing(pf, pts) {
    try { pf.LineSpacingRule = wdLineSpaceExactly; } catch (e) {}
    try { pf.LineSpacing = pts; } catch (e2) {}
  }

  function setParaSpacing(pf) {
    try { pf.SpaceBefore = 0; } catch (e) {}
    try { pf.SpaceAfter = 0; } catch (e2) {}
  }

  // 首行缩进（字符）。优先 CharacterUnitFirstLineIndent（真字符），失败退回磅值。
  function setFirstLineIndent(pf, chars, size) {
    chars = Number(chars) || 0;
    if (chars <= 0) {
      try { pf.FirstLineIndent = 0; } catch (e) {}
      try { pf.CharacterUnitFirstLineIndent = 0; } catch (e2) {}
      return;
    }
    try {
      pf.CharacterUnitFirstLineIndent = chars;
    } catch (e3) {
      try { pf.FirstLineIndent = chars * size; } catch (e4) {}
    }
  }

  function resetParaIndents(pf) {
    try { pf.LeftIndent = 0; } catch (e) {}
    try { pf.RightIndent = 0; } catch (e2) {}
    try { pf.FirstLineIndent = 0; } catch (e3) {}
    try { pf.CharacterUnitFirstLineIndent = 0; } catch (e4) {}
    try { pf.CharacterUnitLeftIndent = 0; } catch (e5) {}
    try { pf.CharacterUnitRightIndent = 0; } catch (e6) {}
  }

  /* ---------------- 段落角色 → 样式 ---------------- */

  function styleSpecForRole(role, params, state) {
    var f = params.fonts;
    var latin = params.cleanup.latinFont ? params.latinFont : null;
    var rh = (state && state.redhead) || C.defaultRedhead();
    switch (role) {
      case 'redOrg':
        return { font: rh.organFont, latin: rh.organFont, size: rh.organSize, bold: false, color: wdColorRed,
          line: rh.organLine, indent: 0, align: wdAlignCenter, spacing: rh.organSpacing, scale: rh.organScale };
      case 'redDocNo':
        return { font: rh.docNoFont, latin: latin || rh.docNoFont, size: rh.docNoSize, bold: false, color: wdColorAutomatic,
          line: rh.docNoLine, indent: 0, align: wdAlignCenter };
      case 'redIssuer':
        return { font: f.h2.font, latin: latin || f.h2.font, size: f.h2.size, bold: false, color: wdColorAutomatic,
          line: f.body.lineHeight, indent: 0, align: wdAlignRight };
      case 'mainTitle':
        return { font: f.mainTitle.font, latin: latin || f.mainTitle.font, size: f.mainTitle.size, bold: f.mainTitle.bold,
          color: wdColorAutomatic, line: f.mainTitle.lineHeight, indent: 0, align: wdAlignCenter };
      case 'h1':
        return { font: f.h1.font, latin: latin || f.h1.font, size: f.h1.size, bold: f.h1.bold,
          color: wdColorAutomatic, line: f.h1.lineHeight, indent: f.h1.indent, align: wdAlignJustify };
      case 'h2':
        return { font: f.h2.font, latin: latin || f.h2.font, size: f.h2.size, bold: f.h2.bold,
          color: wdColorAutomatic, line: f.h2.lineHeight, indent: f.h2.indent, align: wdAlignJustify };
      case 'h3':
        return { font: f.h3.font, latin: latin || f.h3.font, size: f.h3.size, bold: f.h3.bold,
          color: wdColorAutomatic, line: f.h3.lineHeight, indent: f.h3.indent, align: wdAlignJustify };
      case 'addressee':
        return { font: f.h2.font, latin: latin || f.h2.font, size: f.h2.size, bold: false,
          color: wdColorAutomatic, line: f.body.lineHeight, indent: 0, align: wdAlignJustify };
      case 'attachment':
        return { font: f.body.font, latin: latin || f.body.font, size: f.body.size, bold: false,
          color: wdColorAutomatic, line: f.body.lineHeight, indent: 0, align: wdAlignLeft };
      // 落款署名与成文日期：仿宋三号、右对齐、右空二字（与真实公文样本一致：w:ind w:right="640" = 2×16pt）
      case 'signature':
        if (params.sealCenter) {
          return { font: f.body.font, latin: latin || f.body.font, size: f.body.size, bold: false,
            color: wdColorAutomatic, line: f.body.lineHeight, indent: 0, align: wdAlignCenter };
        }
        return { font: f.body.font, latin: latin || f.body.font, size: f.body.size, bold: false,
          color: wdColorAutomatic, line: f.body.lineHeight, indent: 0, align: wdAlignRight, rightChars: 2 };
      case 'date':
        if (params.sealCenter) {
          return { font: f.body.font, latin: latin || f.body.font, size: f.body.size, bold: false,
            color: wdColorAutomatic, line: f.body.lineHeight, indent: 0, align: wdAlignCenter };
        }
        return { font: f.body.font, latin: latin || f.body.font, size: f.body.size, bold: false,
          color: wdColorAutomatic, line: f.body.lineHeight, indent: 0, align: wdAlignRight, rightChars: 2 };
      case 'body':
      default:
        return { font: f.body.font, latin: latin || f.body.font, size: f.body.size, bold: f.body.bold,
          color: wdColorAutomatic, line: f.body.lineHeight, indent: f.body.indent, align: wdAlignJustify };
    }
  }

  function applyRoleToParagraph(para, role, params, state) {
    var spec = styleSpecForRole(role, params, state);
    var pf = para.Format;
    applyFont(para.Range, spec.font, spec.latin, spec.size, spec.bold, spec.color);
    if (spec.spacing != null || spec.scale != null) {
      try { if (spec.spacing != null) para.Range.Font.Spacing = spec.spacing; } catch (e0) {}
      try { if (spec.scale != null) para.Range.Font.Scaling = spec.scale; } catch (e1) {}
    }
    resetParaIndents(pf);
    try { pf.Alignment = spec.align; } catch (e2) {}
    setLineSpacing(pf, spec.line);
    setParaSpacing(pf);
    if (spec.align === wdAlignCenter || spec.align === wdAlignRight) {
      // 居中/右对齐段落不需要首行缩进
    } else {
      setFirstLineIndent(pf, spec.indent, spec.size);
    }
    if (spec.rightChars) {
      try { pf.RightIndent = spec.size * spec.rightChars; } catch (e3) {}
    }
  }

  /* ---------------- 清理（查找替换） ---------------- */

  function findReplace(range, findText, replaceText, wildcards) {
    try {
      var f = range.Find;
      try { f.ClearFormatting(); } catch (e0) {}
      try { f.Replacement.ClearFormatting(); } catch (e1) {}
      f.Execute(findText, false, false, !!wildcards, false, false, true, wdFindStop, false, replaceText, wdReplaceAll);
      return true;
    } catch (e) {
      return false;
    }
  }

  function runCleanup(getRange, params) {
    var c = params.cleanup || {};
    if (c.aiSymbols) {
      findReplace(getRange(), '#', '', false);
      findReplace(getRange(), '*', '', false);
      findReplace(getRange(), '-{2,}', '', true);
    }
    if (c.spaces) {
      findReplace(getRange(), ' ', '', false);
      findReplace(getRange(), '\u3000', '', false);
    }
    if (params.fixSemicolon) {
      // 修正分号：把「。二是 / ，三是」这类句读改为「；二是」
      findReplace(getRange(), '。([一二三四五六七八九十]是)', '；\\1', true);
      findReplace(getRange(), '，([一二三四五六七八九十]是)', '；\\1', true);
      findReplace(getRange(), '。([一二三四五六七八九十]要)', '；\\1', true);
      findReplace(getRange(), '，([一二三四五六七八九十]要)', '；\\1', true);
    }
  }

  /* ---------------- 关键词加粗 ---------------- */

  function applyKeywordBold(doc, items, params) {
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      if (it.role === 'empty' || it.role === 'mainTitle' || it.role === 'redOrg' || it.role === 'redDocNo' ||
          it.role === 'redIssuer' || it.role === 'date' || it.role === 'signature' || it.role === 'attachment') continue;
      var ranges = C.findKeywordRanges(it.text, params.keywords);
      if (!ranges.length) continue;
      for (var j = 0; j < ranges.length; j++) {
        try {
          var r = doc.Range(it.start + ranges[j].start, it.start + ranges[j].end);
          r.Font.Bold = -1;
        } catch (e) { /* 单个加粗失败不影响其它 */ }
      }
    }
  }

  /* ---------------- 页面设置 / 页码 ---------------- */

  function setupPages(doc, app, params) {
    var secs = doc.Sections;
    for (var i = 1; i <= secs.Count; i++) {
      try {
        var sec = secs.Item(i);
        var ps = sec.PageSetup;
        try { ps.PaperSize = wdPaperA4; } catch (e3) {}
        ps.TopMargin = cm(app, params.margins.top);
        ps.BottomMargin = cm(app, params.margins.bottom);
        ps.LeftMargin = cm(app, params.margins.left);
        ps.RightMargin = cm(app, params.margins.right);
        try { ps.HeaderDistance = cm(app, params.margins.header); } catch (e1) {}
        try { ps.FooterDistance = cm(app, params.margins.footer); } catch (e2) {}
        if (params.standardGrid) {
          try {
            ps.LayoutMode = wdLayoutGrid;
            ps.LinesPage = 22;
            ps.CharsLine = 28;
          } catch (e4) {}
        }
      } catch (eSec) { /* 单节失败继续 */ }
    }
  }

  function buildFooter(ft, align, cfg, params, oddEven, isOdd) {
    var fontCfg = params.fonts.pageNumber;
    var fontName = fontCfg.font;
    var size = fontCfg.size;
    var pre = cfg.leftSymbol ? (cfg.leftSymbol + ' ') : '';
    var post = cfg.rightSymbol ? (' ' + cfg.rightSymbol) : '';
    try { ft.PageNumbers.NumberStyle = 0; } catch (e0) {}
    try { ft.Range.Text = ''; } catch (e1) {}
    try {
      if (ft.Shapes && ft.Shapes.Count > 0) {
        for (var s = ft.Shapes.Count; s >= 1; s--) {
          try { ft.Shapes.Item(s).Delete(); } catch (eShape) {}
        }
      }
    } catch (e2) {}

    try {
      var r = ft.Range;
      r.Text = pre + '0' + post;
      try {
        var fr = ft.Range;
        var base = fr.Start;
        fr.Start = base + pre.length;
        fr.End = base + pre.length + 1;
        // 第三个参数传空串：WPS 自动生成 " PAGE "
        fr.Fields.Add(fr, wdFieldPage, '', false);
      } catch (eField) {
        try {
          ft.Range.Text = '';
          ft.PageNumbers.Add(align === wdAlignRight ? 2 : (align === wdAlignCenter ? 1 : 0), true);
        } catch (eFallback) {}
      }
    } catch (eText) {}

    try { ft.PageNumbers.NumberStyle = 0; } catch (e3) {}

    try {
      var f = ft.Range.Font;
      try { f.NameFarEast = fontName; } catch (e4) {}
      try { f.NameAscii = fontName; } catch (e5) {}
      try { f.NameOther = fontName; } catch (e6) {}
      try { f.Size = size; } catch (e7) {}
      try { f.Bold = fontCfg.bold ? -1 : 0; } catch (e8) {}
      try { f.Color = wdColorAutomatic; } catch (e9) {}
    } catch (e10) {}

    try {
      var pf = ft.Range.ParagraphFormat;
      pf.Alignment = align;
      try { pf.FirstLineIndent = 0; } catch (e11) {}
      try { pf.CharacterUnitFirstLineIndent = 0; } catch (e12) {}
      try { pf.RightIndent = 0; pf.LeftIndent = 0; } catch (e13) {}
      if (oddEven) {
        try { pf.RightIndent = isOdd ? size * 1 : 0; } catch (e14) {}
        try { pf.LeftIndent = isOdd ? 0 : size * 1; } catch (e15) {}
      } else if (align === wdAlignRight) {
        try { pf.RightIndent = size * 1; } catch (e16) {}
      } else if (align === wdAlignLeft) {
        try { pf.LeftIndent = size * 1; } catch (e17) {}
      }
      try { pf.SpaceBefore = 0; pf.SpaceAfter = 0; } catch (e18) {}
      try { pf.LineSpacingRule = wdLineSpaceSingle; } catch (e19) {}
    } catch (e20) {}
  }

  function setupPageNumbers(doc, params) {
    var cfg = params.pageNumber;
    if (!cfg.enabled) return;
    var oddEven = cfg.align === 'oddEven';
    var secs = doc.Sections;
    for (var i = 1; i <= secs.Count; i++) {
      try {
        var sec = secs.Item(i);
        var ps = sec.PageSetup;
        try { ps.OddAndEvenPagesHeaderFooter = oddEven; } catch (e0) {}
        try { ps.DifferentFirstPageHeaderFooter = false; } catch (e1) {}
        for (var fk = 1; fk <= 3; fk++) {
          try { sec.Footers.Item(fk).PageNumbers.NumberStyle = 0; } catch (eNS) {}
        }
        if (i > 1) {
          try { sec.Footers.Item(wdHF_Primary).LinkToPrevious = false; } catch (eL1) {}
          try { sec.Footers.Item(wdHF_Even).LinkToPrevious = false; } catch (eL2) {}
        }
        if (oddEven) {
          buildFooter(sec.Footers.Item(wdHF_Primary), wdAlignRight, cfg, params, true, true);
          buildFooter(sec.Footers.Item(wdHF_Even), wdAlignLeft, cfg, params, true, false);
        } else {
          var align = cfg.align === 'center' ? wdAlignCenter : (cfg.align === 'right' ? wdAlignRight : wdAlignLeft);
          buildFooter(sec.Footers.Item(wdHF_Primary), align, cfg, params, false, true);
        }
        try { sec.Footers.Item(wdHF_First).Range.Text = ''; } catch (eFirst) {}
      } catch (eSec) {}
    }
  }

  /* ---------------- 快照：读取段落文本 / 对齐 / 起始位置 ---------------- */

  function snapshotParagraphs(paras) {
    var list = [], n = 0;
    try { n = paras.Count; } catch (e) { return list; }
    for (var i = 1; i <= n; i++) {
      var p, text = '', align = null, start = 0, inTable = false;
      try { p = paras.Item(i); } catch (e1) { continue; }
      text = paraText(p);
      try { align = p.Format.Alignment; } catch (e2) {}
      try { start = p.Range.Start; } catch (e3) {}
      inTable = isInTable(p);
      var raw = '';
      try { raw = String(p.Range.Text == null ? '' : p.Range.Text); } catch (e4) {}
      list.push({ idx: i, para: p, text: text, raw: raw, align: align, start: start, inTable: inTable });
    }
    return list;
  }

  var HEADING_ROLES = { h1: 1, h2: 1, h3: 1 };

  function formatParagraphList(doc, items, allowTitle, params, state) {
    // 角色识别：表格内段落单独标记并跳过
    var texts = items.map(function (it) { return it.text; });
    var aligns = items.map(function (it) { return it.align; });
    var roles = C.classify(texts, { allowTitle: allowTitle, aligns: aligns });
    var kwTargets = [];
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      var role = roles[i];
      if (it.inTable) {
        it.role = 'tbl';
        continue;
      }
      it.role = role;
      if (role === 'empty') continue;
      try {
        applyRoleToParagraph(it.para, role, params, state);
        var split = null;
        if (HEADING_ROLES[role] && it.raw) {
          try { split = C.inlineHeadingSplit(it.raw); } catch (eSplit) { split = null; }
        }
        if (split) {
          // 标题句内嵌正文：句号（或手动换行）之后的部分恢复为正文字体，关键词加粗只作用于这段正文
          var bspec = styleSpecForRole('body', params, state);
          var bodyRange = doc.Range(it.start + split.bodyStart, it.start + split.bodyEnd);
          applyFont(bodyRange, bspec.font, bspec.latin, bspec.size, bspec.bold, bspec.color);
          kwTargets.push({ start: it.start + split.bodyStart, role: 'body', text: split.bodyText });
        } else {
          kwTargets.push({ start: it.start, role: role, text: it.text });
        }
      } catch (e) {
        // 单段失败不中断整个排版
        if (typeof console !== 'undefined' && console.warn) console.warn('段落排版失败', it.idx, e);
      }
    }
    applyKeywordBold(doc, kwTargets, params);
    return roles;
  }

  /* ---------------- 对外：一键排版 / 选中快排 ---------------- */

  function beginUndo(app, name) {
    try {
      if (app.UndoRecord && typeof app.UndoRecord.StartCustomRecord === 'function') {
        app.UndoRecord.StartCustomRecord(name);
        return true;
      }
    } catch (e) {}
    return false;
  }
  function endUndo(app, started) {
    if (!started) return;
    try { app.UndoRecord.EndCustomRecord(); } catch (e) {}
  }

  function formatAll(doc, params, state) {
    var app = getApp();
    if (!app || !doc) return { ok: false, message: '未找到打开的 WPS 文字文档。' };
    params = C.normalizeParams(params);
    state = C.normalizeState(state);
    var undo = beginUndo(app, '一键排版');
    try {
      runCleanup(function () { return doc.Content; }, params);
      var items = snapshotParagraphs(doc.Paragraphs);
      formatParagraphList(doc, items, true, params, state);
      setupPages(doc, app, params);
      setupPageNumbers(doc, params);
      return { ok: true, message: '排版完成' };
    } catch (e) {
      return { ok: false, message: '排版出错：' + errMsg(e) };
    } finally {
      endUndo(app, undo);
    }
  }

  function formatSelection(doc, params, state) {
    var app = getApp();
    if (!app || !doc) return { ok: false, message: '未找到打开的 WPS 文字文档。' };
    params = C.normalizeParams(params);
    state = C.normalizeState(state);
    var sel;
    try { sel = app.Selection; } catch (e) { sel = null; }
    var selType = 0;
    try { selType = sel.Type; } catch (e1) {}
    if (!sel || selType === wdSelectionIP) {
      return { ok: false, message: '请先用鼠标选中需要快排的文字区域，再点击「选中快排」。' };
    }
    var undo = beginUndo(app, '选中快排');
    try {
      runCleanup(function () { return app.Selection.Range; }, params);
      var selParas = app.Selection.Range.Paragraphs;
      var items = snapshotParagraphs(selParas);
      if (!items.length) return { ok: false, message: '未选中有效段落。' };
      // 仅当选区起始段落就是文档首个非空段落时，才允许把首段识别为主标题
      var allowTitle = false;
      try {
        var firstDocStart = -1;
        var allParas = doc.Paragraphs;
        for (var i = 1; i <= allParas.Count; i++) {
          var t = paraText(allParas.Item(i));
          if (t) { firstDocStart = allParas.Item(i).Range.Start; break; }
        }
        if (firstDocStart >= 0 && items[0].start <= firstDocStart) allowTitle = true;
      } catch (e2) {}
      formatParagraphList(doc, items, allowTitle, params, state);
      return { ok: true, message: '选中区域排版完成' };
    } catch (e) {
      return { ok: false, message: '选中快排出错：' + errMsg(e) };
    } finally {
      endUndo(app, undo);
    }
  }

  /* ---------------- 红头：样式 ---------------- */

  function applyRedLineBorder(para) {
    try {
      var borders = para.Format.Borders;
      try { borders.Enable = 1; } catch (e0) { try { borders.Enable(true); } catch (e0b) {} }
      var bottom = borders.Item(wdBorderBottom);
      bottom.LineStyle = wdLineStyleSingle;
      bottom.LineWidth = state_redWeight;
      bottom.Color = wdColorRed;
      return true;
    } catch (e) { return false; }
  }

  // 因 borders.Item 调用需要线宽，单独封装（避免闭包变量）
  var state_redWeight = 12;
  function styleRedLineParagraph(para, cfg) {
    state_redWeight = cfg.redLineWeight || 12;
    var pf = para.Format;
    try { pf.Alignment = wdAlignCenter; } catch (e) {}
    resetParaIndents(pf);
    setLineSpacing(pf, 8);
    setParaSpacing(pf);
    try { para.Range.Font.Size = 1; } catch (e2) {}
    if (cfg.redLineEnabled) {
      if (!applyRedLineBorder(para)) {
        // 边框 API 不可用：降级为红色全角横线字符
        try {
          para.Range.Text = '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━';
          para.Range.Font.Color = wdColorRed;
          para.Range.Font.Size = 10;
        } catch (e3) {}
      }
    }
  }

  function styleRedOrgan(para, cfg) {
    var pf = para.Format;
    applyFont(para.Range, cfg.organFont, cfg.organFont, cfg.organSize, false, wdColorRed);
    try { para.Range.Font.Spacing = cfg.organSpacing; } catch (e0) {}
    try { para.Range.Font.Scaling = cfg.organScale; } catch (e1) {}
    resetParaIndents(pf);
    try { pf.Alignment = wdAlignCenter; } catch (e2) {}
    setLineSpacing(pf, cfg.organLine);
    setParaSpacing(pf);
    try { pf.SpaceBefore = 24; } catch (e4) {}
  }

  function styleRedDocNo(para, cfg, params) {
    var pf = para.Format;
    var latin = params.cleanup.latinFont ? params.latinFont : cfg.docNoFont;
    applyFont(para.Range, cfg.docNoFont, latin, cfg.docNoSize, false, wdColorBlack);
    resetParaIndents(pf);
    try { pf.Alignment = wdAlignCenter; } catch (e) {}
    setLineSpacing(pf, cfg.docNoLine);
    setParaSpacing(pf);
  }

  function styleRedIssuer(para, cfg, params) {
    var pf = para.Format;
    var h2 = params.fonts.h2;
    var latin = params.cleanup.latinFont ? params.latinFont : h2.font;
    applyFont(para.Range, h2.font, latin, h2.size, false, wdColorBlack);
    resetParaIndents(pf);
    try { pf.Alignment = wdAlignRight; } catch (e) {}
    setLineSpacing(pf, params.fonts.body.lineHeight);
    setParaSpacing(pf);
  }

  /* ---------------- 红头：自动设置 ---------------- */

  function applyRedhead(doc, state) {
    var app = getApp();
    if (!app || !doc) return { ok: false, message: '未找到打开的 WPS 文字文档。' };
    state = C.normalizeState(state);
    var cfg = state.redhead;
    var params = C.getActiveParams(state);
    if (!cfg.organ && !cfg.docNo) {
      return { ok: false, needConfig: true, message: '请先在「红头设置」中填写发文机关标志或发文字号。' };
    }
    var undo = beginUndo(app, '自动红头');
    try {
      // 取开头最多 6 个非空段落
      var paras = doc.Paragraphs;
      var top = [];
      for (var i = 1; i <= paras.Count && top.length < 6; i++) {
        var p = paras.Item(i);
        if (isInTable(p)) continue;
        var tx = paraText(p);
        if (!tx) continue;
        top.push({ index: i, para: p, text: tx });
      }
      if (!top.length) {
        // 空文档：直接插入完整红头块
        insertRedheadBlock(doc, cfg, params);
        return { ok: true, message: '已生成红头。' };
      }

      // 识别已有红头要素（只看前 4 个非空段）
      var organItem = null, docNoItem = null, issuerItem = null;
      for (var k = 0; k < top.length && k < 4; k++) {
        var it = top[k];
        if (!docNoItem && (isDocNoText(it.text) || (cfg.docNo && it.text === cfg.docNo))) {
          docNoItem = it;
        } else if (!organItem && (isOrganText(it.text) || (cfg.organ && it.text === cfg.organ))) {
          organItem = it;
        } else if (!issuerItem && /^签发人\s*[:：]/.test(it.text)) {
          issuerItem = it;
        }
      }

      if (organItem || docNoItem) {
        // 已有红头要素：就地套用红头样式（幂等，不重复插入）
        if (organItem) styleRedOrgan(organItem.para, cfg);
        if (docNoItem) styleRedDocNo(docNoItem.para, cfg, params);
        if (issuerItem) styleRedIssuer(issuerItem.para, cfg, params);
        // 最后一个红头要素的下一段若为空段落，则视为红色分隔线
        var lastIdx = 0;
        if (organItem) lastIdx = Math.max(lastIdx, organItem.index);
        if (docNoItem) lastIdx = Math.max(lastIdx, docNoItem.index);
        if (issuerItem) lastIdx = Math.max(lastIdx, issuerItem.index);
        try {
          if (lastIdx > 0 && lastIdx < paras.Count) {
            var nextP = paras.Item(lastIdx + 1);
            if (cfg.redLineEnabled && !paraText(nextP) && !isInTable(nextP)) {
              styleRedLineParagraph(nextP, cfg);
            }
          }
        } catch (eLine) {}
        return { ok: true, message: '已按当前红头模板设置红头。' };
      }

      // 没有已有红头：在文首插入
      insertRedheadBlock(doc, cfg, params);
      return { ok: true, message: '已在文首生成红头。' };
    } catch (e) {
      return { ok: false, message: '设置红头出错：' + errMsg(e) };
    } finally {
      endUndo(app, undo);
    }
  }

  function isDocNoText(t) { return C.isDocNo(t); }
  function isOrganText(t) {
    t = C.normText(t);
    if (!t || t.length > 40) return false;
    if (/[。；;，,！？!?：:]/.test(t)) return false;
    return C.isOrganLine(t) || /文件$/.test(t);
  }

  function insertRedheadBlock(doc, cfg, params) {
    var lines = [];
    var marks = { organ: -1, docNo: -1, issuer: -1, redLine: -1, blanks: [] };
    if (cfg.organ) { marks.organ = lines.length; lines.push(cfg.organ); }
    if (cfg.docNo) { marks.docNo = lines.length; lines.push(cfg.docNo); }
    if (cfg.issuer) { marks.issuer = lines.length; lines.push(/^签发人/.test(cfg.issuer) ? cfg.issuer : ('签发人：' + cfg.issuer)); }
    if (cfg.redLineEnabled) { marks.redLine = lines.length; lines.push(''); }
    var blanks = parseInt(cfg.blankAfterLine, 10) || 0;
    for (var b = 0; b < blanks; b++) { marks.blanks.push(lines.length); lines.push(''); }

    var block = lines.join('\r') + '\r';
    var r = doc.Range(0, 0);
    r.Text = block;

    var paras = doc.Paragraphs;
    if (marks.organ >= 0) styleRedOrgan(paras.Item(marks.organ + 1), cfg);
    if (marks.docNo >= 0) styleRedDocNo(paras.Item(marks.docNo + 1), cfg, params);
    if (marks.issuer >= 0) styleRedIssuer(paras.Item(marks.issuer + 1), cfg, params);
    if (marks.redLine >= 0) styleRedLineParagraph(paras.Item(marks.redLine + 1), cfg);
    var body = params.fonts.body;
    for (var i = 0; i < marks.blanks.length; i++) {
      try {
        var bp = paras.Item(marks.blanks[i] + 1);
        var pf = bp.Format;
        resetParaIndents(pf);
        setLineSpacing(pf, body.lineHeight);
        setParaSpacing(pf);
        bp.Range.Font.Size = body.size;
      } catch (eBlank) {}
    }
  }

  /* ---------------- 导出 ---------------- */

  root.SXWps = {
    formatAll: formatAll,
    formatSelection: formatSelection,
    applyRedhead: applyRedhead,
    getApp: getApp,
    // 暴露给测试用
    _internal: {
      findReplace: findReplace,
      buildFooter: buildFooter,
      styleSpecForRole: styleSpecForRole,
      isOrganText: isOrganText
    }
  };
})(typeof window !== 'undefined' ? window : globalThis);
