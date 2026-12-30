'use strict';
/*
 * mock-wps.js —— 用纯 JS 模拟 WPS 文字对象模型，供 Node 测试 engine-wps.js 的逻辑正确性。
 * 只模拟 engine 实际调用到的属性/方法。
 */

class MockFont {
  constructor() {
    this.NameFarEast = '宋体'; this.NameAscii = 'Calibri'; this.NameOther = 'Calibri';
    this.Size = 10.5; this.Bold = 0; this.Color = -16777216; this.Spacing = 0; this.Scaling = 100;
  }
}

class MockBorders {
  constructor() { this.Enable = 0; this.bottom = { LineStyle: 0, LineWidth: 0, Color: 0 }; }
  Item(idx) { return this.bottom; }
}

class MockParagraphFormat {
  constructor() {
    this.Alignment = 3; this.LineSpacingRule = 0; this.LineSpacing = 12;
    this.FirstLineIndent = 0; this.CharacterUnitFirstLineIndent = 0;
    this.LeftIndent = 0; this.RightIndent = 0; this.SpaceBefore = 0; this.SpaceAfter = 0;
    this.Borders = new MockBorders();
  }
}

class MockParagraph {
  constructor(doc, text, opts = {}) {
    this.doc = doc;
    this.text = text;
    this.inTable = !!opts.inTable;
    this.Format = new MockParagraphFormat();
    this.Format.Alignment = opts.align != null ? opts.align : 3;
    this.font = new MockFont();
    const self = this;
    this.Range = {
      get Text() { return self.text + '\r'; },
      set Text(v) { self.text = String(v).replace(/\r$/, ''); },
      get Start() { return self.doc.startOf(self); },
      get End() { return self.doc.startOf(self) + self.text.length + 1; },
      Information(k) { return (k === 12 && self.inTable) ? -1 : 0; },
      Tables: { Count: 0 },
      get Font() { return self.font; }
    };
  }
}

class MockSimpleRange {
  constructor(doc, opts = {}) {
    this.doc = doc; this.isInsertAtStart = !!opts.insertAtStart;
    this.find = { Execute: (...args) => { doc.findCalls.push({ range: opts.label || 'doc', args }); return true; } };
  }
  get Find() { return this.find; }
  get Text() { return this.doc.fullText(); }
  set Text(v) {
    if (!this.isInsertAtStart) return;
    // 在文首插入红头块
    const parts = String(v).split('\r');
    if (parts.length && parts[parts.length - 1] === '') parts.pop();
    const newParas = parts.map(t => new MockParagraph(this.doc, t));
    this.doc.paras = newParas.concat(this.doc.paras);
    this.doc.reflow();
  }
  get Font() {
    const doc = this.doc;
    return {
      set Bold(v) { doc.boldOps.push({ start: this._s, end: this._e, bold: v }); },
      set Size(v) {}, set Color(v) {}, set NameFarEast(v) {}, set NameAscii(v) {}, set NameOther(v) {}
    };
  }
}

class MockFooterRange {
  constructor(footer) {
    this.footer = footer; this.Start = 0; this.End = 0;
    this.Fields = { Add: (r, type, text, pres) => { footer.fieldsAdded++; footer.text = footer.text.replace('0', '1'); } };
  }
  get Text() { return this.footer.text; }
  set Text(v) { this.footer.text = String(v); }
  get Font() { return this.footer.font; }
  get ParagraphFormat() { return this.footer.pf; }
}

class MockFooter {
  constructor() {
    this.text = ''; this.fieldsAdded = 0; this.font = {}; this.pf = {};
    this.PageNumbers = { NumberStyle: 0 }; this.Shapes = { Count: 0 };
    this.LinkToPrevious = true;
  }
  get Range() { return new MockFooterRange(this); }
}

class MockSection {
  constructor() {
    this.PageSetup = {
      PaperSize: 0, TopMargin: 72, BottomMargin: 72, LeftMargin: 90, RightMargin: 90,
      HeaderDistance: 42.55, FooterDistance: 49.6, LayoutMode: 2, LinesPage: 44, CharsLine: 39,
      OddAndEvenPagesHeaderFooter: 0, DifferentFirstPageHeaderFooter: 0
    };
    this.footers = [new MockFooter(), new MockFooter(), new MockFooter()];
    this.Footers = { Item: (i) => this.footers[i - 1] };
  }
  get PageSetupRef() { return this.PageSetup; }
}

class MockDoc {
  constructor(texts, opts = {}) {
    this.findCalls = [];
    this.boldOps = [];
    this.fontOps = [];
    this.paras = [];
    this.paras = texts.map(t => new MockParagraph(this, typeof t === 'string' ? t : t.text, typeof t === 'string' ? {} : t));
    this.sections = opts.sections || [new MockSection()];
    this.reflow();
  }
  reflow() { /* start offsets computed on demand */ }
  startOf(para) {
    let pos = 0;
    for (const p of this.paras) {
      if (p === para) return pos;
      pos += p.text.length + 1;
    }
    return -1;
  }
  fullText() { return this.paras.map(p => p.text + '\r').join(''); }
  get Paragraphs() {
    const doc = this;
    return { get Count() { return doc.paras.length; }, Item: (i) => doc.paras[i - 1] };
  }
  get Content() { return new MockSimpleRange(this, { label: 'content' }); }
  Range(start, end) {
    if (start === 0 && end === 0) return new MockSimpleRange(this, { insertAtStart: true });
    const probe = new MockSimpleRange(this, { label: 'range' });
    // 记录 keyword 加粗区间：通过 Font.Bold setter 记录
    probe.Font.Bold = undefined;
    const doc = this;
    const rec = (prop, v) => { if (v !== undefined) doc.fontOps.push({ start, end, prop, value: v }); };
    return {
      get Font() {
        return {
          set Bold(v) { if (v !== undefined) { doc.boldOps.push({ start, end, bold: v }); rec('Bold', v); } },
          set Size(v) { rec('Size', v); },
          set Color(v) { rec('Color', v); },
          set NameFarEast(v) { rec('NameFarEast', v); },
          set NameAscii(v) { rec('NameAscii', v); },
          set NameOther(v) { rec('NameOther', v); }
        };
      },
      set Text(v) {}
    };
  }
  get Sections() { const doc = this; return { get Count() { return doc.sections.length; }, Item: (i) => doc.sections[i - 1] }; }
}

class MockSelectionRange {
  constructor(doc, from, to) { this.doc = doc; this.from = from; this.to = to; }
  get Paragraphs() {
    const doc = this.doc; const items = doc.paras.slice(this.from - 1, this.to);
    return { get Count() { return items.length; }, Item: (i) => items[i - 1] };
  }
  get Find() { const doc = this.doc; return { Execute: (...args) => { doc.findCalls.push({ range: 'sel', args }); return true; } }; }
}

class MockApp {
  constructor(doc) {
    this.ActiveDocument = doc;
    this.undoRecords = [];
    this.UndoRecord = {
      StartCustomRecord: (n) => { this.undoRecords.push(['start', n]); },
      EndCustomRecord: () => { this.undoRecords.push(['end']); }
    };
    this.Selection = { Type: 1, Range: null };
  }
  CentimetersToPoints(v) { return v * 28.3464566929; }
}

function makeSelection(app, doc, from, to) {
  app.Selection = { Type: 2, Range: new MockSelectionRange(doc, from, to) };
}

module.exports = { MockDoc, MockApp, MockParagraph, MockFooter, MockSection, MockSelectionRange, makeSelection };
