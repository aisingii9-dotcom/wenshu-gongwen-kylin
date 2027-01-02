/* 文枢公文排版助手 核心库
 * 直接操作 WPS 当前打开的文档，兼容 .docx / .doc / .wps
 * 依赖：WPS JS 加载项环境（wps 全局对象）
 */
var GW = (function () {
  'use strict';

  // ---------------------------------------------------------------- 常量
  var E = (typeof wps !== 'undefined' && wps.Enum) ? wps.Enum : {};
  var C = {
    alignLeft: 0, alignCenter: 1, alignRight: 2, alignJustify: 3, alignDistribute: 4,
    lineSingle: 0, lineExactly: 4, lineMultiple: 5,
    lineWidth225: 18, lineWidth150: 12, lineWidth050: 4,
    colorRed: 255, colorAuto: -16777216,
    fieldPage: 33, fieldNumPages: 26, fieldEmpty: -1,
    borderBottom: -3, borderTop: -1, borderLeft: -2, borderRight: -4,
    borderHorizontal: -5, borderVertical: -6,
    lineStyleNone: 0, lineStyleSingle: 1,
    replaceAll: 2, replaceOne: 1,
    wrapNone: 3, wrapBehind: 5,
    shapeCenter: -999995,
    fmtDoc97: 0, fmtDocx: 16, fmtPDF: 17,
    outlineBody: 10,
    emphasizeDot: 1, emphasizeNone: 0,
    collapseEnd: 0, collapseStart: 1,
    protectRead: 3, protectComments: 1, protectForms: 2, protectRevisions: 0,
    noProtection: -1
  };

  // ---------------------------------------------------------------- 默认配置
  var DEFAULTS = {
    top: 37, bottom: 35, left: 28, right: 26, header: 15, footer: 24.7,
    lines: 22, chars: 28, useGrid: true,
    fontTitle: '方正小标宋简体',
    fontH1: '黑体',
    fontH2: '楷体_GB2312',
    fontH3: '仿宋_GB2312',
    fontH4: '仿宋_GB2312',
    fontBody: '仿宋_GB2312',
    fontHead: '黑体',
    fontSigner: '楷体_GB2312',
    fontFoot: '仿宋_GB2312',
    fontPage: '宋体',
    fontLatin: 'Times New Roman',
    sizeTitle: 22,
    sizeHeading: 16,
    sizeBody: 16,
    sizeFoot: 14,
    sizePage: 14,
    autoPage: true, autoTitle: true, autoHeading: true, autoBody: true,
    autoIndent: true, autoSign: true, autoPageNumber: true, autoClean: true,
    pageNumberMode: 'outside',    // 国标：单页码居右、双页码居左
    // 行距：fixed=固定值（默认 30 磅），grid=单倍行距贴文档网格（每页 22 行）
    lineSpacingMode: 'fixed',
    lineSpacingPt: 30,
    // GB/T 9704 段落间距：标题后空 1 行；正文后空 2 行到落款；有附件时正文与附件空 1 行、附件与落款空 2 行
    blankAfterTitle: 1,
    blankBeforeSign: 2,
    blankBeforeAttach: 1,
    autoSpacing: true,
    sealPath: ''
  };

  var STORE_KEY = 'gw_gongwen_config_v1';
  var cfg = null;

  function clone(o) {
    var r = {};
    for (var k in o) if (o.hasOwnProperty(k)) r[k] = o[k];
    return r;
  }

  /** 读取配置。每次都读存储，不走内存缓存 ——
   *  设置对话框与主页面是两套 JS 环境，必须拿到最新值。 */
  function loadConfig() {
    var c = clone(DEFAULTS);
    var raw = null;
    try { raw = wps.PluginStorage.getItem(STORE_KEY); } catch (e1) { raw = null; }
    if (!raw) {
      try { raw = localStorage.getItem(STORE_KEY); } catch (e2) { raw = null; }
    }
    if (raw) {
      try {
        var o = JSON.parse(raw);
        for (var k in o) if (o.hasOwnProperty(k) && c.hasOwnProperty(k)) c[k] = o[k];
      } catch (e3) { /* 配置损坏，回退默认 */ }
    }
    cfg = c;
    return c;
  }

  /** 保存配置。两个存储都写：对话框页面与主页面可能不共享其中一个。 */
  function saveConfig(newCfg) {
    cfg = newCfg || loadConfig();
    var s = JSON.stringify(cfg);
    try { wps.PluginStorage.setItem(STORE_KEY, s); } catch (e1) { /* 忽略 */ }
    try { localStorage.setItem(STORE_KEY, s); } catch (e2) { /* 忽略 */ }
    return cfg;
  }

  function resetConfig() {
    cfg = clone(DEFAULTS);
    saveConfig(cfg);
    return cfg;
  }

  // ---------------------------------------------------------------- 基础工具
  function app() { return wps.WpsApplication(); }

  function doc() {
    try { return app().ActiveDocument; } catch (e) { return null; }
  }

  // 通知不弹窗：写状态栏（1.0.6）
  function alert(msg) {
    try { app().StatusBar = '【文枢】' + String(msg).replace(/\n/g, ' '); } catch (e) { /* 忽略 */ }
  }

  // 使用说明/关于：用户主动点击查看，保留弹窗
  function popup(msg) {
    try { wps.alert(msg); return; } catch (e1) {
      try { window.alert(msg); } catch (e2) { /* 忽略 */ }
    }
  }

  function needDoc() {
    var d = doc();
    if (!d) { alert('请先在 WPS 中打开一个文档。'); return null; }
    return d;
  }

  function mm2pt(mm) { return mm * 72 / 25.4; }

  /** 段落纯文本（去掉段落标记、制表符、单元格标记） */
  function textOf(p) {
    var t = '';
    try { t = p.Range.Text || ''; } catch (e) { return ''; }
    return t.replace(/[\r\n\u0007\u000b\f\u0001\u0013\u0014\u0015]/g, '');
  }

  function trim(s) { return String(s).replace(/^[\s\u3000]+|[\s\u3000]+$/g, ''); }

  function inTable(p) {
    try { return p.Range.Tables.Count > 0; } catch (e) { return false; }
  }

  /** 正文层段落（非表格内），返回 Paragraph 对象数组 */
  function bodyParagraphs(d) {
    var out = [];
    var n = 0;
    try { n = d.Paragraphs.Count; } catch (e) { return out; }
    for (var i = 1; i <= n; i++) {
      var p = d.Paragraphs.Item(i);
      if (!inTable(p)) out.push(p);
    }
    return out;
  }

  function paragraphsOf(d) {
    var out = [];
    var n = 0;
    try { n = d.Paragraphs.Count; } catch (e) { return out; }
    for (var i = 1; i <= n; i++) out.push(d.Paragraphs.Item(i));
    return out;
  }

  function begin() {
    try { app().ScreenUpdating = false; } catch (e) { /* 忽略 */ }
  }

  function end() {
    try { app().ScreenUpdating = true; } catch (e) { /* 忽略 */ }
  }


  function guard(fn, name) {
    var d = needDoc();
    if (!d) return false;
    begin();
    try { app().UndoRecord.StartCustomRecord('文枢'); } catch (e0) { /* 旧版无此 API */ }
    try {
      var r = fn(d);
      try { app().UndoRecord.EndCustomRecord(); } catch (e1) { /* 忽略 */ }
      end();
      if (typeof r === 'string' && r) alert(r);
      return true;
    } catch (e) {
      try { app().UndoRecord.EndCustomRecord(); } catch (e2) { /* 忽略 */ }
      end();
      alert((name || '操作') + '失败：' + e);
      return false;
    }
  }

  // ---------------------------------------------------------------- 格式设置
  function setFont(rng, o) {
    var f = rng.Font;
    if (o.east) f.NameFarEast = o.east;
    if (o.latin) { f.NameAscii = o.latin; f.NameOther = o.latin; }
    if (o.size) { f.Size = o.size; }
    if (o.bold !== undefined) f.Bold = o.bold ? -1 : 0;
    if (o.italic !== undefined) f.Italic = o.italic ? -1 : 0;
    if (o.color !== undefined) f.Color = o.color;
    if (o.underline !== undefined) f.Underline = o.underline;
  }

  function setPara(p, o) {
    var f = p.Format;
    if (o.align !== undefined) f.Alignment = o.align;
    if (o.firstLineChars !== undefined) f.CharacterUnitFirstLineIndent = o.firstLineChars;
    if (o.leftChars !== undefined) f.CharacterUnitLeftIndent = o.leftChars;
    if (o.rightChars !== undefined) f.CharacterUnitRightIndent = o.rightChars;
    if (o.lineRule !== undefined) f.LineSpacingRule = o.lineRule;
    if (o.lineSpacing !== undefined) f.LineSpacing = o.lineSpacing;
    if (o.spaceBefore !== undefined) f.SpaceBefore = o.spaceBefore;
    if (o.spaceAfter !== undefined) f.SpaceAfter = o.spaceAfter;
    if (o.grid !== undefined) f.DisableLineHeightGrid = o.grid ? false : true;
    if (o.outline !== undefined) f.OutlineLevel = o.outline;
    if (o.keepWithNext !== undefined) f.KeepWithNext = o.keepWithNext ? -1 : 0;
    if (o.pageBreakBefore !== undefined) f.PageBreakBefore = o.pageBreakBefore ? -1 : 0;
    // 公文里中文与数字/英文之间不加自动间距（如「2026年12月24日」不应被撑开）
    try {
      f.AddSpaceBetweenFarEastAndAlpha = 0;
      f.AddSpaceBetweenFarEastAndDigit = 0;
    } catch (e) { /* 部分版本不支持，忽略 */ }
  }

  /** 清空缩进（首行/左/右，单位与磅值都清） */
  function clearIndent(p) {
    var f = p.Format;
    f.CharacterUnitFirstLineIndent = 0;
    f.CharacterUnitLeftIndent = 0;
    f.CharacterUnitRightIndent = 0;
    f.FirstLineIndent = 0;
    f.LeftIndent = 0;
    f.RightIndent = 0;
  }

  /** 段落基本间距：段前段后 0。
   *  行距由配置决定：fixed=固定值（默认 30 磅），grid=单倍行距。
   *  grid 为 true 时贴文档网格；标题与落款应传 false，避免大字/数字被逐字拉开。 */
  function baseSpacing(p, grid, cfg) {
    var o = { spaceBefore: 0, spaceAfter: 0, grid: grid === undefined ? true : grid };
    var c = cfg || loadConfig();
    if (c.lineSpacingMode === 'fixed') {
      o.lineRule = C.lineExactly;
      o.lineSpacing = c.lineSpacingPt || 30;
      // 注意：DisableLineHeightGrid 只管「行」网格，字符网格是文档级的。
      // 关掉它字符就不再按 28 字/行对齐，所以保持 grid 原值。
    } else {
      o.lineRule = C.lineSingle;
    }
    setPara(p, o);
  }

  // ---------------------------------------------------------------- 公文格式
  function fmtTitle(p, c) {
    setFont(p.Range, { east: c.fontTitle, latin: c.fontLatin, size: c.sizeTitle, bold: false, italic: false, color: C.colorAuto });
    clearIndent(p);
    setPara(p, { align: C.alignCenter, outline: C.outlineBody });
    baseSpacing(p, false, c);  // 标题不贴网格
  }

  /** 正文格式。grid 传 false 用于落款（不贴网格，数字不被拉开）。 */
  function fmtBody(p, c, indent, grid) {
    setFont(p.Range, { east: c.fontBody, latin: c.fontLatin, size: c.sizeBody, bold: false, italic: false, color: C.colorAuto });
    clearIndent(p);
    setPara(p, { align: C.alignJustify, outline: C.outlineBody });
    if (indent) setPara(p, { firstLineChars: 2 });
    baseSpacing(p, grid, c);
  }

  function fmtHeading(p, level, c) {
    var font = level === 1 ? c.fontH1 : (level === 2 ? c.fontH2 : (level === 3 ? c.fontH3 : c.fontH4));
    setFont(p.Range, { east: font, latin: c.fontLatin, size: c.sizeHeading, bold: false, italic: false, color: C.colorAuto });
    clearIndent(p);
    setPara(p, { align: C.alignJustify, firstLineChars: 2, outline: level });
    baseSpacing(p, true, c);
  }

  function fmtSimple(p, c, key, sizeKey) {
    setFont(p.Range, { east: c[key], latin: c.fontLatin, size: c[sizeKey], bold: false, italic: false, color: C.colorAuto });
  }

  function fmtFoot(p, c) {
    setFont(p.Range, { east: c.fontFoot, latin: c.fontLatin, size: c.sizeFoot, bold: false, italic: false, color: C.colorAuto });
    clearIndent(p);
    setPara(p, { align: C.alignLeft });
    baseSpacing(p, true, c);
  }

  // ---------------------------------------------------------------- 页面设置
  /** 设置文档默认字体（Normal 样式）。
   *  必须先于文档网格设置：WPS 按默认字号换算每行字数的字符间距，
   *  顺序颠倒会算出错误的 charSpace，导致每行只排一半字数。 */
  function setDefaultFont(d, c) {
    try {
      var normal = d.Styles.Item(-1);       // wdStyleNormal
      var f = normal.Font;
      f.NameFarEast = c.fontBody;
      f.NameAscii = c.fontLatin;
      f.NameOther = c.fontLatin;
      f.Size = c.sizeBody;
      var pf = normal.ParagraphFormat;
      pf.SpaceBefore = 0;
      pf.SpaceAfter = 0;
      if (c.lineSpacingMode === 'fixed') {
        pf.LineSpacingRule = C.lineExactly;
        pf.LineSpacing = c.lineSpacingPt || 30;
        pf.DisableLineHeightGrid = true;
      } else {
        pf.LineSpacingRule = C.lineSingle;
        pf.DisableLineHeightGrid = false;
      }
      return true;
    } catch (e) {
      return false;
    }
  }

  function applyPageSetup(d, c) {
    // 1. 先定默认字体，网格的字符间距要以它为基准
    setDefaultFont(d, c);

    var n = d.Sections.Count;
    for (var i = 1; i <= n; i++) {
      var ps = d.Sections.Item(i).PageSetup;
      // 2. 纸张：A4
      if (ps.Orientation === 1) {
        ps.PageWidth = mm2pt(297);
        ps.PageHeight = mm2pt(210);
      } else {
        ps.PageWidth = mm2pt(210);
        ps.PageHeight = mm2pt(297);
      }
      // 3. 页边距
      ps.TopMargin = mm2pt(c.top);
      ps.BottomMargin = mm2pt(c.bottom);
      ps.LeftMargin = mm2pt(c.left);
      ps.RightMargin = mm2pt(c.right);
      ps.HeaderDistance = mm2pt(c.header);
      ps.FooterDistance = mm2pt(c.footer);
      // 4. 文档网格（放最后）
      if (c.useGrid) {
        ps.LayoutMode = 0;          // 先复位，避免沿用旧的字符间距
        ps.LayoutMode = 1;          // wdLayoutModeGrid
        ps.CharsLine = c.chars;
        ps.LinesPage = c.lines;
      } else {
        ps.LayoutMode = 0;
      }
    }
  }

  function contentWidthPt(c) { return mm2pt(210 - c.left - c.right); }

  // ---------------------------------------------------------------- 样式
  // 注意：WPS 以 styleId 作为样式名建样式，若 styleId 与显示名不同会生成两份。
  // 因此直接用中文显示名作为 styleId。
  var STYLES = [
    { id: '公文:标题', name: '公文:标题', role: 'title' },
    { id: '公文:1级标题', name: '公文:1级标题', role: 'h1' },
    { id: '公文:2级标题', name: '公文:2级标题', role: 'h2' },
    { id: '公文:3级标题', name: '公文:3级标题', role: 'h3' },
    { id: '公文:4级标题', name: '公文:4级标题', role: 'h4' },
    { id: '公文:正文', name: '公文:正文', role: 'body' },
    { id: '公文:正文(缩进)', name: '公文:正文(缩进)', role: 'bodyIndent' }
  ];

  function ensureStyles(d, c) {
    var created = 0;
    for (var i = 0; i < STYLES.length; i++) {
      var def = STYLES[i];
      var st = null;
      try { st = d.Styles.Item(def.id); } catch (e1) { st = null; }
      if (!st) {
        try { st = d.Styles.Add(def.id, 1); created++; } catch (e2) { continue; }
      }
      try { st.NameLocal = def.name; } catch (e3) { /* 忽略 */ }
      var font = c.fontBody, size = c.sizeBody;
      if (def.role === 'title') { font = c.fontTitle; size = c.sizeTitle; }
      else if (def.role === 'h1') { font = c.fontH1; size = c.sizeHeading; }
      else if (def.role === 'h2') { font = c.fontH2; size = c.sizeHeading; }
      else if (def.role === 'h3') { font = c.fontH3; size = c.sizeHeading; }
      else if (def.role === 'h4') { font = c.fontH4; size = c.sizeHeading; }
      try {
        var sf = st.Font;
        sf.NameFarEast = font;
        sf.NameAscii = c.fontLatin;
        sf.NameOther = c.fontLatin;
        sf.Size = size;
        sf.Bold = 0;
        sf.Italic = 0;
        sf.Color = C.colorAuto;
      } catch (e4) { /* 忽略 */ }
      var pf = st.ParagraphFormat;
      pf.SpaceBefore = 0;
      pf.SpaceAfter = 0;
      if (c.lineSpacingMode === 'fixed') {
        pf.LineSpacingRule = C.lineExactly;
        pf.LineSpacing = c.lineSpacingPt || 30;
        pf.DisableLineHeightGrid = true;
      } else {
        pf.LineSpacingRule = C.lineSingle;
        pf.DisableLineHeightGrid = false;
      }
      if (def.role === 'title') {
        pf.Alignment = C.alignCenter;
        pf.CharacterUnitFirstLineIndent = 0;
        pf.CharacterUnitLeftIndent = 0;
        pf.CharacterUnitRightIndent = 0;
        pf.OutlineLevel = C.outlineBody;
      } else {
        pf.Alignment = C.alignJustify;
        pf.CharacterUnitLeftIndent = 0;
        pf.CharacterUnitRightIndent = 0;
        pf.CharacterUnitFirstLineIndent = (def.role === 'bodyIndent' || def.role.indexOf('h') === 0) ? 2 : 0;
        pf.OutlineLevel = def.role === 'h1' ? 1 : def.role === 'h2' ? 2 : def.role === 'h3' ? 3 : def.role === 'h4' ? 4 : C.outlineBody;
      }
    }
    return created;
  }

  // ---------------------------------------------------------------- 识别规则
  var H1 = /^[一二三四五六七八九十百]+\s*[、.．]/;
  var H2 = /^[（(][一二三四五六七八九十百]+[）)]/;
  var H3 = /^[0-9０-９]+\s*[．.]/;
  var H4 = /^[（(][0-9０-９]+[）)]/;
  var DATE_AR = /^\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日$/;
  var DATE_CN = /^[二〇○零Oo0０Ｏｏ]{4}年[一二三四五六七八九十]{1,3}月[一二三四五六七八九十]{1,3}日$/;
  var ATTACH = /^附件\s*[0-9一二三四五六七八九十]*[：:．.]?/;
  var END_WORDS = ['通知', '决定', '意见', '报告', '请示', '批复', '函', '纪要',
    '公告', '通告', '通报', '命令', '议案', '决议', '方案', '办法', '规定', '细则'];

  function isDate(t) { return DATE_AR.test(t) || DATE_CN.test(t); }

  /** 句末标点：出现在句中即说明是正文而非标题 */
  var SENT_END = /[。！？；]/;

  /** 纯标题：带层级序号、较短、且句中不含句末标点 */
  function isPureHeading(t) {
    if (!(H1.test(t) || H2.test(t) || H3.test(t) || H4.test(t))) return false;
    if (t.length > 30) return false;
    return !SENT_END.test(t);
  }

  function headingLevel(t) {
    if (!(H1.test(t) || H2.test(t) || H3.test(t) || H4.test(t))) return 0;
    // 标题不会含句末标点；含则说明是被断行拆开的正文
    if (SENT_END.test(t)) return 0;
    if (t.length > 40) return 0;
    if (H1.test(t)) return 1;
    if (H2.test(t)) return 2;
    if (H3.test(t)) return 3;
    if (H4.test(t)) return 4;
    return 0;
  }

  function endsWithEndWord(t) {
    for (var i = 0; i < END_WORDS.length; i++) {
      if (t.length >= END_WORDS[i].length &&
          t.substring(t.length - END_WORDS[i].length) === END_WORDS[i]) return true;
    }
    return false;
  }

  /** 副标题：破折号开头（——xxx / --xxx），不含句末标点，如「——三论学习贯彻……」。
   *  属于标题结构段，不能参与 reflow 合并，否则会被并进正文首段。 */
  var SUBTITLE = /^[\u2014\u2013-]{2,}/;
  function isSubTitle(t) {
    if (!SUBTITLE.test(t)) return false;
    if (SENT_END.test(t)) return false;
    return t.length <= 60;
  }

  // ---------------------------------------------------------------- 文字工具
  function findReplace(d, findText, replText, wildcards, rng) {
    // UndoRecord 内 ReplaceAll 在 Mac Word 必崩溃，WPS 同步逐个替换（2026-12-31）
    var range = rng || d.Content;
    var f = range.Find;
    f.ClearFormatting();
    f.Replacement.ClearFormatting();
    f.Forward = true;
    f.Wrap = 0;
    f.MatchCase = false;
    f.MatchWholeWord = false;
    f.MatchWildcards = !!wildcards;
    var done = false, n = 0, lastStart = -1;
    var origEnd = range.End;  // 选区范围替换不得越界到全文（2027-01-03 修）
    while (f.Execute(findText, false, false, !!wildcards, false, false,
      true, 0, false, replText, C.replaceOne)) {
      done = true; n++;
      if (n > 100000 || range.Start === lastStart) break;
      lastStart = range.Start;
      range.Collapse(0);
      origEnd = Math.max(range.Start, origEnd + (replText.length - findText.length));
      range.End = Math.min(origEnd, d.Content.End);
      if (range.Start >= range.End) break;
    }
    f.MatchWildcards = false;
    return done;
  }

  /** 把第 i 段（i>=2）并入第 i-1 段。
   *  用一次 Range.Text 赋值替换「前段起 → 后段段落标记前」的整段内容，
   *  原子完成，不会因先插入后删除导致位置偏移而丢数据。 */
  function mergeParagraphAt(d, i) {
    var prev = d.Paragraphs.Item(i - 1);
    var cur = d.Paragraphs.Item(i);
    var t1 = textOf(prev);
    var t2 = textOf(cur);
    var start = prev.Range.Start;
    var end = cur.Range.End - 1;      // 不含后段的段落标记
    if (end <= start) return false;
    var r = d.Range(start, end);
    r.Text = t1 + t2;
    return true;
  }

  function reflow(d) {
    var merged = 0;
    for (var i = d.Paragraphs.Count; i >= 2; i--) {
      var cur = d.Paragraphs.Item(i);
      var prev = d.Paragraphs.Item(i - 1);
      if (inTable(cur) || inTable(prev)) continue;
      var t = trim(textOf(prev));
      var nt = trim(textOf(cur));
      if (!t || !nt) continue;

      // 前段已完结，不合并
      var last = t.charAt(t.length - 1);
      if ('。！？；”’》）」'.indexOf(last) >= 0) continue;

      // 结构段一律不参与合并
      if (isPureHeading(t) || isPureHeading(nt)) continue;   // 标题
      if (isSubTitle(t) || isSubTitle(nt)) continue;         // 副标题（——开头）
      if (last === '：' || last === ':') continue;            // 主送机关、附件说明等
      if (ATTACH.test(t) || ATTACH.test(nt)) continue;        // 附件说明
      if (isDate(t) || isDate(nt)) continue;                  // 成文日期
      if (endsWithEndWord(t)) continue;                       // 含文种的标题行
      if (t.length <= 20 && !SENT_END.test(t)) continue;      // 短机关名（落款署名）

      if (!mergeParagraphAt(d, i)) continue;
      merged++;
    }
    return merged;
  }

  function br2p(d) { return findReplace(d, '^l', '^p', false) ? 1 : 0; }

  /** 所有应删除的空白字符：半角空格、制表符、全角空格(U+3000)、
   *  EM SPACE(U+2003)、EN SPACE(U+2002)、不换行空格(U+00A0)、零宽空格(U+200B)等。
   *  不含段落标记 \r / 换行 \n，避免误删导致段落合并。 */
  var WS_ALL = /[\s\u200b]/;

  /** 在指定 Range 内删除所有空白字符，返回删除的字符数。
   *  从后往前删除，避免位置偏移；跳过段落/换行等结构控制符。 */
  function delSpaceInRange(d, rng) {
    var removed = 0;
    var raw = '';
    var start = 0;
    try {
      raw = rng.Text || '';
      start = rng.Start;
    } catch (e) { return 0; }
    var pos = [];
    for (var j = 0; j < raw.length; j++) {
      var ch = raw.charAt(j);
      // 排除段落标记、软回车、域/表格控制符等结构字符
      if (/[\r\n\u0007\u000b\f\u0001\u0013\u0014\u0015]/.test(ch)) continue;
      if (WS_ALL.test(ch)) pos.push(j);
    }
    for (var k = pos.length - 1; k >= 0; k--) {
      try { d.Range(start + pos[k], start + pos[k] + 1).Delete(); removed++; }
      catch (e2) { /* 忽略 */ }
    }
    return removed;
  }

  /** 删除全文所有空白字符（含表格内），返回删除的字符数。 */
  function delAllSpace(d) {
    return delSpaceInRange(d, d.Content);
  }

  /** 删除每段段首的空白字符。
   *  国标公文的段首缩进统一由「首行缩进 2 字符」控制，手工敲的段首空格必须清掉，
   *  否则会与首行缩进叠加。空白包括半角空格、全角空格(U+3000)、
   *  EM SPACE(U+2003，常见中文空格)、EN SPACE(U+2002)、不换行空格(U+00A0)、制表符等。
   *  从后往前遍历，避免删除引起后续段落 Start 偏移；跳过表格内段落。 */
  function delLeadingSpace(d) {
    var removed = 0;
    var n = 0;
    try { n = d.Paragraphs.Count; } catch (e) { return 0; }
    for (var i = n; i >= 1; i--) {
      var p = d.Paragraphs.Item(i);
      if (inTable(p)) continue;
      var raw = '';
      var start = 0;
      try {
        raw = p.Range.Text || '';
        start = p.Range.Start;
      } catch (e) { continue; }
      // \s 已含 U+2003/U+3000/U+00A0/制表符等，另补零宽空格 U+200B
      var m = /^[\s\u200b]+/.exec(raw);
      if (!m) continue;
      var len = m[0].length;
      try {
        d.Range(start, start + len).Delete();
        removed++;
      } catch (e) { /* 忽略 */ }
    }
    return removed;
  }

  function delEmptyParagraphs(d) {
    var removed = 0;
    for (var i = d.Paragraphs.Count; i >= 1; i--) {
      var p = d.Paragraphs.Item(i);
      if (inTable(p)) continue;
      if (trim(textOf(p)) === '') {
        try { d.Range(p.Range.Start, p.Range.End).Delete(); removed++; } catch (e) { /* 忽略 */ }
      }
    }
    return removed;
  }

  function delGraphics(d) {
    var n = 0;
    try {
      while (d.InlineShapes.Count > 0) { d.InlineShapes.Item(1).Delete(); n++; }
    } catch (e) { /* 忽略 */ }
    try {
      for (var i = d.Shapes.Count; i >= 1; i--) {
        var s = d.Shapes.Item(i);
        var t = 0;
        try { t = s.Type; } catch (e2) { t = 0; }
        // 13=msoPicture 11=msoLinkedPicture 3=图表 24=SmartArt
        if (t === 13 || t === 11 || t === 3 || t === 24) { s.Delete(); n++; }
      }
    } catch (e3) { /* 忽略 */ }
    return n;
  }

  function delHyperlinks(d) {
    var n = 0;
    try {
      while (d.Hyperlinks.Count > 0) { d.Hyperlinks.Item(1).Delete(); n++; }
    } catch (e) { /* 忽略 */ }
    return n;
  }

  function addSpaceBetween(d) {
    findReplace(d, '([一-龥])([A-Za-z0-9])', '\\1 \\2', true);
    findReplace(d, '([A-Za-z0-9])([一-龥])', '\\1 \\2', true);
    return true;
  }

  var E2C = [[',', '，'], [';', '；'], [':', '：'], ['?', '？'], ['!', '！'],
    ['(', '（'], [')', '）'], ['[', '［'], [']', '］']];
  var C2E = [['，', ','], ['；', ';'], ['：', ':'], ['？', '?'], ['！', '!'],
    ['（', '('], ['）', ')'], ['［', '['], ['］', ']']];

  function punctConvert(d, pairs) {
    for (var i = 0; i < pairs.length; i++) {
      // 跳过 URL 中的半角字符
      findReplace(d, pairs[i][0], pairs[i][1], false);
    }
    return true;
  }

  function bracketToHex(d) {
    findReplace(d, '[\\[【]([0-9]{1,4})[\\]】]', '〔\\1〕', true);
    return true;
  }

  var CIRCLED = ['', '①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩',
    '⑪', '⑫', '⑬', '⑭', '⑮', '⑯', '⑰', '⑱', '⑲', '⑳'];

  function numToCircled(d) {
    var sel = app().Selection;
    var r = sel.Range;
    var t = r.Text || '';
    if (!trim(t)) { alert('请先选中要转换的数字（1-20）。'); return 0; }
    var n = 0;
    var out = t.replace(/\d+/g, function (m) {
      var v = parseInt(m, 10);
      if (v >= 1 && v <= 20) { n++; return CIRCLED[v]; }
      return m;
    });
    if (n === 0) { alert('选中内容里没有 1-20 之间的数字。'); return 0; }
    var keep = r.Start;
    r.Text = out;
    try { d.Range(keep, keep + out.length).Select(); } catch (e) { /* 忽略 */ }
    return n;
  }

  function clearColor(d) {
    var ps = paragraphsOf(d);
    for (var i = 0; i < ps.length; i++) {
      try { ps[i].Range.Font.Color = C.colorAuto; } catch (e) { /* 忽略 */ }
    }
    return true;
  }

  function delHeaderLine(d) {
    var n = 0;
    for (var i = 1; i <= d.Sections.Count; i++) {
      var hs = [d.Sections.Item(i).Headers.Item(1), d.Sections.Item(i).Headers.Item(2),
        d.Sections.Item(i).Headers.Item(3)];
      for (var k = 0; k < hs.length; k++) {
        try {
          var r = hs[k].Range;
          if (!r.Text || trim(r.Text) === '') {
            var bs = r.ParagraphFormat.Borders;
            for (var b = -1; b >= -6; b--) {
              try { bs.Item(b).LineStyle = C.lineStyleNone; n++; } catch (e) { /* 忽略 */ }
            }
          }
        } catch (e2) { /* 忽略 */ }
      }
    }
    return n;
  }

  // ---------------------------------------------------------------- 插入
  function insertDate(d, c) {
    var now = new Date();
    var text = now.getFullYear() + '年' + (now.getMonth() + 1) + '月' + now.getDate() + '日';
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);
    sel.TypeParagraph();
    sel.TypeText(text);
    var p = sel.Paragraphs.Item(1);
    fmtBody(p, c, false);
    setPara(p, { align: C.alignRight, rightChars: 4 });
    return text;
  }

  function insertRedLine(d, c) {
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);
    sel.TypeParagraph();
    var p = sel.Paragraphs.Item(1);
    setFont(p.Range, { size: 1 });
    clearIndent(p);
    setPara(p, { align: C.alignLeft, spaceBefore: 2, spaceAfter: 2, lineRule: C.lineSingle, grid: false });
    var b = p.Borders.Item(C.borderBottom);
    b.LineStyle = C.lineStyleSingle;
    b.LineWidth = C.lineWidth225;
    b.Color = C.colorRed;
    return true;
  }

  function insertFootLine(d, c, rows) {
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);
    sel.TypeParagraph();
    var p = sel.Paragraphs.Item(1);
    var r = p.Range;
    r.Collapse(C.collapseStart);
    var t = d.Tables.Add(r, rows, 1);
    var w = contentWidthPt(c);
    try {
      t.PreferredWidthType = 3;   // wdPreferredWidthPoints
      t.PreferredWidth = w;
      t.Columns.Item(1).Width = w;
    } catch (e) { /* 忽略 */ }
    var bs = t.Borders;
    bs.Item(C.borderTop).LineStyle = C.lineStyleSingle;
    bs.Item(C.borderTop).LineWidth = C.lineWidth050;
    bs.Item(C.borderBottom).LineStyle = C.lineStyleSingle;
    bs.Item(C.borderBottom).LineWidth = C.lineWidth050;
    bs.Item(C.borderLeft).LineStyle = C.lineStyleNone;
    bs.Item(C.borderRight).LineStyle = C.lineStyleNone;
    bs.Item(C.borderVertical).LineStyle = C.lineStyleNone;
    if (rows > 1) {
      bs.Item(C.borderHorizontal).LineStyle = C.lineStyleSingle;
      bs.Item(C.borderHorizontal).LineWidth = C.lineWidth050;
    } else {
      bs.Item(C.borderHorizontal).LineStyle = C.lineStyleNone;
    }
    for (var i = 1; i <= rows; i++) {
      try {
        t.Rows.Item(i).HeightRule = 1;   // wdRowHeightAtLeast
        t.Rows.Item(i).Height = mm2pt(10);
        var cell = t.Cell(i, 1);
        cell.VerticalAlignment = 1;
        fmtFoot(cell.Range.Paragraphs.Item(1), c);
      } catch (e2) { /* 忽略 */ }
    }
    return true;
  }

  /** 构建页脚页码。
   *  GB/T 9704-2012：页码用 4 号半角宋体阿拉伯数字，数字左右各放一条一字线；
   *  单页码居右空一字，双页码居左空一字。 */
  function buildFooter(d, f, c, mode) {
    var r = f.Range;
    r.Text = '';
    var r1 = f.Range;
    r1.Collapse(C.collapseStart);
    var fld = null;
    try { fld = d.Fields.Add(r1, C.fieldPage); } catch (e1) {
      try { fld = f.Range.Fields.Add(r1, C.fieldPage); } catch (e2) { fld = null; }
    }
    // 数字左右各放一条一字线
    try { f.Range.InsertBefore('— '); } catch (e3) { /* 忽略 */ }
    try {
      var re = f.Range;
      var pos = re.End - 1;      // 段落标记之前
      var tail = f.Range;
      tail.SetRange(pos, pos);
      tail.InsertAfter(' —');
    } catch (e4) { /* 忽略 */ }

    var rr = f.Range;
    setFont(rr, { east: c.fontPage, latin: c.fontLatin, size: c.sizePage, color: C.colorAuto });
    var pf = rr.ParagraphFormat;
    pf.SpaceBefore = 0;
    pf.SpaceAfter = 0;
    pf.LineSpacingRule = C.lineSingle;   // 页码始终单倍，不受正文行距影响
    pf.DisableLineHeightGrid = true;
    pf.CharacterUnitLeftIndent = 0;
    pf.CharacterUnitRightIndent = 0;
    pf.CharacterUnitFirstLineIndent = 0;
    pf.FirstLineIndent = 0;
    pf.LeftIndent = 0;
    pf.RightIndent = 0;
    if (mode === 'odd') {
      // 单页码居右空一字
      pf.Alignment = C.alignRight;
      pf.CharacterUnitRightIndent = 1;
    } else if (mode === 'even') {
      // 双页码居左空一字
      pf.Alignment = C.alignLeft;
      pf.CharacterUnitLeftIndent = 1;
    } else {
      pf.Alignment = C.alignCenter;
    }
    return !!fld;
  }

  /** mode: 'outside' 单页右双页左（国标默认）｜'center' 全部居中 */
  function insertPageNumbers(d, c, mode) {
    var n = d.Sections.Count;
    for (var i = 1; i <= n; i++) {
      var sec = d.Sections.Item(i);
      var ps = sec.PageSetup;
      if (mode === 'outside') {
        ps.OddAndEvenPagesHeaderFooter = true;
        ps.DifferentFirstPageHeaderFooter = false;
        // WdHeaderFooterIndex: 1=Primary(奇数页), 2=FirstPage(首页), 3=EvenPages(偶数页)
        buildFooter(d, sec.Footers.Item(1), c, 'odd');
        buildFooter(d, sec.Footers.Item(3), c, 'even');
      } else {
        ps.OddAndEvenPagesHeaderFooter = false;
        ps.DifferentFirstPageHeaderFooter = false;
        buildFooter(d, sec.Footers.Item(1), c, 'center');
      }
    }
    return true;
  }


  // 图片排版（惯例，非国标条款）：居中、宽度不超版心、图下图题仿宋四号居中
  function formatImages(d, c) {
    var maxW = mm2pt(210 - c.left - c.right);
    var n = 0;
    for (var i = 1; i <= d.InlineShapes.Count; i++) {
      var sh = d.InlineShapes.Item(i);
      try {
        if (sh.Width > maxW) { var r = maxW / sh.Width; sh.Width = maxW; sh.Height = sh.Height * r; }
      } catch (e) { /* 忽略 */ }
      var para = sh.Range.Paragraphs.Item(1);
      setPara(para, { align: C.alignCenter });
      try { para.Format.FirstLineIndent = 0; para.Format.CharacterUnitFirstLineIndent = 0; } catch (e2) {}
      // 图题：下一段已是图题则格式化，否则插入
      var next = null;
      try { next = para.Next(); } catch (e3) {}
      var nt = next ? trim(textOf(next)) : '';
      if (!/^图\s*\d+/.test(nt)) {
        var rng = para.Range;
        rng.Collapse(0);
        rng.InsertParagraphAfter();
        next = para.Next();
        next.Range.InsertBefore('图' + i + ' ');
      }
      fmtBody(next, c, false, false);
      try { next.Range.Font.Size = c.sizeFoot; } catch (e4) {}
      setPara(next, { align: C.alignCenter });
      try { next.Format.FirstLineIndent = 0; next.Format.CharacterUnitFirstLineIndent = 0; } catch (e5) {}
      n++;
    }
    return n;
  }

  function insertSeal(d, c, linkOnly) {
    var path = trim(c.sealPath || '');
    if (!path) { alert('请先在「排版设置」里指定公章图片路径。'); return false; }
    var sel = app().Selection;
    var anchor = sel.Paragraphs.Item(1);
    var s = d.Shapes.AddPicture(path, false, !linkOnly, 0, 0, mm2pt(42), mm2pt(42));
    try {
      s.WrapFormat.Type = C.wrapBehind;
      s.RelativeHorizontalPosition = 0;   // 页边距
      s.RelativeVerticalPosition = 2;    // 段落
      s.Left = C.shapeCenter;
      s.Top = mm2pt(-10);
      s.LockAspectRatio = -1;
      s.Width = mm2pt(42);
    } catch (e) { /* 忽略 */ }
    try { s.Anchor = anchor.Range; } catch (e2) { /* 忽略 */ }
    return true;
  }

  function insertPageBreak(d) {
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);
    sel.InsertBreak(7);   // wdPageBreak
    return true;
  }

  function insertLandscape(d, c) {
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);
    sel.InsertBreak(2);   // wdSectionBreakNextPage
    var n = d.Sections.Count;
    applyPageSetup(d, c);
    var ps = d.Sections.Item(n).PageSetup;
    ps.Orientation = 1;
    ps.PageWidth = mm2pt(297);
    ps.PageHeight = mm2pt(210);
    if (c.useGrid) { ps.LayoutMode = 1; ps.CharsLine = c.chars; ps.LinesPage = c.lines; }
    return true;
  }

  /** 在指定段落前插入 n 个空段落，并套用正文格式。
   *  做法：先插入全部空段，再从 p 往前逐个格式化文本为空的段落，
   *  直到遇到第一个非空段为止。这样不依赖插入顺序，也不会漏掉任何一个。
   *  调用方应倒序调用（从后往前），防止影响尚未处理的段落引用。 */
  function insertBlankBefore(d, p, n, c) {
    if (!p || !(n > 0)) return 0;
    var made = 0;
    for (var i = 0; i < n; i++) {
      try {
        p.Range.InsertParagraphBefore();
        made++;
      } catch (e) {
        break;
      }
    }
    if (!made) return 0;

    // 统一格式化 p 之前的连续空段
    try {
      var cnt = d.Paragraphs.Count;
      var anchor = p.Range.Start;
      var fixed = 0;
      for (var k = cnt; k >= 1 && fixed < made; k--) {
        var cand = d.Paragraphs.Item(k);
        if (cand.Range.Start >= anchor) continue;      // 跳过 p 及其之后
        if (trim(textOf(cand)) !== '') break;          // 遇到内容段，停止
        fmtBody(cand, c, false, false);
        setPara(cand, { align: C.alignLeft });
        fixed++;
      }
    } catch (e2) { /* 忽略 */ }
    return made;
  }

  // ---------------------------------------------------------------- 公文部件（版头）
  /** 发文机关标志字体：方正小标宋简体、红色、36 磅（GB/T 9704） */
  function applyOrgFont(rng, c) {
    setFont(rng, { east: c.fontTitle, latin: c.fontLatin, size: 36,
      bold: false, italic: false, color: C.colorRed });
  }

  /** 插入一个空段落并返回它 */
  function newParagraphAtSelection(d) {
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);
    sel.TypeParagraph();
    return sel.Paragraphs.Item(1);
  }

  /** 版头：单行发文机关
   *  结构：上方 3 个空行 + 居中红色大字（发文机关名称）+ 下方 3 个空行。
   *  用普通段落而非浮动文本框，便于用户直接改字，也兼容各版本 WPS。 */
  function insertHeadSingle(d, c, orgName) {
    var name = trim(orgName || '');
    if (!name) name = '请在此输入发文机关名称';
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);

    // 上方 3 个空行
    for (var i = 0; i < 3; i++) {
      var bp = newParagraphAtSelection(d);
      setFont(bp.Range, { east: c.fontBody, latin: c.fontLatin, size: c.sizeBody, color: C.colorAuto });
      clearIndent(bp);
      setPara(bp, { align: C.alignCenter, lineRule: C.lineSingle, grid: false,
        spaceBefore: 0, spaceAfter: 0 });
    }

    // 发文机关标志：红色、36 磅、分散对齐撑满版心
    // 用 TypeText 写入（Range.Text 赋值会重置格式），随后对所在段落设格式
    var sel2 = app().Selection;
    sel2.Collapse(C.collapseEnd);
    sel2.TypeText(name);
    var p = sel2.Paragraphs.Item(1);
    applyOrgFont(p.Range, c);
    clearIndent(p);
    setPara(p, { align: C.alignDistribute, lineRule: C.lineSingle, grid: false,
      spaceBefore: 0, spaceAfter: 0, outline: C.outlineBody });

    // 下方 3 个空行
    for (var k = 0; k < 3; k++) {
      var ep = newParagraphAtSelection(d);
      setFont(ep.Range, { east: c.fontBody, latin: c.fontLatin, size: c.sizeBody, color: C.colorAuto });
      clearIndent(ep);
      setPara(ep, { align: C.alignCenter, lineRule: C.lineSingle, grid: false,
        spaceBefore: 0, spaceAfter: 0 });
    }
    return true;
  }

  /** 版头：联合发文机关
   *  结构：无边框 2 列表格，左格为发文机关名称（可回车分多个），右格为「文件」。
   *  单元格垂直居中、分散对齐；行高 1926 twips（约 96 磅）。 */
  function insertHeadMulti(d, c, orgName) {
    var name = trim(orgName || '');
    if (!name) name = '此处输入单位名称';
    var sel = app().Selection;
    sel.Collapse(C.collapseEnd);
    sel.TypeParagraph();
    var anchor = sel.Paragraphs.Item(1);
    var r = anchor.Range;
    r.Collapse(C.collapseStart);

    var t = d.Tables.Add(r, 1, 2);
    var contentW = contentWidthPt(c);         // 版心宽度（磅）
    var leftW = contentW * 7090 / (7090 + 1701);
    var rightW = contentW - leftW;

    try {
      t.PreferredWidthType = 3;                // wdPreferredWidthPoints
      t.PreferredWidth = contentW;
      t.Columns.Item(1).Width = leftW;
      t.Columns.Item(2).Width = rightW;
      t.Rows.Alignment = 0;                    // wdAlignRowLeft
      t.Rows.Item(1).HeightRule = 1;           // wdRowHeightAtLeast
      t.Rows.Item(1).Height = 1926 / 20;       // twips → 磅
    } catch (e) { /* 忽略 */ }

    // 无边框
    var bs = t.Borders;
    var sides = [C.borderTop, C.borderLeft, C.borderBottom, C.borderRight,
      C.borderHorizontal, C.borderVertical];
    for (var i = 0; i < sides.length; i++) {
      try { bs.Item(sides[i]).LineStyle = C.lineStyleNone; } catch (e2) { /* 忽略 */ }
    }
    try {
      t.TopPadding = 0; t.BottomPadding = 0;
      t.LeftPadding = 0; t.RightPadding = 0;
    } catch (e3) { /* 忽略 */ }

    // 左格：发文机关名称
    try {
      var c1 = t.Cell(1, 1);
      c1.VerticalAlignment = 1;                // wdCellAlignVerticalCenter
      c1.Range.Text = name;
      applyOrgFont(c1.Range, c);
      var ps1 = c1.Range.Paragraphs;
      for (var a = 1; a <= ps1.Count; a++) {
        var cp = ps1.Item(a);
        clearIndent(cp);
        setPara(cp, { align: C.alignDistribute, lineRule: C.lineSingle, grid: false,
          spaceBefore: 0, spaceAfter: 0, outline: C.outlineBody });
      }
    } catch (e4) { /* 忽略 */ }

    // 右格：「文件」
    try {
      var c2 = t.Cell(1, 2);
      c2.VerticalAlignment = 1;
      c2.Range.Text = '文件';
      applyOrgFont(c2.Range, c);
      var ps2 = c2.Range.Paragraphs;
      for (var b = 1; b <= ps2.Count; b++) {
        var cq = ps2.Item(b);
        clearIndent(cq);
        setPara(cq, { align: C.alignDistribute, lineRule: C.lineSingle, grid: false,
          spaceBefore: 0, spaceAfter: 0, outline: C.outlineBody });
      }
    } catch (e5) { /* 忽略 */ }

    return true;
  }

  /** 版头：函线（红色横线）
   *  position: 'top' 上沿（发文机关标志下方）｜'bottom' 下沿（页面底部）
   *  用红色 2.25 磅边框线实现，跨版心宽度。 */
  function insertLetterLine(d, c, position) {
    var p = newParagraphAtSelection(d);
    setFont(p.Range, { size: 1 });
    clearIndent(p);
    setPara(p, { align: C.alignLeft, lineRule: C.lineSingle, grid: false,
      spaceBefore: position === 'bottom' ? 12 : 2, spaceAfter: 2 });
    var b = p.Borders.Item(C.borderBottom);
    b.LineStyle = C.lineStyleSingle;
    b.LineWidth = C.lineWidth225;
    b.Color = C.colorRed;
    return true;
  }

  /** 装订线：页面左侧竖向点划线
   *  用浮动直线形状实现，锚定在页边距、纵向贯穿版心。 */
  function insertBindLine(d, c) {
    try {
      var sel = app().Selection;
      var anchor = sel.Paragraphs.Item(1);
      var s = d.Shapes.AddLine(0, 0, 0, mm2pt(225));
      try {
        s.WrapFormat.Type = C.wrapNone;
        s.RelativeHorizontalPosition = 0;   // 页边距
        s.RelativeVerticalPosition = 0;     // 页边距
        s.Left = 0;
        s.Top = 0;
        s.Width = 0;
        s.Height = mm2pt(225);
        s.Line.ForeColor.RGB = 0;           // 黑
        s.Line.Weight = 0.75;
        s.Line.DashStyle = 4;               // msoLineDashDot
      } catch (e2) { /* 忽略 */ }
      try { s.Anchor = anchor.Range; } catch (e3) { /* 忽略 */ }
      return true;
    } catch (e) {
      // 兜底：用竖线边框的窄表格模拟
      try {
        var p = newParagraphAtSelection(d);
        setFont(p.Range, { size: 1 });
        clearIndent(p);
        setPara(p, { align: C.alignLeft, lineRule: C.lineSingle, grid: false });
        var b = p.Borders.Item(C.borderLeft);
        b.LineStyle = C.lineStyleSingle;
        b.LineWidth = C.lineWidth050;
        b.Color = 0;
        return true;
      } catch (e4) {
        return false;
      }
    }
  }

  // ---------------------------------------------------------------- 一键排版
  function autoFormat(d, c) {
    var rep = { title: 0, recipient: 0, headings: 0, body: 0, attach: 0, sign: 0, date: 0, empty: 0, reflow: 0,
      leadSpace: 0, blankTitle: 0, blankAttach: 0, blankSign: 0 };

    // 1. 清理
    if (c.autoClean) {
      br2p(d);
      rep.leadSpace = delLeadingSpace(d);
      findReplace(d, '([，。；：、！？）】》”’])\\s+', '\\1', true);
      bracketToHex(d);
      rep.empty = delEmptyParagraphs(d);
      // 软回车转段落会把一句话拆成两段，需重排合并回来
      rep.reflow = reflow(d);
      // 合并后可能残留空段，再清一次
      rep.empty += delEmptyParagraphs(d);
    }

    // 2. 版面
    if (c.autoPage) {
      applyPageSetup(d, c);
      ensureStyles(d, c);
    }

    var paras = bodyParagraphs(d);
    var texts = [];
    for (var i = 0; i < paras.length; i++) texts.push(trim(textOf(paras[i])));
    var idxs = [];
    for (var j = 0; j < paras.length; j++) if (texts[j]) idxs.push(j);
    if (!idxs.length) return rep;

    // 3. 主标题
    var start = 0;
    var anchorAfterTitle = null;   // 标题后第一个非空段（在其前插空行）
    var anchorBeforeAttach = null; // 第一个附件说明段
    var anchorBeforeSign = null;   // 落款首段（署名或日期）
    if (c.autoTitle) {
      var t0 = texts[idxs[0]];
      if (t0.length <= 60 && !isDate(t0) && !ATTACH.test(t0) &&
          t0.charAt(t0.length - 1) !== '：' && t0.charAt(t0.length - 1) !== ':') {
        var titleIdx = [idxs[0]];
        var combined = t0;
        var k = 1;
        while (k < idxs.length && combined.length < 60 && !endsWithEndWord(combined)) {
          var nt = texts[idxs[k]];
          // 副标题（——开头）作为标题的一部分吸收，不受 25 字限制
          if (isSubTitle(nt)) {
            titleIdx.push(idxs[k]);
            combined += nt;
            k++;
            break;   // 副标题后不再继续并入其它段
          }
          if (nt.length > 25 || isDate(nt) || headingLevel(nt) || ATTACH.test(nt) ||
              nt.charAt(nt.length - 1) === '：' || nt.charAt(nt.length - 1) === ':') break;
          titleIdx.push(idxs[k]);
          combined += nt;
          k++;
        }
        for (var a = 0; a < titleIdx.length; a++) {
          fmtTitle(paras[titleIdx[a]], c);
          try { paras[titleIdx[a]].Style = d.Styles.Item('公文:标题'); } catch (e) { /* 忽略 */ }
          rep.title++;
        }
        // 标题之后第一个非空段：标题与正文之间要空行
        if (k < idxs.length) anchorAfterTitle = paras[idxs[k]];
        start = k;
      }
    }

    // 4. 主送机关
    if (start < idxs.length) {
      var tr = texts[idxs[start]];
      if ((tr.charAt(tr.length - 1) === '：' || tr.charAt(tr.length - 1) === ':') &&
          tr.length <= 60 && !headingLevel(tr)) {
        fmtBody(paras[idxs[start]], c, false, false);
        setPara(paras[idxs[start]], { align: C.alignLeft });
        try { paras[idxs[start]].Style = d.Styles.Item('公文:正文'); } catch (e) { /* 忽略 */ }
        rep.recipient++;
        start++;
      }
    }

    // 5. 找成文日期（最后一个日期段）；autoSign 关则不识别落款，日期/署名按正文处理
    var datePos = -1;
    for (var m = c.autoSign ? idxs.length - 1 : start - 1; m >= start; m--) {
      if (isDate(texts[idxs[m]])) { datePos = m; break; }
    }

    var signDone = {};
    // 6. 逐段处理
    for (var q = start; q < idxs.length; q++) {
      var pi = idxs[q];
      var t = texts[pi];
      var p = paras[pi];
      if (q === datePos) {
        // 落款不贴文档网格，否则数字会被逐字拉开
        fmtBody(p, c, false, false);
        setPara(p, { align: C.alignRight, rightChars: 4 });
        try { p.Style = d.Styles.Item('公文:正文'); } catch (e) { /* 忽略 */ }
        rep.date++;
        anchorBeforeSign = p;      // 默认落款首段是日期
        // 署名（联合发文多行，最多 6 行，与 Word 版对齐）
        for (var sq = q - 1, signN = 0; sq >= start && signN < 6; sq--, signN++) {
          var prevI = idxs[sq];
          var pt = texts[prevI];
          var last = pt.charAt(pt.length - 1);
          if (!(pt.length <= 30 && !headingLevel(pt) && !ATTACH.test(pt) &&
              '。；，：:;、'.indexOf(last) < 0)) break;
          var rc = 4 + (t.length - pt.length) / 2;
          if (rc < 0) rc = 0;
          fmtBody(paras[prevI], c, false, false);
          setPara(paras[prevI], { align: C.alignRight, rightChars: rc });
          try { paras[prevI].Style = d.Styles.Item('公文:正文'); } catch (e2) { /* 忽略 */ }
          rep.sign++;
          anchorBeforeSign = paras[prevI];
          signDone[sq] = true;
        }
        continue;
      }
      if (signDone[q]) continue;
      if (ATTACH.test(t)) {
        fmtBody(p, c, false, false);
        setPara(p, { align: C.alignLeft, leftChars: 2 });
        try { p.Style = d.Styles.Item('公文:正文'); } catch (e) { /* 忽略 */ }
        rep.attach++;
        if (!anchorBeforeAttach) anchorBeforeAttach = p;
        continue;
      }
      var lv = c.autoHeading ? headingLevel(t) : 0;
      if (lv) {
        fmtHeading(p, lv, c);
        try { p.Style = d.Styles.Item('公文:' + lv + '级标题'); } catch (e) { /* 忽略 */ }
        rep.headings++;
        continue;
      }
      if (c.autoBody) {
        fmtBody(p, c, c.autoIndent);
        try { p.Style = d.Styles.Item(c.autoIndent ? '公文:正文(缩进)' : '公文:正文'); } catch (e) { /* 忽略 */ }
        rep.body++;
      }
    }

    // 7. 段落间距（GB/T 9704）
    //    标题与正文空 1 行；正文与落款空 2 行；
    //    有附件时：正文与附件说明空 1 行，附件说明与落款空 2 行。
    //    必须倒序插入（从后往前），否则前面的插入会让后面的段落引用失效。
    if (c.autoSpacing) {
      var nSign = c.blankBeforeSign === undefined ? 2 : c.blankBeforeSign;
      var nAttach = c.blankBeforeAttach === undefined ? 1 : c.blankBeforeAttach;
      var nTitle = c.blankAfterTitle === undefined ? 1 : c.blankAfterTitle;
      if (anchorBeforeSign) rep.blankSign = insertBlankBefore(d, anchorBeforeSign, nSign, c);
      if (anchorBeforeAttach) rep.blankAttach = insertBlankBefore(d, anchorBeforeAttach, nAttach, c);
      if (anchorAfterTitle) rep.blankTitle = insertBlankBefore(d, anchorAfterTitle, nTitle, c);
    }

    // 8. 颜色恢复
    if (c.autoClean) clearColor(d);

    // 9. 页码（国标：单页右、双页左）
    if (c.autoPageNumber) insertPageNumbers(d, c, c.pageNumberMode || 'outside');

    return rep;
  }

  // ---------------------------------------------------------------- 作用于选区
  function selectionParagraphs(d) {
    var sel = app().Selection;
    var out = [];
    try {
      var n = sel.Paragraphs.Count;
      for (var i = 1; i <= n; i++) out.push(sel.Paragraphs.Item(i));
    } catch (e) { /* 忽略 */ }
    if (!out.length) {
      var p = sel.Paragraphs.Item(1);
      if (p) out.push(p);
    }
    return out;
  }

  /** 选区是否只覆盖段落的一部分（不是整段、也不是跨多段的完整段落）。
   *  典型场景：段首小标题（如「一、xxx」）只选中几个字再点「一级标题」，
   *  应只改选中的文字，不能把整段都套成标题样式。 */
  function isPartialSelection(d) {
    var sel = app().Selection;
    var st = 0, en = 0;
    try { st = sel.Start; en = sel.End; } catch (e) { return false; }
    if (en <= st) return false;
    var ps = selectionParagraphs(d);
    if (!ps.length) return false;
    for (var i = 0; i < ps.length; i++) {
      var pr = ps[i].Range;
      var pStart = 0, pEnd = 0;
      try { pStart = pr.Start; pEnd = pr.End; } catch (e2) { return false; }
      var textEnd = pEnd;
      try {
        // 段落 Range 默认含段末回车符，去掉它才是段落正文的结束位置
        if (String(pr.Text).slice(-1) === '\r') textEnd = pEnd - 1;
      } catch (e3) { /* 忽略 */ }
      if (st > pStart || en < textEnd) return true;
    }
    return false;
  }

  /** 对选中的局部文字按标题级别设置字符格式（字体/字号/颜色），不改动段落格式。
   *  返回选中的字数；非局部选区（整段/多段）返回 0，由调用方走整段格式化。 */
  function headingOnSelection(d, level) {
    if (!isPartialSelection(d)) return 0;
    var c = loadConfig();
    var font = level === 1 ? c.fontH1 : (level === 2 ? c.fontH2 : (level === 3 ? c.fontH3 : c.fontH4));
    var r = app().Selection.Range;
    setFont(r, { east: font, latin: c.fontLatin, size: c.sizeHeading, bold: false, italic: false, color: C.colorAuto });
    var n = 0;
    try { n = String(r.Text).replace(/[\r\n\u000b]/g, '').length; } catch (e) { n = 0; }
    return n || 1;
  }

  /** 局部选区点字体菜单：只改选中文字字体/字号，不动整段。返回字数，非局部返回 0。 */
  function fontOnSelection(d, key, sizeKey) {
    if (!isPartialSelection(d)) return 0;
    var c = loadConfig();
    var r = app().Selection.Range;
    setFont(r, { east: c[key], latin: c.fontLatin, size: c[sizeKey], bold: false, italic: false, color: C.colorAuto });
    var n = 0;
    try { n = String(r.Text).replace(/[\r\n\u000b]/g, '').length; } catch (e) { n = 0; }
    return n || 1;
  }

  /** 有选区用选区，否则全文正文段落 */
  function targetParagraphs(d) {
    var sel = app().Selection;
    var st = 0, en = 0;
    try { st = sel.Start; en = sel.End; } catch (e) { st = 0; en = 0; }
    if (en > st) {
      var ps = selectionParagraphs(d);
      if (ps.length) return ps;
    }
    return bodyParagraphs(d);
  }

  function targetRange(d) {
    var sel = app().Selection;
    try { if (sel.End > sel.Start) return sel.Range; } catch (e) { /* 忽略 */ }
    return d.Content;
  }

  // ---------------------------------------------------------------- 副本 / 保护
  function extOf(path) {
    var i = path.lastIndexOf('.');
    return i >= 0 ? path.substring(i).toLowerCase() : '';
  }

  function basePath(d) {
    var full = d.FullName || '';
    var i = full.lastIndexOf('/');
    var dir = i >= 0 ? full.substring(0, i) : '';
    var name = i >= 0 ? full.substring(i + 1) : full;
    var dot = name.lastIndexOf('.');
    var stem = dot > 0 ? name.substring(0, dot) : name;
    return { dir: dir, stem: stem, full: full };
  }

  function saveCopy(d, kind) {
    var b = basePath(d);
    if (!b.dir) { alert('文档尚未保存到磁盘，无法生成副本。'); return false; }
    var out = '';
    if (kind === 'pdf') {
      out = b.dir + '/' + b.stem + '.pdf';
      d.ExportAsFixedFormat(out, C.fmtPDF);
      alert('已生成 PDF 副本：\n' + out);
      return true;
    }
    if (kind === 'doc' || kind === 'wps') {
      out = b.dir + '/' + b.stem + (kind === 'doc' ? '.doc' : '.wps');
      var orig = d.FullName;
      var origFmt = extOf(orig) === '.docx' ? C.fmtDocx : C.fmtDoc97;
      try {
        d.SaveAs2(out, kind === 'doc' ? C.fmtDoc97 : C.fmtDoc97);
        d.SaveAs2(orig, origFmt);
      } catch (e) {
        alert('生成副本失败：' + e);
        return false;
      }
      alert('已生成副本：\n' + out);
      return true;
    }
    if (kind === 'png' || kind === 'jpg') {
      try {
        out = b.dir + '/' + b.stem + '.' + kind;
        var orig2 = d.FullName;
        var origFmt2 = extOf(orig2) === '.docx' ? C.fmtDocx : C.fmtDoc97;
        d.SaveAs2(out, kind === 'png' ? 25 : 26);
        try { d.SaveAs2(orig2, origFmt2); } catch (e3) { /* 导出后切回原文件失败则保持现状 */ }
        alert('已生成图片副本：\n' + out);
        return true;
      } catch (e2) {
        alert('当前 WPS 版本不支持整篇导出为图片。\n请在 WPS 中使用「文件 → 输出为图片」。');
        return false;
      }
    }
    return false;
  }

  function protectDoc(d, type, pwd) {
    try { d.Protect({ Password: pwd || '', Type: type }); return true; }
    catch (e1) {
      try { d.Protect(pwd || '', type); return true; } catch (e2) {
        alert('限制编辑失败：' + e2);
        return false;
      }
    }
  }

  function unprotectDoc(d, pwd) {
    try { d.Unprotect({ Password: pwd || '' }); return true; }
    catch (e1) {
      try { d.Unprotect(pwd || ''); return true; } catch (e2) {
        alert('取消限制编辑失败：' + e2);
        return false;
      }
    }
  }

  function setPassword(d, openPwd, writePwd) {
    try {
      d.Password = openPwd || '';
      d.WritePassword = writePwd || '';
      d.Save();
      return true;
    } catch (e) {
      alert('设置密码失败：' + e);
      return false;
    }
  }

  // ---------------------------------------------------------------- 导出
  return {
    C: C, DEFAULTS: DEFAULTS,
    loadConfig: loadConfig, saveConfig: saveConfig, resetConfig: resetConfig,
    app: app, doc: doc, alert: alert, popup: popup, needDoc: needDoc,
    textOf: textOf, trim: trim, inTable: inTable,
    bodyParagraphs: bodyParagraphs, paragraphsOf: paragraphsOf,
    targetParagraphs: targetParagraphs, targetRange: targetRange,
    selectionParagraphs: selectionParagraphs,
    isPartialSelection: isPartialSelection, headingOnSelection: headingOnSelection, fontOnSelection: fontOnSelection,
    setFont: setFont, setPara: setPara, clearIndent: clearIndent, baseSpacing: baseSpacing,
    fmtTitle: fmtTitle, fmtBody: fmtBody, fmtHeading: fmtHeading,
    fmtSimple: fmtSimple, fmtFoot: fmtFoot,
    applyPageSetup: applyPageSetup, ensureStyles: ensureStyles,
    contentWidthPt: contentWidthPt, mm2pt: mm2pt,
    headingLevel: headingLevel, isDate: isDate,
    findReplace: findReplace, reflow: reflow, br2p: br2p,
    delAllSpace: delAllSpace, delSpaceInRange: delSpaceInRange, delEmptyParagraphs: delEmptyParagraphs,
    delGraphics: delGraphics, delHyperlinks: delHyperlinks,
    addSpaceBetween: addSpaceBetween, punctConvert: punctConvert,
    E2C: E2C, C2E: C2E,
    bracketToHex: bracketToHex, numToCircled: numToCircled,
    clearColor: clearColor, delHeaderLine: delHeaderLine,
    insertDate: insertDate, insertRedLine: insertRedLine,
    insertHeadSingle: insertHeadSingle, insertHeadMulti: insertHeadMulti,
    insertLetterLine: insertLetterLine, insertBindLine: insertBindLine,
    insertFootLine: insertFootLine, insertPageNumbers: insertPageNumbers,
    insertSeal: insertSeal, formatImages: formatImages, insertPageBreak: insertPageBreak,
    insertLandscape: insertLandscape,
    autoFormat: autoFormat, saveCopy: saveCopy,
    protectDoc: protectDoc, unprotectDoc: unprotectDoc, setPassword: setPassword,
    guard: guard, begin: begin, end: end
  };
})();
