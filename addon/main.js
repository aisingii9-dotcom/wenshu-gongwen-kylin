/* 文枢公文排版助手 功能区回调
 * 所有 onAction 回调必须挂在 window 上，WPS 通过名字查找。
 */
function gwUrlPath() {
  var e = document.scripts;
  for (var i = 0; i < e.length; i++) {
    var src = e[i].src;
    if (src && src.indexOf('gw-core.js') >= 0) {
      return src.substring(0, src.lastIndexOf('/'));
    }
  }
  return '';
}

function Ribbon_Load(ribbon) {
  try { wps.ribbonUI = ribbon; } catch (e) { /* 忽略 */ }
  return true;
}

// ------------------------------------------------------------------ 版面
function gwAutoFormat(control) {
  GW.guard(function (d) {
    var c = GW.loadConfig();
    GW.snapshot(d);
    GW.autoFormat(d, c);
    // 完成不弹窗，失败由 guard 弹窗报错
  }, '一键排版');
}

function gwUndoFormat(control) {
  GW.guard(function (d) { return GW.undoFormat(d); }, '撤销排版');
}

function gwTogglePane(control) {
  try {
    // 模态对话框：弹出在屏幕中央，应用或取消后关闭
    // 签名 ShowDialog(url, 标题, 宽, 高, 模态)
    var url = gwUrlPath() + '/pane.html';
    wps.ShowDialog(url, '排版设置', 800, 680, true);
    return true;
  } catch (e) {
    GW.alert('打开排版设置失败：' + e);
    return false;
  }
}

function gwIndent(control) {
  GW.guard(function (d) {
    var ps = GW.targetParagraphs(d);
    for (var i = 0; i < ps.length; i++) {
      GW.setPara(ps[i], { firstLineChars: 2, leftChars: 0 });
    }
    return '已设置首行缩进 2 字符（' + ps.length + ' 段）。';
  }, '中文缩进');
}

function gwFlatten(control) {
  GW.guard(function (d) {
    var ps = GW.targetParagraphs(d);
    for (var i = 0; i < ps.length; i++) GW.clearIndent(ps[i]);
    return '已取消缩进（' + ps.length + ' 段）。';
  }, '段落顶格');
}

function gwHeadNoLine(control) {
  GW.guard(function (d) {
    var n = GW.delHeaderLine(d);
    return n ? '已清除页眉横线。' : '页眉中没有需要清除的横线。';
  }, '删除页眉横线');
}

// ------------------------------------------------------------------ 排版工具
function gwReflow(control) {
  GW.guard(function (d) {
    var n = GW.reflow(d);
    return n ? '已合并 ' + n + ' 处错误断行。' : '没有发现需要合并的断行。';
  }, '断行重排');
}

function gwBr2p(control) {
  GW.guard(function (d) {
    GW.br2p(d);
    return '软回车已转换为段落。';
  }, '换行符转回车');
}

function gwDelSpace(control) {
  GW.guard(function (d) {
    var n = GW.delAllSpace(d);
    return '已删除全部空白字符（空格、全角空格、制表符等）共 ' + n + ' 处。';
  }, '删除所有空白');
}

function gwDelSelSpace(control) {
  GW.guard(function (d) {
    var sel = GW.app().Selection;
    if (sel.End <= sel.Start) return '请先选中要处理的范围。';
    var n = GW.delSpaceInRange(d, sel.Range);
    return '已删除选定范围内的空白字符共 ' + n + ' 处。';
  }, '删除空格');
}

function gwDelEmpty(control) {
  GW.guard(function (d) {
    var n = GW.delEmptyParagraphs(d);
    return n ? '已删除 ' + n + ' 个空段落。' : '文档中没有空段落。';
  }, '删除空行');
}

function gwDelGraphic(control) {
  GW.guard(function (d) {
    var n = GW.delGraphics(d);
    return n ? '已删除 ' + n + ' 个图片/图表对象。' : '文档中没有图片或图表。';
  }, '删除图片图表');
}

function gwDelLinks(control) {
  GW.guard(function (d) {
    var n = GW.delHyperlinks(d);
    return n ? '已删除 ' + n + ' 个超链接。' : '文档中没有超链接。';
  }, '删除超链接');
}

function gwAddSpace(control) {
  GW.guard(function (d) {
    GW.addSpaceBetween(d);
    return '已在中英文之间添加空格。';
  }, '中英文加空格');
}

function gwE2C(control) {
  GW.guard(function (d) {
    GW.punctConvert(d, GW.E2C);
    return '半角标点已转换为全角。';
  }, '标点英转中');
}

function gwC2E(control) {
  GW.guard(function (d) {
    GW.punctConvert(d, GW.C2E);
    return '全角标点已转换为半角。';
  }, '标点中转英');
}

function gwClearColor(control) {
  GW.guard(function (d) {
    GW.clearColor(d);
    return '字体颜色已恢复为自动。';
  }, '颜色恢复');
}

// ------------------------------------------------------------------ 标题与文字格式
function gwTitle(control) {
  GW.guard(function (d) {
    var c = GW.loadConfig();
    var ps = GW.targetParagraphs(d);
    for (var i = 0; i < ps.length; i++) GW.fmtTitle(ps[i], c);
    return '已设置为公文标题（' + ps.length + ' 段）。';
  }, '公文标题');
}

function gwTitleHei(control) {
  GW.guard(function (d) {
    var c = GW.loadConfig();
    var ps = GW.targetParagraphs(d);
    for (var i = 0; i < ps.length; i++) {
      GW.fmtTitle(ps[i], c);
      GW.setFont(ps[i].Range, { east: '黑体' });
    }
    return '已设置为二号黑体标题（' + ps.length + ' 段）。';
  }, '二号黑体标题');
}

function gwBody(control) {
  GW.guard(function (d) {
    var c = GW.loadConfig();
    var ps = GW.targetParagraphs(d);
    for (var i = 0; i < ps.length; i++) GW.fmtBody(ps[i], c, true);
    return '已设置为正文格式（' + ps.length + ' 段）。';
  }, '正文');
}

function gwHeading(level) {
  return function (control) {
    GW.guard(function (d) {
      // 只选中段落里的小标题几个字时，只改选中文字，不动整段
      var partial = GW.headingOnSelection(d, level);
      if (partial) {
        return '已将选中的 ' + partial + ' 个字设为 ' + level + ' 级标题字体（段落格式未改动）。';
      }
      var c = GW.loadConfig();
      var ps = GW.targetParagraphs(d);
      for (var i = 0; i < ps.length; i++) GW.fmtHeading(ps[i], level, c);
      return '已设置为 ' + level + ' 级标题（' + ps.length + ' 段）。';
    }, '标题格式');
  };
}
function gwH1(control) { return gwHeading(1)(control); }
function gwH2(control) { return gwHeading(2)(control); }
function gwH3(control) { return gwHeading(3)(control); }
function gwH4(control) { return gwHeading(4)(control); }

function gwEmphasis(control) {
  GW.guard(function (d) {
    var r = GW.targetRange(d);
    var cur = 0;
    try { cur = r.Font.EmphasisMark; } catch (e) { cur = 0; }
    var next = cur ? GW.C.emphasizeNone : GW.C.emphasizeDot;
    r.Font.EmphasisMark = next;
    try { control && wps.ribbonUI && wps.ribbonUI.InvalidateControl('gwUnderDot'); } catch (e2) { /* 忽略 */ }
    return next ? '已添加着重号。' : '已取消着重号。';
  }, '着重号');
}

function gwHidden(control) {
  GW.guard(function (d) {
    var r = GW.targetRange(d);
    var cur = 0;
    try { cur = r.Font.Hidden; } catch (e) { cur = 0; }
    r.Font.Hidden = cur ? false : true;
    return cur ? '已取消隐藏。' : '已设为隐藏文字。';
  }, '隐藏文字');
}

function gwFontSwitch(from, to) {
  return function (control) {
    GW.guard(function (d) {
      var n = d.Paragraphs.Count;
      var cnt = 0;
      for (var i = 1; i <= n; i++) {
        var r = d.Paragraphs.Item(i).Range;
        var cur = '';
        try { cur = r.Font.NameFarEast; } catch (e) { cur = ''; }
        if (cur === from) { r.Font.NameFarEast = to; cnt++; }
      }
      return cnt ? '已将 ' + cnt + ' 段的字体由「' + from + '」替换为「' + to + '」。'
        : '文档中没有使用「' + from + '」的段落。';
    }, '字体替换');
  };
}
function gwFS2GB(control) { return gwFontSwitch('仿宋', '仿宋_GB2312')(control); }
function gwGB2FS(control) { return gwFontSwitch('仿宋_GB2312', '仿宋')(control); }
function gwKT2GB(control) { return gwFontSwitch('楷体', '楷体_GB2312')(control); }
function gwGB2KT(control) { return gwFontSwitch('楷体_GB2312', '楷体')(control); }
function gwBS2HT(control) { return gwFontSwitch('方正小标宋简体', '黑体')(control); }
function gwHT2BS(control) { return gwFontSwitch('黑体', '方正小标宋简体')(control); }

function gwNum2Txt(control) {
  GW.guard(function (d) {
    d.Content.ListFormat.ConvertNumbersToText();
    return '自动编号已转换为文字。';
  }, '编号转文字');
}

function gwSimpleFont(key, sizeKey, label) {
  return function (control) {
    GW.guard(function (d) {
      var n = GW.fontOnSelection(d, key, sizeKey);
      if (n) return '已将选中文字设为' + label + '（段落格式未改动）。';
      var c = GW.loadConfig();
      var ps = GW.targetParagraphs(d);
      for (var i = 0; i < ps.length; i++) GW.fmtSimple(ps[i], c, key, sizeKey);
      return '已设置为' + label + '（' + ps.length + ' 段）。';
    }, label);
  };
}
function gwFontHead(control) { return gwSimpleFont('fontHead', 'sizeHeading', '三号黑体')(control); }
function gwFontSigner(control) { return gwSimpleFont('fontSigner', 'sizeHeading', '三号楷体')(control); }
function gwFontFoot(control) { return gwSimpleFont('fontFoot', 'sizeFoot', '四号仿宋')(control); }

function gwStyles(control) {
  GW.guard(function (d) {
    var c = GW.loadConfig();
    GW.ensureStyles(d, c);
    return '公文专用样式已生成，可在「样式」面板中选用。';
  }, '公文样式');
}

// ------------------------------------------------------------------ 插入
function gwDate(control) {
  GW.guard(function (d) {
    var t = GW.insertDate(d, GW.loadConfig());
    return '已插入日期：' + t;
  }, '插入日期');
}

function gwLandscape(control) {
  GW.guard(function (d) {
    GW.insertLandscape(d, GW.loadConfig());
    return '已插入横向页面。';
  }, '插入横页');
}

function gwPageBreak(control) {
  GW.guard(function (d) {
    GW.insertPageBreak(d);
    return '已插入分页符。';
  }, '插入分页符');
}

// ------------------------------------------------------------------ 公文部件
function gwHeadSingle(control) {
  var d = GW.needDoc();
  if (!d) return false;
  var name = window.prompt('请输入发文机关名称：', '');
  if (name === null) return false;
  GW.guard(function (doc) {
    GW.insertHeadSingle(doc, GW.loadConfig(), name);
    return '已插入单行发文机关标志。请把占位文字改成实际机关名称。';
  }, '单行发文机关');
  return true;
}

function gwHeadMulti(control) {
  var d = GW.needDoc();
  if (!d) return false;
  var name = window.prompt(
    '请输入发文机关名称（多个机关用换行分隔）：', '');
  if (name === null) return false;
  GW.guard(function (doc) {
    GW.insertHeadMulti(doc, GW.loadConfig(), name);
    return '已插入联合发文机关标志。左格可回车分多个机关。';
  }, '联合发文机关');
  return true;
}

function gwLetterTop(control) {
  GW.guard(function (doc) {
    GW.insertLetterLine(doc, GW.loadConfig(), 'top');
    return '已插入红色函线（上沿）。';
  }, '函线');
  return true;
}

function gwLetterBottom(control) {
  GW.guard(function (doc) {
    GW.insertLetterLine(doc, GW.loadConfig(), 'bottom');
    return '已插入红色函线（下沿）。';
  }, '函线');
  return true;
}

function gwBindLine(control) {
  GW.guard(function (doc) {
    var ok = GW.insertBindLine(doc, GW.loadConfig());
    return ok ? '已插入装订线。' : '';
  }, '装订线');
  return true;
}

function gwRedLine(control) {
  GW.guard(function (d) {
    GW.insertRedLine(d, GW.loadConfig());
    return '已插入红色间隔线。';
  }, '间隔线');
}

function gwFootLine1(control) {
  GW.guard(function (d) {
    GW.insertFootLine(d, GW.loadConfig(), 1);
    return '已插入单行版记线。';
  }, '版记线');
}

function gwFootLine2(control) {
  GW.guard(function (d) {
    GW.insertFootLine(d, GW.loadConfig(), 2);
    return '已插入双行版记线。';
  }, '版记线');
}

function gwPageNumCenter(control) {
  GW.guard(function (d) {
    GW.insertPageNumbers(d, GW.loadConfig(), 'center');
    return '已插入居中页码（— 1 —）。';
  }, '页码');
}

function gwPageNumOutside(control) {
  GW.guard(function (d) {
    GW.insertPageNumbers(d, GW.loadConfig(), 'outside');
    return '已插入外侧页码（奇数页右侧，偶数页左侧）。';
  }, '页码');
}

function gwImageFormat(control) {
  GW.guard(function (d) {
    var n = GW.formatImages(d, GW.loadConfig());
    return n ? '已排版 ' + n + ' 张图片（居中、限宽版心、图题）。' : '文档中没有嵌入式图片。';
  }, '图片排版');
}

function gwSeal(control) {
  GW.guard(function (d) {
    var ok = GW.insertSeal(d, GW.loadConfig(), false);
    return ok ? '已插入公章图片。' : '';
  }, '公章');
}

function gwInsertSymbol(sym) {
  return function (control) {
    GW.guard(function (d) {
      var sel = GW.app().Selection;
      sel.TypeText(sym);
      return '';
    }, '插入符号');
  };
}
var GW_SYMS = ['㎡', 'm³', '‰', '℃', '·', '……', '、', '——', '～', '〔〕',
  '《》', '〈〉', '＋', '－', '×', '÷', '①', '②', '③', '④', '⑤',
  '⑥', '⑦', '⑧', '⑨', '⑩', '□', '★'];
for (var gwI = 0; gwI < GW_SYMS.length; gwI++) {
  (function (idx, sym) {
    window['gwSym' + (idx + 1)] = function (control) { return gwInsertSymbol(sym)(control); };
  })(gwI, GW_SYMS[gwI]);
}

function gwBracket(control) {
  GW.guard(function (d) {
    GW.findReplace(d, '\\[([0-9]{1,4})\\]', '〔\\1〕', true);
    return '方括号已替换为六角括号。';
  }, '括号替换');
}

function gwBracket2(control) {
  GW.guard(function (d) {
    GW.findReplace(d, '【([0-9]{1,4})】', '〔\\1〕', true);
    return '黑括号已替换为六角括号。';
  }, '括号替换');
}

function gwCircled(control) {
  GW.guard(function (d) {
    var n = GW.numToCircled(d);
    return n ? '已转换 ' + n + ' 个数字为带圈序号。' : '';
  }, '带圈序号');
}

// ------------------------------------------------------------------ 其他
function gwSavePDF(control) {
  GW.guard(function (d) { GW.saveCopy(d, 'pdf'); return ''; }, '生成 PDF 副本');
}
function gwSaveDoc(control) {
  GW.guard(function (d) { GW.saveCopy(d, 'doc'); return ''; }, '生成 DOC 副本');
}
function gwSaveWps(control) {
  GW.guard(function (d) { GW.saveCopy(d, 'wps'); return ''; }, '生成 WPS 副本');
}
function gwSaveImage(control) {
  GW.guard(function (d) { GW.saveCopy(d, 'png'); return ''; }, '生成图片副本');
}

function gwProtect(control) {
  GW.guard(function (d) {
    var mode = 0;
    try { mode = d.ProtectionType; } catch (e) { mode = -1; }
    if (mode === -1) {
      GW.protectDoc(d, GW.C.protectRead, '');
      return '已开启限制编辑（只读）。再次点击可取消。';
    }
    GW.unprotectDoc(d, '');
    return '已取消限制编辑。';
  }, '限制编辑');
}

function gwSetPW(control) {
  var d = GW.needDoc();
  if (!d) return false;
  var openPwd, writePwd;
  try {
    wps.PluginStorage.setItem('gw_pwd_result', '');
    wps.ShowDialog(gwUrlPath() + '/pwd.html', '文档加密', 420, 320, true);
    var raw = wps.PluginStorage.getItem('gw_pwd_result');
    wps.PluginStorage.setItem('gw_pwd_result', '');
    if (!raw) return false;
    var r = JSON.parse(raw);
    if (!r) return false;
    openPwd = r.open; writePwd = r.write;
  } catch (e) {
    openPwd = window.prompt('请输入打开密码（留空表示不设置）：', '');
    if (openPwd === null) return false;
    writePwd = window.prompt('请输入修改密码（留空表示不设置）：', '');
    if (writePwd === null) return false;
  }
  if (!openPwd && !writePwd) {
    GW.alert('两个密码都为空，未做任何修改。');
    return false;
  }
  if (GW.setPassword(d, openPwd, writePwd)) {
    GW.alert('密码已设置并保存。\n请务必记住密码，丢失后文档将无法打开。');
  }
  return true;
}

function gwClearPW(control) {
  var d = GW.needDoc();
  if (!d) return false;
  if (!window.confirm('确定要清除文档的打开密码和修改密码吗？')) return false;
  if (GW.setPassword(d, '', '')) GW.alert('密码已清除并保存。');
  return true;
}

function gwAbout(control) {
  GW.popup('文枢公文排版助手\n\n' +
    '基于开源「小恐龙公文排版助手」（Windows / Word / WPS 加载项）改写，\n' +
    '面向银河麒麟 + WPS Linux 重写为 WPS JS 加载项，\n' +
    '直接操作当前打开的文档，支持 .docx / .doc / .wps。\n\n' +
    '免费，不含恶意代码。');
  return true;
}

function gwHelp(control) {
  GW.popup('使用说明\n\n' +
    '1. 一键排版：打开公文后点击「一键排版」，程序会识别标题、层级、正文、落款并完成版面与页码。\n' +
    '2. 局部调整：选中若干段落后点「正文」「标题一、」等按钮，只作用于选中范围。\n' +
    '3. 排版设置：点「页面设置」打开右侧面板，可改页边距、版心、字体与一键排版选项。\n' +
    '4. 排版工具：断行重排、删空行、中英文加空格等全文级处理在「排版工具」菜单里。\n\n' +
    '提示：一键排版的标题识别是启发式规则，正式发文前请通读校对分页与落款。');
  return true;
}
