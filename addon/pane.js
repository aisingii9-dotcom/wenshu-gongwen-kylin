/* 排版设置面板逻辑 */
(function () {
  'use strict';

  var NUM_FIELDS = ['top', 'bottom', 'left', 'right', 'header', 'footer',
    'lines', 'chars', 'sizeTitle', 'sizeHeading', 'sizeBody', 'sizeFoot', 'sizePage',
    'lineSpacingPt', 'blankAfterTitle', 'blankBeforeAttach', 'blankBeforeSign'];
  var SEL_FIELDS = ['lineSpacingMode', 'pageNumberMode'];
  var TXT_FIELDS = ['fontTitle', 'fontH1', 'fontH2', 'fontH3', 'fontH4', 'fontBody',
    'fontHead', 'fontSigner', 'fontFoot', 'fontPage', 'fontLatin', 'sealPath'];
  var CHK_FIELDS = ['useGrid', 'autoClean', 'autoPage', 'autoTitle', 'autoHeading',
    'autoBody', 'autoIndent', 'autoSign', 'autoPageNumber', 'autoSpacing'];

  function $(id) { return document.getElementById(id); }

  function say(text, isErr) {
    var m = $('msg');
    m.textContent = text || '';
    m.className = isErr ? 'err' : '';
  }

  function fill(c) {
    var i, el;
    for (i = 0; i < NUM_FIELDS.length; i++) {
      el = $(NUM_FIELDS[i]);
      if (el) el.value = c[NUM_FIELDS[i]];
    }
    for (i = 0; i < TXT_FIELDS.length; i++) {
      el = $(TXT_FIELDS[i]);
      if (el) el.value = c[TXT_FIELDS[i]] || '';
    }
    for (i = 0; i < SEL_FIELDS.length; i++) {
      el = $(SEL_FIELDS[i]);
      if (el) el.value = c[SEL_FIELDS[i]] || (SEL_FIELDS[i] === 'pageNumberMode' ? 'outside' : 'fixed');
    }
    for (i = 0; i < CHK_FIELDS.length; i++) {
      el = $(CHK_FIELDS[i]);
      if (el) el.checked = !!c[CHK_FIELDS[i]];
    }
    syncLineSpacing();
  }

  /** 选「单倍」时行距输入框置灰 */
  function syncLineSpacing() {
    var mode = $('lineSpacingMode');
    var pt = $('lineSpacingPt');
    var row = $('lineSpacingRow');
    if (!mode || !pt) return;
    var fixed = mode.value === 'fixed';
    pt.disabled = !fixed;
    if (row) row.style.opacity = fixed ? '' : '0.5';
  }

  function collect() {
    var c = GW.loadConfig();
    var i, el, v;
    for (i = 0; i < NUM_FIELDS.length; i++) {
      el = $(NUM_FIELDS[i]);
      if (!el) continue;
      v = parseFloat(el.value);
      if (!isNaN(v)) c[NUM_FIELDS[i]] = v;
    }
    for (i = 0; i < TXT_FIELDS.length; i++) {
      el = $(TXT_FIELDS[i]);
      if (!el) continue;
      c[TXT_FIELDS[i]] = String(el.value || '').replace(/^\s+|\s+$/g, '');
    }
    for (i = 0; i < SEL_FIELDS.length; i++) {
      el = $(SEL_FIELDS[i]);
      if (el) c[SEL_FIELDS[i]] = el.value;
    }
    for (i = 0; i < CHK_FIELDS.length; i++) {
      el = $(CHK_FIELDS[i]);
      if (el) c[CHK_FIELDS[i]] = el.checked;
    }
    return c;
  }

  function validate(c) {
    var pos = ['top', 'bottom', 'left', 'right', 'header', 'footer'];
    for (var i = 0; i < pos.length; i++) {
      var v = c[pos[i]];
      if (!(v >= 0 && v <= 150)) return '「' + pos[i] + '」页边距应在 0–150 毫米之间。';
    }
    if (!(c.lines >= 1 && c.lines <= 60)) return '每页行数应在 1–60 之间。';
    if (!(c.chars >= 1 && c.chars <= 80)) return '每行字数应在 1–80 之间。';
    var sizes = ['sizeTitle', 'sizeHeading', 'sizeBody', 'sizeFoot', 'sizePage'];
    for (var k = 0; k < sizes.length; k++) {
      var s = c[sizes[k]];
      if (!(s >= 1 && s <= 200)) return '字号应在 1–200 磅之间。';
      if (Math.abs(s * 2 - Math.round(s * 2)) > 0.001) {
        return '字号必须是 0.5 磅的整数倍（当前 ' + s + '）。';
      }
    }
    if (c.lineSpacingMode === 'fixed') {
      var ls = c.lineSpacingPt;
      if (!(ls >= 1 && ls <= 200)) return '行距应在 1–200 磅之间。';
    }
    if (!c.fontBody) return '正文字体不能为空。';
    if (!c.fontTitle) return '标题字体不能为空。';
    return '';
  }

  function apply() {
    var c = collect();
    var err = validate(c);
    if (err) { say(err, true); return; }
    GW.saveConfig(c);
    var d = GW.doc();
    if (d) {
      GW.begin();
      try {
        GW.applyPageSetup(d, c);
        GW.end();
      } catch (e) {
        GW.end();
        say('设置已保存，但应用到当前文档失败：' + e, true);
        return;
      }
    }
    // 模态对话框：应用后直接关闭
    closeDialog();
  }

  function closeDialog() {
    try { window.close(); return; } catch (e1) { /* 忽略 */ }
    try { window.open('', '_self'); window.close(); } catch (e2) { /* 忽略 */ }
  }

  function reset() {
    if (!window.confirm('确定恢复默认设置吗？')) return;
    var c = GW.resetConfig();
    fill(c);
    say('已恢复默认设置。');
  }

  function browse() {
    var p = window.prompt('请输入公章图片的完整路径：', $('sealPath').value || '');
    if (p !== null) $('sealPath').value = p;
  }

  function init() {
    fill(GW.loadConfig());
    $('apply').onclick = apply;
    $('reset').onclick = reset;
    var modeEl = $('lineSpacingMode');
    if (modeEl) modeEl.onchange = syncLineSpacing;
    $('browse').onclick = browse;
    var cancel = $('cancel');
    if (cancel) cancel.onclick = closeDialog;
    // 回车即应用，Esc 关闭
    var inputs = document.getElementsByTagName('input');
    for (var i = 0; i < inputs.length; i++) {
      (function (el) {
        el.onkeydown = function (ev) {
          if (ev.keyCode === 13) { apply(); }
          else if (ev.keyCode === 27) { closeDialog(); }
        };
      })(inputs[i]);
    }
    document.onkeydown = function (ev) {
      if (ev.keyCode === 27) { closeDialog(); }
    };
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
