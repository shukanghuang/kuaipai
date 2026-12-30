/*
 * word-bridge.js —— Word 任务窗格宿主桥：localStorage 持久化 + 操作栏按钮 + 调用 SXWordEngine
 */
(function () {
  'use strict';

  var LS_KEY = 'kuaipai_word_config_v1';
  var C = window.SXCore;

  function loadState() {
    try {
      var raw = window.localStorage ? window.localStorage.getItem(LS_KEY) : null;
      if (raw) return C.normalizeState(JSON.parse(raw));
    } catch (e) {}
    return C.defaultState();
  }

  function saveState(st) {
    try {
      window.localStorage.setItem(LS_KEY, JSON.stringify(C.normalizeState(st)));
      return true;
    } catch (e) { return false; }
  }

  function setStatus(msg, kind) {
    var el = document.getElementById('wordStatus');
    if (!el) return;
    el.textContent = msg || '';
    el.className = 'ha-status' + (kind ? ' ' + kind : '');
  }

  function run(kind) {
    var st = loadState();
    var params = C.getActiveParams(st);
    setStatus('正在处理，请稍候…');
    var p;
    try {
      if (kind === 'formatAll') p = window.SXWordEngine.formatAll(params, st);
      else if (kind === 'formatSelection') p = window.SXWordEngine.formatSelection(params, st);
      else p = window.SXWordEngine.applyRedhead(st);
    } catch (e) {
      setStatus('出错：' + (e && e.message ? e.message : e), 'err');
      return Promise.resolve({ ok: false, message: String(e && e.message || e) });
    }
    return Promise.resolve(p).then(function (res) {
      res = res || { ok: true, message: '完成' };
      if (res.ok) setStatus(res.message || '完成', 'ok');
      else setStatus(res.message || '操作失败', 'err');
      return res;
    }).catch(function (e) {
      var msg = '出错：' + (e && e.message ? e.message : e);
      setStatus(msg, 'err');
      return { ok: false, message: msg };
    });
  }

  function buildBar() {
    var bar = document.getElementById('hostActionBar');
    if (!bar) return;
    bar.classList.remove('hidden');
    bar.innerHTML =
      '<div class="ha-btns">' +
        '<button type="button" class="ha-btn primary" data-act="formatAll">一键排版</button>' +
        '<button type="button" class="ha-btn" data-act="formatSelection">选中快排</button>' +
        '<button type="button" class="ha-btn red" data-act="redhead">自动红头</button>' +
      '</div>' +
      '<div id="wordStatus" class="ha-status">在 Word 中选中文字后点击「选中快排」；红头参数请在「红头设置」页签填写并保存。</div>';
    Array.prototype.forEach.call(bar.querySelectorAll('button[data-act]'), function (b) {
      b.addEventListener('click', function () { run(b.getAttribute('data-act')); });
    });
  }

  window.SXBridge = {
    loadState: loadState,
    saveState: saveState,
    applyRedhead: function () { return run('redhead'); },
    applyLayout: function () { return run('formatAll'); }
  };

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', buildBar);
  else buildBar();
})();
