/*
 * ribbon.js —— 快排助手 WPS 端功能区回调
 * 自定义功能区回调函数按名称全局查找，需挂到 window。
 */
(function (root) {
  'use strict';

  function onAddinLoad(ribbonUI) {
    try { root.ribbonUI = ribbonUI; } catch (e) {}
    try { if (typeof wps !== 'undefined') wps.ribbonUI = ribbonUI; } catch (e2) {}
    return true;
  }

  function controlId() {
    for (var i = 0; i < arguments.length; i++) {
      var a = arguments[i];
      if (a && typeof a === 'object' && a.Id) return a.Id;
      if (typeof a === 'string' && a) return a;
    }
    return '';
  }

  function addonBaseUrl() {
    try {
      var href = String(window.location.href || '');
      if (/^file:\/\//i.test(href) || /^https?:\/\//i.test(href)) {
        return href.replace(/[?#].*$/, '').replace(/[^\/]*$/, '');
      }
    } catch (e) {}
    return '';
  }

  // 打开设置弹窗：WPS 网页控件禁止加载本地 file:// 页面，故由本机回环服务
  // http://127.0.0.1:38471/settings.html 提供（server.ps1，由安装程序注册开机隐藏启动）。
  function openSettings(tab) {
    var app = root.SXUtil.getApp();
    if (!app) { alert('未能连接到 WPS，请重启 WPS 后重试。'); return; }
    var util = root.SXUtil;
    var alive = false;
    try { alive = util.serverAlive(); } catch (e0) { alive = false; }
    var hash = (tab === 'redhead') ? '#redhead' : '';
    var title = '一键排版自定义参数设置';
    var opened = false;
    if (alive) {
      try {
        if (app.ShowDialog(util.SERVER_BASE + '/settings.html' + hash, title, 1000, 760, true) !== false) opened = true;
      } catch (e1) {}
    }
    if (!opened) {
      // 本机服务未启动时直接以加载项目录内的 settings.html 打开（功能不受影响，不再弹出阻断提示）
      try {
        var base = addonBaseUrl();
        if (base && app.ShowDialog(base + 'settings.html' + hash, title, 1000, 760, true) !== false) opened = true;
      } catch (e2) {}
    }
    if (!opened) {
      alert('未能打开参数设置窗口。请重新运行安装程序「安装_WPS版.bat」后重启 WPS 再试。');
    }
  }

  /* ---------------- 供设置弹窗通过 window.opener 回调 ---------------- */

  root.SX_HOST_LoadStateJSON = function () {
    try { return JSON.stringify(root.SXUtil.loadState()); } catch (e) { return '{}'; }
  };
  root.SX_HOST_SaveStateJSON = function (json) {
    try {
      var st = root.SXCore.normalizeState(JSON.parse(json));
      var ok = root.SXUtil.saveState(st);
      return JSON.stringify({ ok: ok !== false });
    } catch (e) { return JSON.stringify({ ok: false, message: String(e) }); }
  };
  root.SX_HOST_ApplyRedhead = function () {
    try {
      var st = root.SXUtil.loadState();
      var doc = root.SXUtil.getDoc();
      if (!doc) return JSON.stringify({ ok: false, message: '请先打开一个 WPS 文字文档。' });
      var res = root.SXWps.applyRedhead(doc, st);
      return JSON.stringify(res);
    } catch (e) { return JSON.stringify({ ok: false, message: String(e) }); }
  };
  root.SX_HOST_ApplyLayout = function () {
    try {
      var st = root.SXUtil.loadState();
      var doc = root.SXUtil.getDoc();
      if (!doc) return JSON.stringify({ ok: false, message: '请先打开一个 WPS 文字文档。' });
      var res = root.SXWps.formatAll(doc, root.SXCore.getActiveParams(st), st);
      return JSON.stringify(res);
    } catch (e) { return JSON.stringify({ ok: false, message: String(e) }); }
  };

  /* ---------------- 动作分发 ---------------- */

  function doFormatAll() {
    var st = root.SXUtil.loadState();
    var doc = root.SXUtil.getDoc();
    if (!doc) { alert('请先打开需要排版的 WPS 文字文档。'); return; }
    var res = root.SXWps.formatAll(doc, root.SXCore.getActiveParams(st), st);
    if (!res.ok) alert(res.message);
  }

  function doQuickFormat() {
    var st = root.SXUtil.loadState();
    var doc = root.SXUtil.getDoc();
    if (!doc) { alert('请先打开需要排版的 WPS 文字文档。'); return; }
    var res = root.SXWps.formatSelection(doc, root.SXCore.getActiveParams(st), st);
    if (!res.ok) alert(res.message);
  }

  function doRedhead() {
    var st = root.SXUtil.loadState();
    var doc = root.SXUtil.getDoc();
    if (!doc) { alert('请先打开需要设置红头的 WPS 文字文档。'); return; }
    var res = root.SXWps.applyRedhead(doc, st);
    if (res.needConfig) {
      openSettings('redhead');
    } else if (!res.ok) {
      alert(res.message);
    }
  }

  function onAction() {
    var id = controlId.apply(null, arguments);
    try {
      switch (id) {
        case 'btnFormatAll': doFormatAll(); break;
        case 'btnQuickFormat': doQuickFormat(); break;
        case 'btnRedhead': doRedhead(); break;
        case 'btnSettings': openSettings('layout'); break;
        case 'btnRedSettings': openSettings('redhead'); break;
        default: break;
      }
    } catch (e) {
      alert('操作出错：' + (e && e.message ? e.message : e));
    }
    return true;
  }

  function getImage(control) {
    var id = control && control.Id ? control.Id : '';
    var map = {
      btnFormatAll: 'images/format.svg',
      btnQuickFormat: 'images/quick.svg',
      btnRedhead: 'images/redhead.svg',
      btnSettings: 'images/settings.svg',
      btnRedSettings: 'images/redset.svg'
    };
    return map[id] || 'images/format.svg';
  }

  function onGetEnabled() { return true; }
  function onGetVisible() { return true; }

  root.OnAddinLoad = onAddinLoad;
  root.OnAction = onAction;
  root.GetImage = getImage;
  root.OnGetEnabled = onGetEnabled;
  root.OnGetVisible = onGetVisible;
  root.SX_OpenSettings = openSettings;
  root.SX_OnAction = onAction;
})(typeof window !== 'undefined' ? window : globalThis);
