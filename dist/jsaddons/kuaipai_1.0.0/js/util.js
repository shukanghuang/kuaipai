/*
 * util.js —— 快排助手 WPS 端工具：应用/文档获取、配置持久化（FileSystem + localStorage 兜底）
 */
(function (root) {
  'use strict';

  var CONFIG_FILE = 'kuaipai_config.json';
  var CONFIG_LS_KEY = 'kuaipai_config_v1';
  var SERVER_BASE = 'http://127.0.0.1:38471';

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

  function getDoc() {
    var app = getApp();
    if (!app) return null;
    try { return app.ActiveDocument || null; } catch (e) { return null; }
  }

  // WPS Application.FileSystem 只接受纯文件名（带路径分隔符会抛错，真机验证结论）
  function fsRead(name) {
    var app = getApp();
    if (!app || !app.FileSystem) return null;
    var names = ['readFileString', 'readTextFile', 'readFileAsText'];
    for (var i = 0; i < names.length; i++) {
      try {
        if (typeof app.FileSystem[names[i]] === 'function') {
          var t = app.FileSystem[names[i]](name);
          if (t != null && t !== '') return String(t);
          return null;
        }
      } catch (e) { /* 尝试下一个方法名 */ }
    }
    return null;
  }

  function fsWrite(name, text) {
    var app = getApp();
    if (!app || !app.FileSystem) return false;
    var names = ['writeFileString', 'writeTextFile', 'writeFileAsText'];
    for (var i = 0; i < names.length; i++) {
      try {
        if (typeof app.FileSystem[names[i]] === 'function') {
          app.FileSystem[names[i]](name, text);
          return true;
        }
      } catch (e) { /* 尝试下一个方法名 */ }
    }
    return false;
  }

  // 本地设置服务（server.ps1，仅监听 127.0.0.1:38471）读写配置；服务不可用时回退 FileSystem/localStorage
  function httpGetSync(url) {
    try {
      var x = new XMLHttpRequest();
      x.open('GET', url, false);
      x.send(null);
      if (x.status === 200) return x.responseText;
    } catch (e) {}
    return null;
  }

  function httpPostSync(url, text) {
    try {
      var x = new XMLHttpRequest();
      x.open('POST', url, false);
      x.setRequestHeader('Content-Type', 'text/plain; charset=utf-8');
      x.send(text);
      if (x.status === 200) return true;
    } catch (e) {}
    return false;
  }

  function serverAlive() {
    try {
      var t = httpGetSync(SERVER_BASE + '/ping');
      return t === 'pong';
    } catch (e) { return false; }
  }

  function loadState() {
    var raw = httpGetSync(SERVER_BASE + '/api/config');
    if (!raw || raw.length <= 2) raw = null;
    if (!raw) raw = fsRead(CONFIG_FILE);
    if (!raw) {
      try { raw = window.localStorage ? window.localStorage.getItem(CONFIG_LS_KEY) : null; } catch (e) { raw = null; }
    }
    var state = null;
    if (raw) {
      try { state = JSON.parse(raw); } catch (e2) { state = null; }
    }
    return root.SXCore.normalizeState(state);
  }

  function saveState(state) {
    var text = JSON.stringify(root.SXCore.normalizeState(state), null, 1);
    var ok = httpPostSync(SERVER_BASE + '/api/config', text);
    if (!ok) ok = fsWrite(CONFIG_FILE, text);
    try { if (window.localStorage) window.localStorage.setItem(CONFIG_LS_KEY, text); } catch (e) {}
    return ok;
  }

  root.SXUtil = {
    CONFIG_FILE: CONFIG_FILE,
    CONFIG_LS_KEY: CONFIG_LS_KEY,
    getApp: getApp,
    getDoc: getDoc,
    fsRead: fsRead,
    fsWrite: fsWrite,
    httpGetSync: httpGetSync,
    httpPostSync: httpPostSync,
    serverAlive: serverAlive,
    SERVER_BASE: SERVER_BASE,
    loadState: loadState,
    saveState: saveState
  };
})(typeof window !== 'undefined' ? window : globalThis);
