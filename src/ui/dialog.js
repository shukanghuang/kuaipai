/*
 * dialog.js —— 一键排版自定义参数设置（弹窗逻辑，WPS 弹窗 / Word 任务窗格共用）
 *
 * 宿主通信：
 *   - WPS：直接使用 window.Application.FileSystem 读写 kuaipai_config.json；
 *          不可用时经 window.opener.SX_HOST_* 交给主加载项；再退化为 localStorage。
 *   - Word：页面预先注入 window.SXBridge（load/save/applyRedhead/applyLayout）。
 *   - 普通浏览器：localStorage 演示模式。
 */
(function () {
  'use strict';

  var C = window.SXCore;
  var CONFIG_FILE = 'kuaipai_config.json';
  var LS_KEY = 'kuaipai_config_v1';
  var LOCAL_SERVER_ORIGIN = /^http://////(127//.0//.0//.1|localhost):38471$/i;

  function isLocalServerPage() {
    try { return LOCAL_SERVER_ORIGIN.test(String(location.origin || '')); } catch (e) { return false; }
  }
  var $ = function (id) { return document.getElementById(id); };

  var state = null;
  var selectedName = C.TEMPLATE_DEFAULT;
  var modalResolver = null;
  var toastTimer = null;

  /* ================= 宿主桥 ================= */

  function wpsApp() {
    try { if (typeof Application !== 'undefined' && Application) return Application; } catch (e) {}
    try { if (window.opener && window.opener.Application) return window.opener.Application; } catch (e2) {}
    return null;
  }

  function fsRead(name) {
    var app = wpsApp();
    if (!app || !app.FileSystem) return null;
    var names = ['readFileString', 'readTextFile', 'readFileAsText'];
    for (var i = 0; i < names.length; i++) {
      try {
        if (typeof app.FileSystem[names[i]] === 'function') {
          var t = app.FileSystem[names[i]](name);
          return (t != null && t !== '') ? String(t) : null;
        }
      } catch (e) {}
    }
    return null;
  }

  function fsWrite(name, text) {
    var app = wpsApp();
    if (!app || !app.FileSystem) return false;
    var names = ['writeFileString', 'writeTextFile', 'writeFileAsText'];
    for (var i = 0; i < names.length; i++) {
      try {
        if (typeof app.FileSystem[names[i]] === 'function') {
          app.FileSystem[names[i]](name, text);
          return true;
        }
      } catch (e) {}
    }
    return false;
  }

  var Host = {
    isExternal: function () { return !!(window.SXBridge && typeof window.SXBridge === 'object'); },

    load: function () {
      if (this.isExternal() && typeof window.SXBridge.loadState === 'function') {
        try { return C.normalizeState(window.SXBridge.loadState()); } catch (e) {}
      }
      var raw = null;
      if (isLocalServerPage()) {
        try {
          var x = new XMLHttpRequest();
          x.open('GET', '/api/config', false);
          x.send(null);
          if (x.status === 200 && x.responseText && x.responseText.length > 2) raw = x.responseText;
        } catch (eHttp) {}
      }
      if (!raw) raw = fsRead(CONFIG_FILE);
      if (!raw) {
        try {
          if (window.opener && typeof window.opener.SX_HOST_LoadStateJSON === 'function') {
            raw = window.opener.SX_HOST_LoadStateJSON();
          }
        } catch (e2) {}
      }
      if (!raw) {
        try { raw = window.localStorage ? window.localStorage.getItem(LS_KEY) : null; } catch (e3) {}
      }
      var obj = null;
      if (raw) { try { obj = JSON.parse(raw); } catch (e4) {} }
      return C.normalizeState(obj);
    },

    save: function (st) {
      if (this.isExternal() && typeof window.SXBridge.saveState === 'function') {
        try { return window.SXBridge.saveState(C.normalizeState(st)) !== false; } catch (e) {}
      }
      var text = JSON.stringify(C.normalizeState(st), null, 1);
      var ok = false;
      if (isLocalServerPage()) {
        try {
          var x = new XMLHttpRequest();
          x.open('POST', '/api/config', false);
          x.setRequestHeader('Content-Type', 'text/plain; charset=utf-8');
          x.send(text);
          ok = (x.status === 200);
        } catch (ePost) { ok = false; }
      }
      if (!ok) ok = fsWrite(CONFIG_FILE, text);
      if (!ok) {
        try {
          if (window.opener && typeof window.opener.SX_HOST_SaveStateJSON === 'function') {
            var r = JSON.parse(window.opener.SX_HOST_SaveStateJSON(text));
            ok = !!(r && r.ok !== false);
          }
        } catch (e2) {}
      }
      var wroteLS = false;
      try { if (window.localStorage) { window.localStorage.setItem(LS_KEY, text); wroteLS = true; } } catch (e3) {}
      // 普通浏览器演示模式：localStorage 就是主存储
      if (!ok && wroteLS && !wpsApp() && !window.opener) ok = true;
      return ok;
    },

    applyRedhead: function () {
      if (this.isExternal() && typeof window.SXBridge.applyRedhead === 'function') {
        try { return window.SXBridge.applyRedhead() || null; } catch (e) {}
      }
      // 弹窗页拥有独立的 WPS 对象模型：直接在本页执行红头引擎
      try {
        var app = wpsApp();
        if (app && window.SXWps && app.ActiveDocument) {
          var res = window.SXWps.applyRedhead(app.ActiveDocument, state);
          if (res) return res;
        }
      } catch (eDirect) {}
      try {
        if (window.opener && typeof window.opener.SX_HOST_ApplyRedhead === 'function') {
          return JSON.parse(window.opener.SX_HOST_ApplyRedhead());
        }
      } catch (e2) {}
      return null;
    },

    close: function () {
      try { window.close(); } catch (e) {}
    }
  };

  /* ================= 通用 UI ================= */

  function toast(msg, ms) {
    var el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { el.classList.remove('show'); }, ms || 2300);
  }

  function openModal(opts) {
    return new Promise(function (resolve) {
      modalResolver = resolve;
      $('modalTitle').textContent = opts.title || '提示';
      $('modalMsg').textContent = opts.message || '';
      var input = $('modalInput');
      if (opts.input) {
        input.classList.remove('hidden');
        input.value = opts.defaultValue || '';
        $('modalMsg').classList.add('hidden');
      } else {
        input.classList.add('hidden');
        $('modalMsg').classList.remove('hidden');
      }
      $('modalOk').textContent = opts.okText || '确定';
      $('modalOk').classList.toggle('danger', !!opts.danger);
      $('modalMask').classList.remove('hidden');
      setTimeout(function () {
        if (opts.input) { try { input.focus(); input.select(); } catch (e) {} }
        else { try { $('modalOk').focus(); } catch (e2) {} }
      }, 30);
    });
  }

  function closeModal(result) {
    $('modalMask').classList.add('hidden');
    var r = modalResolver;
    modalResolver = null;
    if (r) r(result);
  }

  function askInput(title, message, defaultValue) {
    return openModal({ title: title, message: message, input: true, defaultValue: defaultValue || '', okText: '确定' });
  }

  function askConfirm(title, message, okText) {
    return openModal({ title: title, message: message, input: false, okText: okText || '确定', danger: true });
  }

  /* ================= 选项与表格构建 ================= */

  function fillFontSelect(sel, current) {
    var list = C.FONT_OPTIONS.slice();
    if (current && list.indexOf(current) < 0) list.unshift(current);
    sel.innerHTML = '';
    list.forEach(function (f) {
      var o = document.createElement('option');
      o.value = f; o.textContent = f;
      sel.appendChild(o);
    });
    if (current) sel.value = current;
  }

  function fillSizeSelect(sel, currentPt) {
    sel.innerHTML = '';
    var found = false;
    C.SIZE_OPTIONS.forEach(function (name) {
      var pt = C.SIZES[name];
      var o = document.createElement('option');
      o.value = String(pt);
      o.textContent = name;
      o.title = name + ' · ' + pt + ' 磅';
      if (Math.abs(pt - currentPt) < 0.01) { o.selected = true; found = true; }
      sel.appendChild(o);
    });
    if (!found && currentPt) {
      var o2 = document.createElement('option');
      o2.value = String(currentPt); o2.textContent = currentPt + '磅';
      o2.selected = true;
      sel.insertBefore(o2, sel.firstChild);
    }
    if (!sel.options.length || !sel.value) sel.selectedIndex = 0;
  }

  function buildFontRows() {
    var tbody = $('fontRows');
    tbody.innerHTML = '';
    C.ROLE_DEFS.forEach(function (rd) {
      var tr = document.createElement('tr');
      tr.setAttribute('data-role', rd.key);
      var isPN = rd.key === 'pageNumber';

      var tdName = document.createElement('td');
      tdName.className = 'role-name';
      tdName.textContent = rd.label;
      tr.appendChild(tdName);

      var tdFont = document.createElement('td'); tdFont.className = 'col-font';
      var selFont = document.createElement('select'); selFont.setAttribute('data-field', 'font');
      tdFont.appendChild(selFont); tr.appendChild(tdFont);

      var tdSize = document.createElement('td'); tdSize.className = 'col-size';
      var selSize = document.createElement('select'); selSize.setAttribute('data-field', 'size');
      tdSize.appendChild(selSize); tr.appendChild(tdSize);

      var tdBold = document.createElement('td'); tdBold.className = 'col-bold';
      var selBold = document.createElement('select'); selBold.setAttribute('data-field', 'bold');
      selBold.innerHTML = '<option value="false">不加粗</option><option value="true">加粗</option>';
      tdBold.appendChild(selBold); tr.appendChild(tdBold);

      var tdLine = document.createElement('td'); tdLine.className = 'col-line';
      if (isPN) {
        tdLine.className += ' center'; tdLine.textContent = '—';
      } else {
        var inpLine = document.createElement('input');
        inpLine.type = 'number'; inpLine.step = '1'; inpLine.min = '5'; inpLine.max = '120';
        inpLine.setAttribute('data-field', 'lineHeight');
        inpLine.title = '固定行距（磅）';
        tdLine.appendChild(inpLine);
      }
      tr.appendChild(tdLine);

      var tdIndent = document.createElement('td'); tdIndent.className = 'col-indent';
      if (isPN) {
        tdIndent.className += ' center'; tdIndent.textContent = '—';
      } else {
        var inpIndent = document.createElement('input');
        inpIndent.type = 'number'; inpIndent.step = '1'; inpIndent.min = '0'; inpIndent.max = '10';
        inpIndent.setAttribute('data-field', 'indent');
        inpIndent.title = '首行缩进（字符）';
        tdIndent.appendChild(inpIndent);
      }
      tr.appendChild(tdIndent);

      tbody.appendChild(tr);
    });
  }

  function buildKeywordRows() {
    var box = $('keywordBox');
    box.innerHTML = '';
    C.KEYWORD_DEFS.forEach(function (kd) {
      var wrap = document.createElement('label');
      wrap.className = 'kw-item';
      var tri = document.createElement('b'); tri.className = 'tri'; tri.textContent = '▶';
      var lab = document.createElement('span'); lab.className = 'kw-label'; lab.textContent = kd.label;
      var sel = document.createElement('select');
      sel.setAttribute('data-kw', kd.id);
      C.KEYWORD_MODES.forEach(function (m) {
        var o = document.createElement('option'); o.value = m.value; o.textContent = m.label; sel.appendChild(o);
      });
      wrap.appendChild(tri); wrap.appendChild(lab); wrap.appendChild(sel);
      box.appendChild(wrap);
    });
  }

  function buildStaticControls() {
    fillFontSelect($('latinFont'), 'Times New Roman');
    fillFontSelect($('rhOrganFont'), '方正小标宋简体');
    fillFontSelect($('rhDocNoFont'), '仿宋_GB2312');
    fillSizeSelect($('rhOrganSize'), 36);
    fillSizeSelect($('rhDocNoSize'), 16);
    buildFontRows();
    buildKeywordRows();
  }

  /* ================= 表单读写（排版参数） ================= */

  function getByPath(obj, path) {
    var ps = path.split('.');
    for (var i = 0; i < ps.length; i++) { if (!obj) return undefined; obj = obj[ps[i]]; }
    return obj;
  }
  function setByPath(obj, path, val) {
    var ps = path.split('.'), cur = obj;
    for (var i = 0; i < ps.length - 1; i++) { if (!cur[ps[i]]) cur[ps[i]] = {}; cur = cur[ps[i]]; }
    cur[ps[ps.length - 1]] = val;
  }

  function fillLayoutForm(params) {
    params = C.normalizeParams(params);
    Array.prototype.forEach.call(document.querySelectorAll('[data-bind]'), function (el) {
      el.value = getByPath(params, el.getAttribute('data-bind'));
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-check]'), function (el) {
      el.checked = !!params[el.getAttribute('data-check')];
    });
    C.ROLE_DEFS.forEach(function (rd) {
      var tr = document.querySelector('#fontRows tr[data-role="' + rd.key + '"]');
      if (!tr) return;
      var st = params.fonts[rd.key];
      fillFontSelect(tr.querySelector('[data-field="font"]'), st.font);
      fillSizeSelect(tr.querySelector('[data-field="size"]'), st.size);
      tr.querySelector('[data-field="bold"]').value = st.bold ? 'true' : 'false';
      var line = tr.querySelector('[data-field="lineHeight"]');
      if (line) line.value = st.lineHeight;
      var ind = tr.querySelector('[data-field="indent"]');
      if (ind) ind.value = st.indent;
    });
    fillFontSelect($('latinFont'), params.latinFont);
    C.KEYWORD_DEFS.forEach(function (kd) {
      var sel = document.querySelector('[data-kw="' + kd.id + '"]');
      if (sel) sel.value = params.keywords[kd.id];
    });
    $('pnAlign').value = params.pageNumber.align;
    $('pnEnabled').value = params.pageNumber.enabled ? 'true' : 'false';
    $('pnLeft').value = params.pageNumber.leftSymbol;
    $('pnRight').value = params.pageNumber.rightSymbol;
    Array.prototype.forEach.call(document.querySelectorAll('[data-clean]'), function (el) {
      el.value = params.cleanup[el.getAttribute('data-clean')] ? 'true' : 'false';
    });
  }

  function readLayoutForm() {
    var p = C.defaultParams();
    Array.prototype.forEach.call(document.querySelectorAll('[data-bind]'), function (el) {
      var v = parseFloat(el.value);
      if (!isNaN(v)) setByPath(p, el.getAttribute('data-bind'), v);
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-check]'), function (el) {
      p[el.getAttribute('data-check')] = !!el.checked;
    });
    C.ROLE_DEFS.forEach(function (rd) {
      var tr = document.querySelector('#fontRows tr[data-role="' + rd.key + '"]');
      if (!tr) return;
      var st = p.fonts[rd.key];
      st.font = tr.querySelector('[data-field="font"]').value;
      var sz = parseFloat(tr.querySelector('[data-field="size"]').value);
      if (!isNaN(sz)) st.size = sz;
      st.bold = tr.querySelector('[data-field="bold"]').value === 'true';
      var line = tr.querySelector('[data-field="lineHeight"]');
      if (line) { var lv = parseFloat(line.value); if (!isNaN(lv)) st.lineHeight = lv; }
      var ind = tr.querySelector('[data-field="indent"]');
      if (ind) { var iv = parseFloat(ind.value); if (!isNaN(iv)) st.indent = iv; }
    });
    p.latinFont = $('latinFont').value;
    C.KEYWORD_DEFS.forEach(function (kd) {
      var sel = document.querySelector('[data-kw="' + kd.id + '"]');
      if (sel) p.keywords[kd.id] = sel.value;
    });
    p.pageNumber.align = $('pnAlign').value;
    p.pageNumber.enabled = $('pnEnabled').value === 'true';
    p.pageNumber.leftSymbol = $('pnLeft').value;
    p.pageNumber.rightSymbol = $('pnRight').value;
    Array.prototype.forEach.call(document.querySelectorAll('[data-clean]'), function (el) {
      p.cleanup[el.getAttribute('data-clean')] = el.value === 'true';
    });
    return C.normalizeParams(p);
  }

  function paramsFor(name) {
    if (name === C.TEMPLATE_DEFAULT) return C.defaultParams();
    if (state.custom[name]) return C.normalizeParams(state.custom[name]);
    return C.defaultParams();
  }

  /* ================= 表单读写（红头） ================= */

  function fillRedheadForm(rh) {
    rh = C.normalizeRedhead(rh);
    $('rhOrgan').value = rh.organ;
    $('rhDocNo').value = rh.docNo;
    $('rhIssuer').value = rh.issuer;
    fillFontSelect($('rhOrganFont'), rh.organFont);
    fillSizeSelect($('rhOrganSize'), rh.organSize);
    $('rhOrganLine').value = rh.organLine;
    $('rhOrganSpacing').value = rh.organSpacing;
    $('rhOrganScale').value = rh.organScale;
    fillFontSelect($('rhDocNoFont'), rh.docNoFont);
    fillSizeSelect($('rhDocNoSize'), rh.docNoSize);
    $('rhDocNoLine').value = rh.docNoLine;
    $('rhRedLineEnabled').value = rh.redLineEnabled ? 'true' : 'false';
    $('rhRedLineWeight').value = String(rh.redLineWeight);
    if ($('rhRedLineWeight').value !== String(rh.redLineWeight)) {
      // 模板中可能是非预设线宽，补一个选项
      var o = document.createElement('option'); o.value = String(rh.redLineWeight); o.textContent = rh.redLineWeight + '（自定义）';
      $('rhRedLineWeight').appendChild(o); $('rhRedLineWeight').value = String(rh.redLineWeight);
    }
    $('rhBlankAfter').value = rh.blankAfterLine;
  }

  function readRedheadForm() {
    var numv = function (id, def) { var v = parseFloat($(id).value); return isNaN(v) ? def : v; };
    return C.normalizeRedhead({
      organ: $('rhOrgan').value,
      docNo: $('rhDocNo').value,
      issuer: $('rhIssuer').value,
      organFont: $('rhOrganFont').value,
      organSize: numv('rhOrganSize', 36),
      organLine: numv('rhOrganLine', 44),
      organSpacing: numv('rhOrganSpacing', 0),
      organScale: numv('rhOrganScale', 100),
      docNoFont: $('rhDocNoFont').value,
      docNoSize: numv('rhDocNoSize', 16),
      docNoLine: numv('rhDocNoLine', 28),
      redLineEnabled: $('rhRedLineEnabled').value === 'true',
      redLineWeight: numv('rhRedLineWeight', 12),
      blankAfterLine: numv('rhBlankAfter', 2)
    });
  }

  /* ================= 模板与界面状态 ================= */

  function renderTemplates() {
    var sel = $('templateSel');
    sel.innerHTML = '';
    C.templateNames(state).forEach(function (name) {
      var o = document.createElement('option');
      o.value = name;
      o.textContent = name === C.TEMPLATE_DEFAULT ? '系统默认' : name;
      sel.appendChild(o);
    });
    sel.value = selectedName;
    $('activeTplLabel').textContent = state.current;
  }

  function setHint(text, ok, hide) {
    var el = $('tplHint');
    el.textContent = text || '';
    el.classList.toggle('ok', !!ok);
    el.classList.toggle('hidden', !!hide);
  }

  function refreshLock() {
    var locked = selectedName === C.TEMPLATE_DEFAULT;
    var panel = $('panel-layout');
    Array.prototype.forEach.call(panel.querySelectorAll('input, select'), function (el) {
      el.disabled = locked;
    });
    $('btnRenameTpl').disabled = locked;
    $('btnDeleteTpl').disabled = locked;
    $('btnResetForm').disabled = locked || !state.custom[selectedName];
    var btnSave = $('btnSave');
    btnSave.disabled = locked;
    btnSave.innerHTML = locked ? '设为当前模板固定参数 <span class="lock-tip">（默认模板只读）</span>' : '设为当前模板固定参数';
    if (locked) {
      setHint('默认模板不能调整参数，请选择其他模板，或点击「新建模板」创建自定义模板。', false, false);
    } else {
      var p = paramsFor(selectedName);
      var d = C.defaultParams();
      var diff = JSON.stringify(p) !== JSON.stringify(d);
      setHint('正在编辑自定义模板「' + selectedName + '」：修改参数后点击右侧蓝色按钮保存并设为当前排版模板。' + (diff ? '' : '（当前为默认参数）'), true, false);
    }
  }

  function reloadView(keepSelected) {
    if (!keepSelected) {
      if (state.current !== C.TEMPLATE_DEFAULT && state.custom[state.current]) selectedName = state.current;
      else selectedName = C.TEMPLATE_DEFAULT;
    }
    renderTemplates();
    fillLayoutForm(paramsFor(selectedName));
    refreshLock();
    fillRedheadForm(state.redhead);
  }

  function persist(showError) {
    var ok = Host.save(state);
    if (!ok && showError) {
      toast('参数已在本次会话生效，但未能写入配置文件（重启后可能丢失）。\n可在加载项目录确认是否有写入权限。', 3600);
    }
    return ok;
  }

  /* ================= 动作 ================= */

  function onSelectTemplate() {
    selectedName = $('templateSel').value;
    state.current = selectedName;
    persist(false);
    fillLayoutForm(paramsFor(selectedName));
    refreshLock();
    renderTemplates();
    toast('已切换当前排版模板：' + selectedName, 1600);
  }

  function onNewTemplate() {
    var baseParams = selectedName === C.TEMPLATE_DEFAULT ? C.defaultParams() : readLayoutForm();
    var idx = 1, guess = '我的模板';
    while (state.custom[guess]) { idx++; guess = '我的模板' + idx; }
    askInput('新建模板', '', guess).then(function (name) {
      if (name == null) return;
      name = String(name).trim();
      if (!name) { toast('模板名称不能为空'); return; }
      if (name === C.TEMPLATE_DEFAULT) { toast('「系统默认」为内置保留名称，请换一个名称'); return; }
      if (state.custom[name]) { toast('模板「' + name + '」已存在，请换一个名称'); return; }
      C.upsertTemplate(state, name, baseParams);
      selectedName = name;
      persist(true);
      renderTemplates();
      fillLayoutForm(paramsFor(name));
      refreshLock();
      toast('已新建模板「' + name + '」并设为当前模板');
    });
  }

  function onRenameTemplate() {
    if (selectedName === C.TEMPLATE_DEFAULT) { toast('系统默认模板不能重命名'); return; }
    var old = selectedName;
    askInput('重命名模板', '', old).then(function (name) {
      if (name == null) return;
      name = String(name).trim();
      if (!name || name === old) return;
      if (name === C.TEMPLATE_DEFAULT || state.custom[name]) { toast('模板名称不可用，请换一个名称'); return; }
      try {
        C.renameTemplate(state, old, name);
      } catch (e) { toast(e.message || String(e)); return; }
      selectedName = name;
      persist(true);
      renderTemplates();
      refreshLock();
      toast('已重命名为「' + name + '」');
    });
  }

  function onDeleteTemplate() {
    if (selectedName === C.TEMPLATE_DEFAULT) { toast('系统默认模板不能删除'); return; }
    var name = selectedName;
    askConfirm('删除模板', '确定删除模板「' + name + '」吗？\n删除后不可恢复。', '删除').then(function (yes) {
      if (!yes) return;
      C.deleteTemplate(state, name);
      selectedName = state.current;
      persist(true);
      renderTemplates();
      fillLayoutForm(paramsFor(selectedName));
      refreshLock();
      toast('已删除模板「' + name + '」');
    });
  }

  function onResetForm() {
    if (selectedName === C.TEMPLATE_DEFAULT) return;
    fillLayoutForm(paramsFor(selectedName));
    refreshLock();
    toast('已还原为模板「' + selectedName + '」已保存的参数', 1700);
  }

  function onSaveTemplate() {
    if (selectedName === C.TEMPLATE_DEFAULT) {
      toast('默认模板不能修改，请先点击「新建模板」');
      return;
    }
    var p = readLayoutForm();
    state.custom[selectedName] = p;
    state.current = selectedName;
    var ok = persist(true);
    renderTemplates();
    refreshLock();
    if (ok) toast('已保存到模板「' + selectedName + '」，并设为当前排版模板', 2200);
  }

  function onSaveRedhead(apply) {
    state.redhead = readRedheadForm();
    var ok = persist(true);
    if (!apply) {
      if (ok) toast('红头设置已保存');
      return;
    }
    var showRes = function (res) {
      if (!res) {
        toast('已保存红头设置；请点击功能区「自动红头」按钮应用到文档。', 2800);
        return;
      }
      if (res.ok) {
        toast(res.message || '已生成红头', 2200);
      } else if (res.needConfig) {
        toast(res.message || '请先填写发文机关标志或发文字号', 2600);
      } else {
        toast(res.message || '生成红头失败', 3000);
      }
    };
    var res = Host.applyRedhead();
    if (res && typeof res.then === 'function') res.then(showRes).catch(function (e) { showRes({ ok: false, message: String(e && e.message || e) }); });
    else showRes(res);
  }

  function switchTab(tab) {
    Array.prototype.forEach.call(document.querySelectorAll('.tab-btn'), function (b) {
      b.classList.toggle('active', b.getAttribute('data-tab') === tab);
    });
    Array.prototype.forEach.call(document.querySelectorAll('.tab-panel'), function (p) {
      p.classList.toggle('active', p.id === 'panel-' + tab);
    });
    $('layoutFooter').classList.toggle('hidden', tab !== 'layout');
    $('redheadFooter').classList.toggle('hidden', tab !== 'redhead');
    try { history.replaceState(null, '', tab === 'redhead' ? '#redhead' : '#layout'); } catch (e) {}
  }

  /* ================= 事件绑定 ================= */

  function bind() {
    Array.prototype.forEach.call(document.querySelectorAll('.tab-btn'), function (b) {
      b.addEventListener('click', function () {
        switchTab(b.getAttribute('data-tab'));
        if (b.getAttribute('data-tab') === 'redhead') fillRedheadForm(state.redhead);
      });
    });

    $('templateSel').addEventListener('change', onSelectTemplate);
    $('btnNewTpl').addEventListener('click', onNewTemplate);
    $('btnRenameTpl').addEventListener('click', onRenameTemplate);
    $('btnDeleteTpl').addEventListener('click', onDeleteTemplate);
    $('btnResetForm').addEventListener('click', onResetForm);
    $('btnSave').addEventListener('click', onSaveTemplate);
    $('btnRhReset').addEventListener('click', function () {
      fillRedheadForm(C.defaultRedhead());
      toast('已填入默认红头参数（尚未保存）', 1700);
    });
    $('btnRhSave').addEventListener('click', function () { onSaveRedhead(false); });
    $('btnRhApply').addEventListener('click', function () { onSaveRedhead(true); });

    $('modalOk').addEventListener('click', function () {
      var input = $('modalInput');
      closeModal(input.classList.contains('hidden') ? true : input.value);
    });
    $('modalCancel').addEventListener('click', function () { closeModal(null); });
    document.addEventListener('keydown', function (e) {
      if ($('modalMask').classList.contains('hidden')) return;
      if (e.key === 'Enter') { e.preventDefault(); $('modalOk').click(); }
      else if (e.key === 'Escape') { e.preventDefault(); $('modalCancel').click(); }
    });
  }

  /* ================= 启动 ================= */

  function init() {
    state = Host.load();
    selectedName = state.current;
    buildStaticControls();
    bind();
    reloadView(true);
    var hash = String(location.hash || '').replace('#', '');
    switchTab(hash === 'redhead' ? 'redhead' : 'layout');
    // 从宿主切回时同步最新配置（多窗口场景）
    window.addEventListener('focus', function () {
      // 仅在无未保存编辑风险时轻量刷新模板列表
      try {
        var fresh = Host.load();
        if (fresh && C.templateNames(fresh).join('|') !== C.templateNames(state).join('|')) {
          state = fresh;
          if (!state.custom[selectedName]) selectedName = state.current;
          renderTemplates();
        }
      } catch (e) {}
    });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
