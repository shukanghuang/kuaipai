# -*- coding: utf-8 -*-
"""端到端：本机参数服务 http://127.0.0.1:38471/settings.html（需先启动 server.ps1）。"""
import json, sys, pathlib, urllib.request
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parent.parent
EDGE = r"C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"
BASE = 'http://127.0.0.1:38471'
CONFIG = ROOT / 'dist' / 'jsaddons' / 'kuaipai_1.0.0' / 'kuaipai_config.json'


def api_get():
    with urllib.request.urlopen(BASE + '/api/config', timeout=5) as r:
        return r.read().decode('utf-8')


def api_post(obj):
    data = json.dumps(obj, ensure_ascii=False).encode('utf-8')
    req = urllib.request.Request(BASE + '/api/config', data=data, method='POST',
                                 headers={'Content-Type': 'application/json'})
    with urllib.request.urlopen(req, timeout=5) as r:
        return r.read().decode('utf-8')


def check(cond, msg):
    if not cond:
        raise AssertionError(msg)
    print('  ok -', msg)


# 重置服务端配置
check(api_post({'version': 1}) == '{"ok":true}', 'POST 空配置重置成功')

with sync_playwright() as p:
    browser = p.chromium.launch(executable_path=EDGE, headless=True, args=['--disable-gpu'])
    ctx = browser.new_context(viewport={'width': 1000, 'height': 760})
    page = ctx.new_page()
    errors = []
    page.on('pageerror', lambda e: errors.append(str(e)))
    page.on('console', lambda m: errors.append(m.text) if m.type == 'error' else None)

    page.goto(BASE + '/settings.html')
    page.wait_for_timeout(500)
    check(page.title() != '' and page.input_value('#templateSel') == '系统默认', '服务页加载并回显系统默认')
    check(page.input_value('[data-bind="margins.top"]') == '3.7', '服务页边距回显 3.7')
    check(page.evaluate('typeof window.SXWps') == 'object', 'settings.html 内联了 WPS 引擎 SXWps')
    check(page.evaluate('typeof window.SXCore') == 'object', 'settings.html 内联了内核 SXCore')

    # 新建模板 -> 改上边距 -> 保存
    page.click('#btnNewTpl')
    page.wait_for_timeout(200)
    name = page.input_value('#modalInput')
    page.fill('#modalInput', '服务端测试模板')
    page.click('#modalOk')
    page.wait_for_timeout(250)
    check(page.input_value('#templateSel') == '服务端测试模板', '新建模板并选中')
    page.fill('[data-bind="margins.top"]', '4.1')
    page.click('#btnSave')
    page.wait_for_timeout(700)
    toast = page.inner_text('#toast')
    check('已保存' in toast, '保存成功 toast: ' + toast)
    cfg = json.loads(api_get())
    check(cfg.get('current') == '服务端测试模板', '服务端 current 已更新')
    check(abs(cfg['custom']['服务端测试模板']['margins']['top'] - 4.1) < 1e-6, '服务端已写入模板参数 top=4.1')
    check(CONFIG.exists(), '配置文件 kuaipai_config.json 已落盘')

    # 服务端为唯一来源：写入干扰用的 localStorage 后刷新，仍应显示服务端数据
    page.evaluate("localStorage.setItem('kuaipai_config_v1', JSON.stringify({version:1,current:'脏数据',custom:{},redhead:{}}))")
    page.reload()
    page.wait_for_timeout(600)
    check(page.input_value('#templateSel') == '服务端测试模板', '刷新后从服务端读回当前模板（忽略脏 localStorage）')
    check(page.input_value('[data-bind="margins.top"]') == '4.1', '刷新后参数 top=4.1 保留')
    check('服务端测试模板' in page.inner_text('#templateSel'), '下拉列表含服务端模板')

    # 直接改服务端配置，刷新页面应回显（证明读取来自 /api/config）
    cfg['custom']['服务端测试模板']['margins']['top'] = 2.2
    api_post(cfg)
    page.reload()
    page.wait_for_timeout(600)
    check(page.input_value('[data-bind="margins.top"]') == '2.2', '外部改服务端配置后刷新回显 2.2')

    # 红头页签保存
    page.goto('about:blank')
    page.goto(BASE + '/settings.html#redhead')
    page.wait_for_timeout(600)
    check(page.is_visible('#panel-redhead'), 'hash=#redhead 直接进入红头页签')
    page.fill('#rhOrgan', '中共示例市委办公室')
    page.fill('#rhDocNo', '示例发〔2026〕1号')
    page.click('#btnRhSave')
    page.wait_for_timeout(600)
    check('红头设置已保存' in page.inner_text('#toast'), '红头保存 toast')
    cfg = json.loads(api_get())
    check(cfg.get('redhead', {}).get('organ') == '中共示例市委办公室', '服务端已保存红头机关')
    check(cfg.get('redhead', {}).get('docNo') == '示例发〔2026〕1号', '服务端已保存发文字号')

    # 红头「应用」按钮：页面自身有 SXWps 但无 WPS 文档 → 应给出保存提示而非报错
    check(page.evaluate('typeof window.SXWps.applyRedhead') == 'function', '页面可直接调用 SXWps.applyRedhead')
    check(errors == [], '服务页无 JS 错误: %s' % errors)
    browser.close()

print('ALL SERVER UI TESTS PASSED')
