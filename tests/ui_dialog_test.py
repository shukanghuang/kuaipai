# -*- coding: utf-8 -*-
"""用 Playwright + 本机 Edge 对设置界面做真实浏览器交互回归。"""
import json, os, sys, pathlib, tempfile
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parent.parent
EDGE = r"C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"
PREVIEW = (ROOT / 'dist' / '快排助手_设置界面预览.html').as_uri()
SHOT = pathlib.Path(tempfile.gettempdir()) / 'kuaipai_test_shots'
SHOT.mkdir(parents=True, exist_ok=True)

def check(cond, msg):
    if not cond:
        raise AssertionError(msg)
    print('  ok -', msg)

with sync_playwright() as p:
    browser = p.chromium.launch(executable_path=EDGE, headless=True, args=['--disable-gpu'])
    ctx = browser.new_context(viewport={'width': 1000, 'height': 760})
    page = ctx.new_page()
    errors = []
    page.on('pageerror', lambda e: errors.append(str(e)))
    page.on('console', lambda m: errors.append(m.text) if m.type == 'error' else None)
    page.goto(PREVIEW)
    page.wait_for_timeout(400)

    # ---- 默认态 ----
    check(page.input_value('#templateSel') == '系统默认', '默认模板为系统默认')
    check(page.input_value('[data-bind="margins.top"]') == '3.7', '上边距默认 3.7')
    check(page.input_value('[data-bind="margins.bottom"]') == '3.5', '下边距默认 3.5')
    check(page.input_value('[data-bind="margins.left"]') == '2.8', '左边距默认 2.8')
    check(page.input_value('[data-bind="margins.right"]') == '2.6', '右边距默认 2.6')
    check(page.input_value('[data-bind="margins.header"]') == '1.5', '页眉距默认 1.5')
    check(page.input_value('[data-bind="margins.footer"]') == '2.5', '页脚距默认 2.5')
    row = '#fontRows tr[data-role="%s"] '
    check(page.input_value(row % 'mainTitle' + '[data-field="font"]') == '方正小标宋简体', '主标题字体默认')
    check(page.input_value(row % 'mainTitle' + '[data-field="size"]') == '22', '主标题字号默认二号(22)')
    check(page.input_value(row % 'mainTitle' + '[data-field="bold"]') == 'false', '主标题默认不加粗')
    check(page.input_value(row % 'mainTitle' + '[data-field="lineHeight"]') == '32', '主标题行距默认 32')
    check(page.input_value(row % 'mainTitle' + '[data-field="indent"]') == '0', '主标题缩进默认 0')
    check(page.input_value(row % 'h1' + '[data-field="font"]') == '黑体', '一级标题默认黑体')
    check(page.input_value(row % 'h2' + '[data-field="font"]') == '楷体_GB2312', '二级标题默认楷体')
    check(page.input_value(row % 'h3' + '[data-field="bold"]') == 'true', '三级标题默认加粗')
    check(page.input_value(row % 'body' + '[data-field="font"]') == '仿宋_GB2312', '正文默认仿宋_GB2312')
    check(page.input_value(row % 'body' + '[data-field="indent"]') == '2', '正文默认缩进 2')
    check(page.input_value(row % 'pageNumber' + '[data-field="font"]') == '宋体', '页码默认宋体')
    check(page.input_value(row % 'pageNumber' + '[data-field="size"]') == '14', '页码默认四号(14)')
    check(page.input_value('#latinFont') == 'Times New Roman', '英文和数字默认 Times New Roman')
    check(page.input_value('[data-kw="shi"]') == 'whole', '关键词 一是至十是 默认整句加粗')
    check(page.input_value('[data-kw="yao"]') == 'whole', '关键词 一要至十要 默认整句加粗')
    check(page.input_value('[data-kw="di"]') == 'none', '关键词 第一至第十 默认不加粗')
    check(page.input_value('#pnAlign') == 'oddEven', '页码对齐默认奇偶不同')
    check(page.input_value('#pnEnabled') == 'true', '页码开启默认是')
    check(page.input_value('#pnLeft') == '—' and page.input_value('#pnRight') == '—', '页码左右符号默认 —')
    check(page.input_value('[data-clean="aiSymbols"]') == 'true', '清理 AI 符号默认是')
    check(page.input_value('[data-clean="spaces"]') == 'true', '删除空格默认是')
    check(page.input_value('[data-clean="latinFont"]') == 'true', '英文和数字字体默认是')
    check(page.is_disabled('[data-bind="margins.top"]'), '系统默认模板输入框锁定')
    check(page.is_disabled('#btnSave'), '系统默认模板保存按钮禁用')
    check('默认模板不能调整参数' in page.inner_text('#tplHint'), '显示默认模板提示')

    # ---- 新建模板 ----
    page.click('#btnNewTpl')
    page.wait_for_selector('#modalMask:not(.hidden)')
    check(page.input_value('#modalInput') == '我的模板', '新建模板默认名 我的模板')
    page.fill('#modalInput', '市委公文')
    page.click('#modalOk')
    page.wait_for_timeout(150)
    check(page.input_value('#templateSel') == '市委公文', '新建后选中市委公文')
    check(page.inner_text('#activeTplLabel') == '市委公文', '头部显示当前模板')
    check(not page.is_disabled('[data-bind="margins.top"]'), '自定义模板可编辑')
    check(not page.is_disabled('#btnSave'), '自定义模板可保存')
    st = json.loads(page.evaluate("localStorage.getItem('kuaipai_config_v1')"))
    check(st['current'] == '市委公文' and '市委公文' in st['custom'], 'localStorage 已保存新模板')

    # ---- 修改并保存 ----
    page.fill('[data-bind="margins.top"]', '3.0')
    page.fill(row % 'body' + '[data-field="lineHeight"]', '29')
    page.select_option(row % 'body' + '[data-field="font"]', '仿宋')
    page.select_option('[data-kw="shi"]', 'keyword')
    page.check('[data-check="standardGrid"]')
    page.click('#btnSave')
    page.wait_for_timeout(200)
    check('已保存' in page.inner_text('#toast'), '保存 toast 提示')
    st = json.loads(page.evaluate("localStorage.getItem('kuaipai_config_v1')"))
    p0 = st['custom']['市委公文']
    check(p0['margins']['top'] == 3.0, '保存上边距 3.0')
    check(p0['fonts']['body']['lineHeight'] == 29 and p0['fonts']['body']['font'] == '仿宋', '保存正文字体行距')
    check(p0['keywords']['shi'] == 'keyword', '保存关键词模式')
    check(p0['standardGrid'] is True, '保存标准网格勾选')

    # ---- 刷新持久化 ----
    page.reload()
    page.wait_for_timeout(400)
    check(page.input_value('#templateSel') == '市委公文', '刷新后仍为当前模板')
    check(page.input_value('[data-bind="margins.top"]') == '3', '刷新后上边距 3.0')
    check(page.input_value(row % 'body' + '[data-field="font"]') == '仿宋', '刷新后正文字体')
    check(page.input_value('[data-kw="shi"]') == 'keyword', '刷新后关键词模式')
    check(page.is_checked('[data-check="standardGrid"]'), '刷新后标准网格勾选')

    # ---- 新建第二个、删除 ----
    page.click('#btnNewTpl'); page.wait_for_selector('#modalMask:not(.hidden)')
    check(page.input_value('#modalInput') == '我的模板', '无重名时默认名 我的模板')
    page.fill('#modalInput', '临时模板'); page.click('#modalOk'); page.wait_for_timeout(150)
    check(page.input_value('#templateSel') == '临时模板', '新建临时模板')
    page.click('#btnDeleteTpl'); page.wait_for_selector('#modalMask:not(.hidden)')
    check('确定删除模板' in page.inner_text('#modalMsg'), '删除确认提示')
    page.click('#modalOk'); page.wait_for_timeout(200)
    st = json.loads(page.evaluate("localStorage.getItem('kuaipai_config_v1')"))
    check('临时模板' not in st['custom'], '删除后模板移除')
    check(page.input_value('#templateSel') == '系统默认', '删除当前模板后回到系统默认')

    # ---- 切换回市委公文并重命名 ----
    page.select_option('#templateSel', '市委公文'); page.wait_for_timeout(150)
    check(page.input_value('[data-bind="margins.top"]') == '3', '切换模板载入参数')
    page.click('#btnRenameTpl'); page.wait_for_selector('#modalMask:not(.hidden)')
    page.fill('#modalInput', '政府公文'); page.click('#modalOk'); page.wait_for_timeout(200)
    st = json.loads(page.evaluate("localStorage.getItem('kuaipai_config_v1')"))
    check('政府公文' in st['custom'] and '市委公文' not in st['custom'], '重命名生效')
    check(page.input_value('#templateSel') == '政府公文' and st['current'] == '政府公文', '重命名后当前模板同步')

    # ---- 红头设置 ----
    page.click('.tab-btn[data-tab="redhead"]'); page.wait_for_timeout(150)
    check(page.is_visible('#panel-redhead') and not page.is_visible('#panel-layout'), '切换到红头设置页')
    check(page.input_value('#rhOrgan') == 'XX政府文件', '红头机关标志预填可编辑示例 XX政府文件')
    check(page.input_value('#rhDocNo') == 'XX政府〔2027〕XX号', '发文字号预填可编辑示例 XX政府〔2027〕XX号')
    check(page.input_value('#rhIssuer') == 'XXX', '签发人预填可编辑示例 XXX')
    page.fill('#rhOrgan', 'XX市人民政府文件')
    page.fill('#rhDocNo', 'X政发〔2026〕1号')
    page.fill('#rhIssuer', '张三')
    page.click('#btnRhSave'); page.wait_for_timeout(200)
    check('红头设置已保存' in page.inner_text('#toast'), '红头保存提示')
    st = json.loads(page.evaluate("localStorage.getItem('kuaipai_config_v1')"))
    check(st['redhead']['organ'] == 'XX市人民政府文件' and st['redhead']['docNo'] == 'X政发〔2026〕1号', '红头参数持久化')
    page.reload(); page.wait_for_timeout(500)
    check(page.is_visible('#panel-redhead'), '刷新后仍停留在红头设置页（hash）')
    check(page.input_value('#rhOrgan') == 'XX市人民政府文件', '刷新后红头机关保留')

    # ---- 截图（最终排版参数页） ----
    page.click('.tab-btn[data-tab="layout"]'); page.wait_for_timeout(150)
    page.screenshot(path=str(SHOT / 'ui_final_1000.png'))

    # ---- 窄屏（Word 任务窗格 360px）无横向溢出 ----
    ctx2 = browser.new_context(viewport={'width': 360, 'height': 800})
    p2 = ctx2.new_page()
    errs2 = []
    p2.on('pageerror', lambda e: errs2.append(str(e)))
    p2.goto((ROOT / 'dist' / 'word' / 'taskpane.html').as_uri())
    p2.wait_for_timeout(500)
    sw = p2.evaluate('document.documentElement.scrollWidth')
    iw = p2.evaluate('window.innerWidth')
    check(sw <= iw + 1, f'360px 任务窗格无横向溢出 (scrollWidth={sw}, innerWidth={iw})')
    check(not errs2, '任务窗格无 JS 错误: ' + str(errs2))
    p2.screenshot(path=str(SHOT / 'ui_word_360.png'))

    check(not errors, 'WPS 设置页无 JS 错误: ' + str(errors))
    browser.close()
print('ALL UI TESTS PASSED')
