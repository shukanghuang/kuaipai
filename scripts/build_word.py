# -*- coding: utf-8 -*-
"""构建快排助手 Word 加载项（Office.js 任务窗格）发行包。"""
import os, io, shutil, zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'src')
DIST = os.path.join(ROOT, 'dist')
OUT = os.path.join(DIST, 'word')


def read(p):
    with io.open(p, 'r', encoding='utf-8') as f:
        return f.read()


def write(p, s, bom=False):
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with io.open(p, 'w', encoding='utf-8-sig' if bom else 'utf-8', newline='\n') as f:
        f.write(s)


def build_word():
    if os.path.exists(OUT):
        shutil.rmtree(OUT)
    os.makedirs(OUT, exist_ok=True)
    w = os.path.join(SRC, 'word')

    html = read(os.path.join(w, 'taskpane.template.html'))
    html = html.replace('/*__DIALOG_CSS__*/', read(os.path.join(SRC, 'ui', 'dialog.css')))
    html = html.replace('/*__CORE_JS__*/', read(os.path.join(SRC, 'core', 'core.js')))
    html = html.replace('/*__WORD_ENGINE_JS__*/', read(os.path.join(w, 'engine-word.js')))
    html = html.replace('/*__WORD_BRIDGE_JS__*/', read(os.path.join(w, 'word-bridge.js')))
    html = html.replace('/*__DIALOG_JS__*/', read(os.path.join(SRC, 'ui', 'dialog.js')))
    write(os.path.join(OUT, 'taskpane.html'), html)
    write(os.path.join(OUT, '快排助手_Word界面预览.html'), html)

    for name in ['commands.html', 'commands.js', 'server.js', 'manifest.xml']:
        shutil.copy2(os.path.join(w, name), os.path.join(OUT, name))
    shutil.copytree(os.path.join(w, 'assets'), os.path.join(OUT, 'assets'))
    shutil.copytree(os.path.join(w, 'certs'), os.path.join(OUT, 'certs'))

    write(os.path.join(OUT, '启动Word版服务器.bat'), '@echo off\r\nchcp 65001 >nul\r\ntitle 快排助手 Word 加载项本地服务\r\nwhere node >nul 2>nul\r\nif errorlevel 1 (\r\n  echo 未检测到 Node.js，请先安装 Node.js 后重试。\r\n  pause\r\n  exit /b 1\r\n)\r\necho 首次使用请先右键以管理员身份运行「导入证书.bat」信任本地 HTTPS 证书。\r\nnode "%~dp0server.js"\r\npause\r\n')
    write(os.path.join(OUT, '导入证书.bat'), '@echo off\r\nchcp 65001 >nul\r\ncertutil -user -addstore Root "%~dp0certs\\localhost.crt"\r\nif errorlevel 1 (\r\n  echo 导入证书失败，可尝试手动双击 certs\\localhost.crt 安装到「受信任的根证书颁发机构」。\r\n) else (\r\n  echo 证书已导入当前用户受信任根存储。\r\n)\r\npause\r\n')

    readme = '''快排助手 · Word 版（Office.js 任务窗格加载项）
================================================

一、与其他版本的关系
- WPS 版：零配置，安装即用（见「快排助手_WPS版」压缩包）。
- Word 版（本包）：Microsoft Word 任务的窗格加载项，与 WPS 版共享同一套参数模板、
  段落识别、清理与关键词规则；界面一致，内嵌在任务窗格中。需要本机有 Node.js，
  并通过本地 HTTPS（https://localhost:3443）加载页面。

二、快速开始（Windows 桌面版 Word）
1. 安装 Node.js（https://nodejs.org ，LTS 即可）。
2. 双击「导入证书.bat」，把 certs\\localhost.crt 导入「当前用户→受信任的根证书颁发机构」
   （Windows 会弹出安全警告，选「是」）。
3. 双击「启动Word版服务器.bat」，保持黑色窗口开启（可最小化）。
   验证：浏览器打开 https://localhost:3443/taskpane.html 应能看到「快排助手」界面。
4. 旁加载 manifest.xml（任选其一）：
   A. 已安装 Office 加载项调试工具（推荐）：
      在本目录打开终端执行：
        npx office-addin-debugging start manifest.xml desktop
      它会自动在 Word 中注册并打开加载项（首次会询问是否信任证书/安装依赖，选是）。
   B. 共享文件夹目录（Word 2016 及以上 MSI 版 / Microsoft 365 均支持）：
      - 把本目录（含 manifest.xml）放到一个网络共享或本地文件夹，例如 C:\\KuaiPaiAddin；
      - Word → 文件 → 选项 → 信任中心 → 信任中心设置 → 受信任的加载项目录 →
        添加该文件夹路径，勾选「在菜单中显示」，确定后重启 Word；
      - Word → 插入 → 我的加载项 → 共享文件夹 → 选择「快排助手」→「添加」。
5. 「开始」选项卡会出现「快排助手」分组和「打开快排助手」按钮；点击打开任务窗格。

三、Word 版功能入口
任务窗格顶部有三个操作按钮：
- 一键排版：对全文排版（清理 → 识别角色 → 字体字号/行距/缩进/对齐 → 页边距 → 页码）。
- 选中快排：先选中文字，再点击，只重排选中段落。
- 自动红头：按「红头设置」页签里的内容，在文首生成红头；已有红头则就地套红。
下方页签与 WPS 版一致：排版参数 / 红头设置，支持模板的新建、切换、保存、重命名、删除。
参数保存在任务窗格 localStorage（键 kuaipai_word_config_v1）。

四、Word 版与 WPS 版的差异（Office.js 能力限制）
- 「标准网格设置（22×28）」在 Office.js 中无对应接口，Word 版会忽略该项；
- 关键词加粗的「整句加粗 / 仅关键词加粗」在 Word 版按整段加粗处理；
- 红头机关标志的横向缩放（%）未应用；自动红头依赖 OOXML 写入，Word 打开后如页码域未刷新，
  可按 Ctrl+A 后 F9 更新域，或打印预览触发更新；
- 表格内文字在 Word 版未特别排除（WPS 版会跳过表格内段落）；如文档含表格且不希望被改动，
  可先选中表格以外的内容使用「选中快排」。

五、自己托管到任意 HTTPS 静态站点
把 manifest.xml 中所有 https://localhost:3443 替换为你的站点地址，上传 taskpane.html、
commands.html、commands.js、assets 即可；然后按上面第 4 步旁加载 manifest.xml。
'''
    write(os.path.join(OUT, 'README_Word版.txt'), readme, bom=True)

    zp = os.path.join(DIST, '快排助手_Word版_v1.0.0.zip')
    with zipfile.ZipFile(zp, 'w', zipfile.ZIP_DEFLATED) as z:
        for base, dirs, files in os.walk(OUT):
            for fn in files:
                full = os.path.join(base, fn)
                rel = os.path.relpath(full, OUT).replace('\\', '/')
                z.write(full, '快排助手_Word版/' + rel)
    return zp


if __name__ == '__main__':
    print('word zip:', build_word())
