# -*- coding: utf-8 -*-
"""构建快排助手 WPS 加载项发行包（dist/jsaddons + zip + 安装脚本）。"""
import os, shutil, zipfile, io

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'src')
DIST = os.path.join(ROOT, 'dist')
ADDON_NAME = 'kuaipai'
ADDON_VER = '1.0.0'
ADDON_DIR_NAME = f'{ADDON_NAME}_{ADDON_VER}'
TITLE = '快排助手'
OUT_ADDON = os.path.join(DIST, 'jsaddons', ADDON_DIR_NAME)


def read(p):
    with io.open(p, 'r', encoding='utf-8') as f:
        return f.read()


def write(p, s, bom=False):
    os.makedirs(os.path.dirname(p), exist_ok=True)
    enc = 'utf-8-sig' if bom else 'utf-8'
    with io.open(p, 'w', encoding=enc, newline='\n') as f:
        f.write(s)


def build_settings_html():
    html = read(os.path.join(SRC, 'ui', 'settings.template.html'))
    css = read(os.path.join(SRC, 'ui', 'dialog.css'))
    core = read(os.path.join(SRC, 'core', 'core.js'))
    dialog = read(os.path.join(SRC, 'ui', 'dialog.js'))
    engine = read(os.path.join(SRC, 'wps', 'js', 'engine-wps.js'))
    html = html.replace('/*__DIALOG_CSS__*/', css)
    html = html.replace('/*__CORE_JS__*/', core)
    html = html.replace('/*__ENGINE_WPS_JS__*/', engine)
    html = html.replace('/*__DIALOG_JS__*/', dialog)
    return html


def build_addon():
    if os.path.exists(OUT_ADDON):
        shutil.rmtree(OUT_ADDON)
    os.makedirs(os.path.join(OUT_ADDON, 'js'), exist_ok=True)
    wps = os.path.join(SRC, 'wps')
    for name in ['ribbon.xml', 'package.json']:
        shutil.copy2(os.path.join(wps, name), os.path.join(OUT_ADDON, name))
    shutil.copy2(os.path.join(SRC, 'core', 'core.js'), os.path.join(OUT_ADDON, 'js', 'core.js'))
    for name in ['main.js', 'util.js', 'engine-wps.js', 'ribbon.js']:
        shutil.copy2(os.path.join(wps, 'js', name), os.path.join(OUT_ADDON, 'js', name))
    shutil.copytree(os.path.join(wps, 'images'), os.path.join(OUT_ADDON, 'images'))
    shutil.copy2(os.path.join(wps, 'server.ps1'), os.path.join(OUT_ADDON, 'server.ps1'))
    write(os.path.join(OUT_ADDON, '启动服务.bat'), START_SERVICE_BAT, bom=False)
    html = build_settings_html()
    write(os.path.join(OUT_ADDON, 'settings.html'), html)
    # 独立预览版（浏览器可打开，localStorage 演示）
    write(os.path.join(DIST, '快排助手_设置界面预览.html'), html)
    return html


START_SERVICE_BAT = '''@echo off
rem 启动快排助手本机参数服务（127.0.0.1:38471），供 WPS 内「参数设置 / 红头设置」弹窗读写配置。
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0server.ps1"
'''

INSTALL_PS1 = r'''# 快排助手 WPS 加载项 安装脚本（无需管理员权限，仅写入当前用户目录）
param([switch]$Silent)
$ErrorActionPreference = 'Stop'
$addonName = 'kuaipai'
$addonVer  = '1.0.0'
$dirName   = "${addonName}_${addonVer}"
$srcDir    = Join-Path $PSScriptRoot "jsaddons\$dirName"
$jsAddons  = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
$dstDir    = Join-Path $jsAddons $dirName
$publish   = Join-Path $jsAddons "publish.xml"

Write-Host "=============================================="
Write-Host "  快排助手 WPS 加载项 安装程序"
Write-Host "=============================================="

if (-not (Test-Path $srcDir)) {
    Write-Host "[错误] 找不到加载项文件：$srcDir" -ForegroundColor Red
    Write-Host "请先把整个压缩包完整解压后再运行本脚本。"
    exit 1
}

New-Item -ItemType Directory -Force -Path $jsAddons | Out-Null
if (Test-Path $dstDir) { Remove-Item -Recurse -Force $dstDir }
Copy-Item -Recurse -Force $srcDir $dstDir
Write-Host "[1/4] 已复制加载项到：$dstDir"

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$line = "    <jsplugin name=`"$addonName`" enable=`"enable_dev`" url=`"file://`" type=`"wps`" version=`"$addonVer`" />"

if (Test-Path $publish) {
    $text = [System.IO.File]::ReadAllText($publish, [System.Text.Encoding]::UTF8)
    if ($text -match ("name=`"" + [regex]::Escape($addonName) + "`"")) {
        Write-Host "[2/4] publish.xml 中已存在快排助手注册项，跳过注册。"
    } else {
        if ($text -notmatch '</jsplugins>') {
            if ($text -notmatch '<jsplugins>') {
                $text = "<jsplugins>`r`n$line`r`n</jsplugins>`r`n"
            } else {
                $text = $text + "`r`n</jsplugins>`r`n"
            }
        } else {
            $text = [regex]::Replace($text, '</jsplugins>', "$line`r`n</jsplugins>", 'None')
        }
        [System.IO.File]::WriteAllText($publish, $text, $utf8NoBom)
        Write-Host "[2/4] 已在 publish.xml 注册加载项（保留已有条目）。"
    }
} else {
    $text = "<?xml version=`"1.0`" encoding=`"UTF-8`"?>`r`n<jsplugins>`r`n$line`r`n</jsplugins>`r`n"
    [System.IO.File]::WriteAllText($publish, $text, $utf8NoBom)
    Write-Host "[2/4] 已创建 publish.xml 并注册加载项。"
}

# ---- 注册并启动本机参数服务（127.0.0.1:38471，仅本机回环，登录后自动隐藏启动）----
$serverPs1 = Join-Path $dstDir 'server.ps1'
$runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
try {
    $runCmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$serverPs1`""
    if (-not (Test-Path $runKey)) { New-Item -Path $runKey -Force | Out-Null }
    Set-ItemProperty -Path $runKey -Name 'KuaiPaiAddonServer' -Value $runCmd
    Write-Host "[3/4] 已登记随登录自动启动参数服务（HKCU Run: KuaiPaiAddonServer）。"
} catch {
    Write-Host "[3/4] 登记自动启动失败：$($_.Exception.Message)" -ForegroundColor Yellow
}

function Test-KpServer {
    try {
        $r = Invoke-WebRequest -Uri 'http://127.0.0.1:38471/ping' -UseBasicParsing -TimeoutSec 2
        return ($r.StatusCode -eq 200 -and $r.Content -match 'pong')
    } catch { return $false }
}

function Wait-KpServer {
    for ($i = 0; $i -lt 25; $i++) {
        Start-Sleep -Milliseconds 250
        if (Test-KpServer) { return $true }
    }
    return $false
}

if (Test-KpServer) {
    Write-Host "[4/4] 参数服务已在运行。"
} else {
    try {
        Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File', $serverPs1) | Out-Null
    } catch {
        Write-Host "[4/4] 启动参数服务（方式一）失败：$($_.Exception.Message)" -ForegroundColor Yellow
    }
    $ok = Wait-KpServer
    if (-not $ok) {
        # 方式二：通过 WMI 创建完全脱离安装进程的隐藏进程（部分环境 Start-Process 子进程会随安装窗口退出被结束）
        try {
            $cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$serverPs1`""
            $startup = New-CimInstance -ClassName Win32_ProcessStartup -Property @{ ShowWindow = [uint16]0 } -ClientOnly
            Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = $cmd; CurrentDirectory = $dstDir; ProcessStartupInformation = $startup } | Out-Null
        } catch {
            Write-Host "[4/4] 启动参数服务（方式二）失败：$($_.Exception.Message)" -ForegroundColor Yellow
        }
        $ok = Wait-KpServer
    }
    if ($ok) { Write-Host "[4/4] 参数服务已启动（http://127.0.0.1:38471）。" }
    else { Write-Host "[4/4] 参数服务暂未响应：设置窗口会自动改用本地页面方式打开，不影响使用；稍后可双击加载项目录下「启动服务.bat」启用配置服务。" -ForegroundColor Yellow }
}

Write-Host ""
Write-Host "安装完成！请完全退出 WPS（包括后台进程）后重新打开 WPS 文字。" -ForegroundColor Green
Write-Host "重启后功能区会出现「快排助手」选项卡。"
Write-Host ""
if (-not $Silent) {
    Write-Host "按回车键关闭..."
    Read-Host | Out-Null
}
'''

UNINSTALL_PS1 = r'''# 快排助手 WPS 加载项 卸载脚本
param([switch]$Silent)
$addonName = 'kuaipai'
$dirName   = "${addonName}_1.0.0"
$jsAddons  = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
$dstDir    = Join-Path $jsAddons $dirName
$publish   = Join-Path $jsAddons "publish.xml"

# 停止参数服务并移除登录自启项
try {
    Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -like '*kuaipai*server.ps1*' -and $_.CommandLine -notlike '*-Command*' -and $_.ProcessId -ne $PID } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
} catch {}
try {
    Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'KuaiPaiAddonServer' -ErrorAction SilentlyContinue
    Write-Host "已移除参数服务自启项。"
} catch {}
Start-Sleep -Milliseconds 300
if (Test-Path $dstDir) { Remove-Item -Recurse -Force $dstDir; Write-Host "已删除加载项目录。" }
if (Test-Path $publish) {
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $text = [System.IO.File]::ReadAllText($publish, [System.Text.Encoding]::UTF8)
    $text = [regex]::Replace($text, '(?m)^\s*<jsplugin\s+name="kuaipai"[^>]*/>\s*\r?\n?', '')
    [System.IO.File]::WriteAllText($publish, $text, $utf8NoBom)
    Write-Host "已从 publish.xml 移除注册项。"
}
Write-Host "卸载完成，重启 WPS 后生效。"
if (-not $Silent) { Read-Host | Out-Null }
'''

INSTALL_MD = '''快排助手 · WPS 加载项 安装说明
==============================

【方式一：一键安装（推荐）】
1. 先把压缩包完整解压到任意文件夹（不要在压缩包里直接运行）。
2. 双击运行「安装_WPS版.bat」（或在 PowerShell 中运行 install_wps.ps1）。
3. 完全退出 WPS（注意托盘/后台进程），重新打开 WPS 文字。
4. 功能区出现「快排助手」选项卡，即可使用。

【方式二：手动安装】
1. 关闭 WPS。
2. 把 jsaddons\\kuaipai_1.0.0 整个文件夹复制到：
   %APPDATA%\\kingsoft\\wps\\jsaddons\\
   （Win+R 输入 %APPDATA%\\kingsoft\\wps\\jsaddons 回车可直达）
3. 用记事本（UTF-8）打开该目录下 publish.xml（没有就新建），在 <jsplugins> 与 </jsplugins> 之间加入：
   <jsplugin name="kuaipai" enable="enable_dev" url="file://" type="wps" version="1.0.0" />
   注意保留文件里已有的其它条目。
4. 重新打开 WPS 文字。

【功能入口】
- 一键排版：按当前模板参数重排全文（页边距、各级标题/正文字体字号、固定行距、首行缩进、页码、清理、关键词加粗）。
- 选中快排：只重排选中的文字区域（不修改页面设置与页码）。
- 自动红头：自动识别文首红头并套红；文首没有红头时按红头设置生成机关标志、发文字号与红色分隔线。
- 参数设置：打开「一键排版自定义参数设置」，可新建/切换/保存/重命名/删除模板。
- 红头设置：设置发文机关标志、发文字号、签发人及红线参数。

【常见问题】
- 点击按钮没反应：确认 jsaddons\\kuaipai_1.0.0\\js\\main.js 存在，且 publish.xml 的 name/version 与文件夹名一致；完全退出 WPS 后重试。
- 设置窗口：本机参数服务在线时由 http://127.0.0.1:38471/settings.html 打开；服务未启动时会自动改用加载项目录下的 settings.html 打开，功能不受影响，不会再弹出提示框。
- 配置保存位置：%APPDATA%\\kingsoft\\wps\\jsaddons\\kuaipai_1.0.0\\kuaipai_config.json
  （由随加载项安装的本机参数服务提供读写；服务仅监听 127.0.0.1:38471，不联网）。
- 参数服务：安装脚本会登记登录自启（注册表 HKCU\\...\\Run 的 KuaiPaiAddonServer）并立即启动；
  如果想让配置服务生效，双击加载项目录下的「启动服务.bat」即可（无需重装）。

【卸载】
双击「卸载_WPS版.bat」即可移除加载项与注册项，重启 WPS 生效。
'''

BUILD_BAT = '''@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install_wps.ps1"
'''
UNBUILD_BAT = '''@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall_wps.ps1"
'''


def build_package():
    os.makedirs(DIST, exist_ok=True)
    zip_path = os.path.join(DIST, f'快排助手_WPS版_v{ADDON_VER}.zip')
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as z:
        # addon files
        for base, dirs, files in os.walk(OUT_ADDON):
            for fn in files:
                full = os.path.join(base, fn)
                rel = os.path.relpath(full, DIST).replace('\\', '/')
                z.write(full, rel)
        # scripts
        z.writestr('安装_WPS版.bat', BUILD_BAT.encode('utf-8'))
        z.writestr('卸载_WPS版.bat', UNBUILD_BAT.encode('utf-8'))
        z.writestr('install_wps.ps1', INSTALL_PS1.encode('utf-8-sig'))
        z.writestr('uninstall_wps.ps1', UNINSTALL_PS1.encode('utf-8-sig'))
        z.writestr('安装说明.txt', INSTALL_MD.encode('utf-8-sig'))
    return zip_path


if __name__ == '__main__':
    os.makedirs(DIST, exist_ok=True)
    build_addon()
    zp = build_package()
    print('addon:', OUT_ADDON)
    print('zip  :', zp, os.path.getsize(zp), 'bytes')
