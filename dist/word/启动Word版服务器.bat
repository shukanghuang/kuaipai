@echo off
chcp 65001 >nul
title 快排助手 Word 加载项本地服务
where node >nul 2>nul
if errorlevel 1 (
  echo 未检测到 Node.js，请先安装 Node.js 后重试。
  pause
  exit /b 1
)
echo 首次使用请先右键以管理员身份运行「导入证书.bat」信任本地 HTTPS 证书。
node "%~dp0server.js"
pause
