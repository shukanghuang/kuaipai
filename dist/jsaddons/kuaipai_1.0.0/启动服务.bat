@echo off
rem 启动快排助手本机参数服务（127.0.0.1:38471），供 WPS 内「参数设置 / 红头设置」弹窗读写配置。
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0server.ps1"
