@echo off
chcp 65001 >nul
certutil -user -addstore Root "%~dp0certs\localhost.crt"
if errorlevel 1 (
  echo 导入证书失败，可尝试手动双击 certs\localhost.crt 安装到「受信任的根证书颁发机构」。
) else (
  echo 证书已导入当前用户受信任根存储。
)
pause
