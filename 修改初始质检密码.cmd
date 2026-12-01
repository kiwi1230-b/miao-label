@echo off
chcp 65001 >nul
cd /d "%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo 没有找到 Node.js，请先安装 Node.js。
  pause
  exit /b 1
)
echo 初始质检密码：第一次进入质检时使用，进入后会要求设置自己的密码。出厂默认是 111。
echo 请输入新的初始密码，然后按回车（直接按回车表示不需要密码）：
set "NEWPWD="
set /p NEWPWD=新的初始密码：
node tools\set-qc-password.cjs "%NEWPWD%"
set "NEWPWD="
echo 刷新网页后生效。
pause
