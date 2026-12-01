@echo off
chcp 65001 >nul
cd /d "%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo 没有找到 Node.js，请先安装 Node.js，或直接把 app 文件夹放到网站上打开。
  pause
  exit /b 1
)
echo 大脸喵标注平台已启动：http://127.0.0.1:8080
echo 使用期间请不要关闭这个窗口。
start "" /b cmd /c "ping -n 3 127.0.0.1 >nul & start "" http://127.0.0.1:8080/"
node tools\serve.mjs . 8080
