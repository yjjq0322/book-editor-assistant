@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动图书智能编辑助手（本地版）...
echo 提示：请确保 Ollama 已运行（装好后默认会开机自启）。
echo.
start "编辑助手服务" python server.py
timeout /t 3 /nobreak >nul
start "" http://127.0.0.1:8088
echo 已打开浏览器。若页面打不开，请确认上方“编辑助手服务”窗口没有报错。
echo 关闭该服务窗口即可停止工具。
