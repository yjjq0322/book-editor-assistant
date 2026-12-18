@echo off
rem 图书智能编辑助手 一键启动
cd /d "%~dp0"
set PY=C:\Users\madon\.qwenworkcn\bin\python\python.exe
if not exist "%PY%" set PY=python
start "BookEditorAssistant" /min "%PY%" server.py
timeout /t 2 /nobreak >nul
start "" http://127.0.0.1:8090
