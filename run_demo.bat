@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=C:\Users\admin\AppData\Local\Programs\Python\Python312\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" -m agent.graph_agent --no-llm --demo
echo.
pause
