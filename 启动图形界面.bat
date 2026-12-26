@echo off
chcp 65001 >nul
cd /d "%~dp0"

if exist "%~dp0.venv\Scripts\pythonw.exe" (
  start "" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0gui_app.py"
  exit /b 0
)

py -3 "%~dp0gui_app.py"
if errorlevel 1 (
  echo.
  echo 图形界面启动失败。若缺少依赖，请先运行：
  echo   py -3 -m pip install -r requirements.txt
  pause
)
