@echo off
chcp 65001 >nul
cd /d "%~dp0"

if "%~1"=="" (
  echo 请把一个或多个 Word、Excel、PPT 或 PDF 文件拖到本 BAT 图标上。
  pause
  exit /b 1
)

if exist "%~dp0.venv\Scripts\python.exe" (
  "%~dp0.venv\Scripts\python.exe" "%~dp0scan_document.py" %*
) else (
  py -3 "%~dp0scan_document.py" %*
)

if errorlevel 1 pause
