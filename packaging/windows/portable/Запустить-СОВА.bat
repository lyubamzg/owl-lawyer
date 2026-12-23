@echo off
setlocal
chcp 65001 >nul
title SOVA
set "ROOT=%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "TESSDATA_PREFIX=..\tessdata"
set "PATH=%ROOT%tools\tesseract;%ROOT%tools\poppler;%ROOT%tools\libreoffice\program;%ROOT%runtime;%PATH%"
if not exist "%ROOT%runtime\pythonw.exe" (
  echo ERROR: runtime folder not found.
  echo Extract the entire ZIP first. Do not run this file inside the ZIP viewer.
  pause
  exit /b 1
)
if not exist "%ROOT%app\desktop_app.py" (
  echo ERROR: app folder not found. Extract the entire ZIP first.
  pause
  exit /b 1
)
start "SOVA" /D "%ROOT%app" "%ROOT%runtime\pythonw.exe" "%ROOT%app\run_sova.py"
