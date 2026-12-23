@echo off
setlocal
chcp 65001 >nul
set "ROOT=%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "TESSDATA_PREFIX=..\tessdata"
set "PATH=%ROOT%tools\tesseract;%ROOT%tools\poppler;%ROOT%tools\libreoffice\program;%ROOT%runtime;%PATH%"
cd /d "%ROOT%app"
"%ROOT%runtime\python.exe" -I "%ROOT%app\self_check.py"
set "CHECK_RC=%ERRORLEVEL%"
echo.
echo The report is in the package root folder.
pause
exit /b %CHECK_RC%
