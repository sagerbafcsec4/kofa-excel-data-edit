@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -X utf8 "pdf_helper.py" --uninstall
echo.
pause
