@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Instaluji potrebne knihovny (openpyxl, anthropic, pymupdf, pillow)...
py -m pip install --upgrade -r requirements.txt
echo.
echo Hotovo. Okno muzete zavrit.
pause
