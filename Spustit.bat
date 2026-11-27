@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem Pretazeny soubor na ikonu = rovnou vytvorit arch bez okna
if not "%~1"=="" (
    py "%~dp0sociometrie.py" "%~1"
    pause
    exit /b
)
where pyw >nul 2>nul
if %errorlevel%==0 (
    start "" pyw "%~dp0sociometrie.py"
    exit /b
)
py "%~dp0sociometrie.py"
if errorlevel 1 pause
