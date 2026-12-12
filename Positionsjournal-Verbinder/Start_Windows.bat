@echo off
setlocal
cd /d "%~dp0"

where pyw >nul 2>&1
if %errorlevel%==0 (
    start "" pyw "Positionsjournal_Verbinder.pyw"
    exit /b 0
)

where pythonw >nul 2>&1
if %errorlevel%==0 (
    start "" pythonw "Positionsjournal_Verbinder.pyw"
    exit /b 0
)

where py >nul 2>&1
if %errorlevel%==0 (
    start "" py "main.py"
    exit /b 0
)

where python >nul 2>&1
if %errorlevel%==0 (
    start "" python "main.py"
    exit /b 0
)

echo.
echo [FEHLER] Python 3 wurde auf diesem Windows-System nicht gefunden.
echo Bitte installiere Python 3 von https://www.python.org/downloads/
echo (im Installer bitte "Add python.exe to PATH" ankreuzen).
echo.
pause
exit /b 1
