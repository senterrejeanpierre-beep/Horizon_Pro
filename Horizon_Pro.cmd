@echo off
setlocal

set "PROJECT_DIR=%~dp0"
cd /d "%PROJECT_DIR%" || exit /b 1

where py >nul 2>nul
if not errorlevel 1 (
    py -3 "main.py"
    exit /b %errorlevel%
)

where python >nul 2>nul
if not errorlevel 1 (
    python "main.py"
    exit /b %errorlevel%
)

echo Python introuvable.
pause
exit /b 1
