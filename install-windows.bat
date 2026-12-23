@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

if not exist "%~dp0install.mjs" goto :missing_script

where node >nul 2>&1
if errorlevel 1 goto :missing_node

node "%~dp0install.mjs" %*
set "EXIT_CODE=%errorlevel%"
echo.
if not "%EXIT_CODE%"=="0" echo [ERROR] Install failed with exit code %EXIT_CODE%.
pause
exit /b %EXIT_CODE%

:missing_script
echo [ERROR] install.mjs not found in current folder.
echo Please extract the entire ZIP archive first, then double-click install-windows.bat.
echo.
pause
exit /b 1

:missing_node
echo [ERROR] Node.js not found. Please install Node.js 18+ first.
echo.
pause
exit /b 1
