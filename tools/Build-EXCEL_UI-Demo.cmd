@echo off
setlocal EnableExtensions

rem Builds the demo workbook from the checked-out commit in Excel, checks it,
rem and writes it with its SHA-256 in a new folder next to the checkout.
rem Double-click it, or run it from a command prompt; arguments are passed on
rem to Build-EXCEL_UI-Demo.ps1. The build needs no key press and no click,
rem and the window closes at the end; build.log and build.json are in the
rem output folder. See RELEASING.md.

set "SCRIPT=%~dp0Build-EXCEL_UI-Demo.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    exit /b 1
)

cd /d "%~dp0.."
echo VBA Excel UI demo workbook build
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" %*
set "CODE=%ERRORLEVEL%"
exit /b %CODE%
