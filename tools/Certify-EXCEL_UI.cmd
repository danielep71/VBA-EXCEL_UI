@echo off
setlocal EnableExtensions

rem Certifies the checked-out commit in Excel: builds a development workbook in
rem a new bundle folder next to the checkout, compiles it, runs
rem Test_EXCEL_UI_RunReleaseCertification and collects the evidence.
rem Double-click it, or run it from a command prompt; arguments are passed on
rem to Certify-EXCEL_UI.ps1.
rem This launcher passes -Unattended itself, so the run needs no key press and
rem no click and the window closes at the end; the result is in the bundle.
rem To run attended, start Certify-EXCEL_UI.ps1 from a PowerShell prompt
rem without -Unattended. See docs\EXCEL_CERTIFICATION.md.

set "SCRIPT=%~dp0Certify-EXCEL_UI.ps1"

rem -Unattended is passed once, even when it is also among the arguments.
set "UNATTENDED_ARG=-Unattended"
:scan
if "%~1"=="" goto scanned
if /i "%~1"=="-Unattended" set "UNATTENDED_ARG="
shift /1
goto scan
:scanned

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    exit /b 1
)

cd /d "%~dp0.."
echo VBA Excel UI certification
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" %UNATTENDED_ARG% %*
set "CODE=%ERRORLEVEL%"
exit /b %CODE%
