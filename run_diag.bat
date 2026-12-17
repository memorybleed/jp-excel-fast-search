@echo off
setlocal
REM Diagnose one .xls file (read-only, no cell text is printed)
REM Usage: run_diag.bat "C:\path\file.xls"

set "APP_DIR=%~dp0"

if "%~1"=="" (
    echo Usage: run_diag.bat "C:\path\file.xls"
    exit /b 1
)
if not exist "%APP_DIR%classes\XlsDiagnostic.class" (
    echo [ERROR] XlsDiagnostic.class not found. Run build.bat first.
    exit /b 1
)

java -Xmx512m -cp "%APP_DIR%classes;%APP_DIR%lib\*" XlsDiagnostic "%~1"
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%
