@echo off
if "%_SEARCH4EXCEL_UTF8%"=="1" goto :utf8_main
chcp 65001 >nul
setlocal
set "_SEARCH4EXCEL_UTF8=1"
cmd /c ""%~f0" %*"
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%

:utf8_main
setlocal

REM ============================================================================
REM  自動回帰テスト実行スクリプト（JDK 8 対応・外部テストFW不要）
REM  ※ 毎回必ず build.bat で本体を再コンパイルしてからテストを実行します。
REM ============================================================================

set "APP_DIR=%~dp0"
set "LIB_DIR=%APP_DIR%lib"
set "CLASSES_DIR=%APP_DIR%classes"
set "TEST_SRC=%APP_DIR%test\SelfTest.java"
set "TEST_OUT=%APP_DIR%classes_test"

echo [情報] 本体ソースを最新状態で再コンパイルしています...
call "%APP_DIR%build.bat"
if errorlevel 1 exit /b 1

if not exist "%TEST_OUT%" mkdir "%TEST_OUT%"

echo [情報] テストソースをコンパイルしています...
javac -J-Dfile.encoding=UTF-8 -encoding UTF-8 -source 1.8 -target 1.8 -cp "%CLASSES_DIR%;%LIB_DIR%\*" -d "%TEST_OUT%" "%TEST_SRC%"
if errorlevel 1 (
    echo [エラー] テストのコンパイルに失敗しました。
    exit /b 1
)

echo [情報] 回帰テストを実行しています...
java -Xms64m -Xmx256m -Dfile.encoding=UTF-8 -Dsun.stdout.encoding=UTF-8 -Dsun.stderr.encoding=UTF-8 -cp "%TEST_OUT%;%CLASSES_DIR%;%LIB_DIR%\*" SelfTest
set "RC=%ERRORLEVEL%"

endlocal & exit /b %RC%
