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
REM  Excel 高速全文検索クライアント起動スクリプト
REM  - 引数なし: search_query.conf にキーワードがあれば自動検索＋CSV出力
REM              キーワード未設定の場合は対話型検索コンソールを起動
REM  - 引数あり: コマンドライン検索（例: run_search.bat -q "収入 保障" -o result.csv）
REM ============================================================================

set "APP_DIR=%~dp0"
set "CONFIG_FILE=%APP_DIR%search4excel.conf"
set "CLASSPATH=%APP_DIR%classes;%APP_DIR%lib\*"
set "JAVA_OPTS=-Xms64m -Xmx256m -Dfile.encoding=UTF-8 -Dsun.stdout.encoding=UTF-8 -Dsun.stderr.encoding=UTF-8 -Dsun.stdin.encoding=UTF-8"

if not exist "%APP_DIR%classes\ExcelFastSearcher.class" (
    echo [エラー] コンパイル済みクラスが見つかりません。先に build.bat を実行してください。
    pause
    exit /b 1
)

java %JAVA_OPTS% -cp "%CLASSPATH%" ExcelFastSearcher --config "%CONFIG_FILE%" %*
set "EXIT_CODE=%ERRORLEVEL%"

endlocal & exit /b %EXIT_CODE%
