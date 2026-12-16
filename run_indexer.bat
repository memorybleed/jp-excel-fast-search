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
REM  Excel 差分インデックス バックグラウンド更新スクリプト
REM  - Windows 低優先度 (/low) + javaw で画面を出さず静かに実行
REM  - タスクスケジューラによる定期実行（例: 30分〜1時間毎）に対応
REM
REM  使用方法:
REM    run_indexer.bat                         (下の既定TARGET_DIRをバックグラウンド更新)
REM    run_indexer.bat "D:\Docs"               (指定フォルダをバックグラウンド更新)
REM    run_indexer.bat "D:\Docs" --foreground  (フォアグラウンド実行・進捗表示)
REM    run_indexer.bat "D:\Docs" --full        (差分無視・全再構築)
REM ============================================================================

set "APP_DIR=%~dp0"

REM --- 環境設定（現場に合わせて TARGET_DIR を変更してください） ---
set "TARGET_DIR=C:\ExcelDocs"
set "INDEX_DIR=%APP_DIR%index_data"
set "LOG_DIR=%APP_DIR%logs"
set "THREADS=2"
set "SLEEP_MS=10"
set "JAVA_OPTS=-Xms64m -Xmx512m -Dfile.encoding=UTF-8"

set "FOREGROUND=0"
set "EXTRA_ARGS="

REM 引数解析
:parse_args
if "%~1"=="" goto args_done
if /i "%~1"=="--foreground" (
    set "FOREGROUND=1"
) else if /i "%~1"=="-fg" (
    set "FOREGROUND=1"
) else if /i "%~1"=="--full" (
    set "EXTRA_ARGS=%EXTRA_ARGS% --full"
) else (
    set "TARGET_DIR=%~1"
)
shift
goto parse_args
:args_done

if not exist "%APP_DIR%classes\ExcelIncrementalIndexer.class" (
    echo [エラー] コンパイル済みクラスが見つかりません。先に build.bat を実行してください。
    exit /b 1
)

if not exist "%TARGET_DIR%" (
    echo [エラー] 対象フォルダが見つかりません: %TARGET_DIR%
    echo run_indexer.bat 内の TARGET_DIR を変更するか、引数でフォルダを指定してください。
    exit /b 1
)

if not exist "%INDEX_DIR%" mkdir "%INDEX_DIR%"
if not exist "%LOG_DIR%" mkdir "%LOG_DIR%"

REM 日付別ログファイル名を作成（ロケール非依存の yyyyMMdd 形式）
set "TODAY="
for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyyMMdd" 2^>nul') do set "TODAY=%%i"
if "%TODAY%"=="" (
    for /f "tokens=1-3 delims=/- " %%a in ("%DATE%") do set "TODAY=%%a%%b%%c"
)
set "LOG_FILE=%LOG_DIR%\indexer_%TODAY%.log"
set "CLASSPATH=%APP_DIR%classes;%APP_DIR%lib\*"

if "%FOREGROUND%"=="1" (
    echo [情報] フォアグラウンドでインデックス更新を実行します...
    echo [情報] 対象フォルダ: %TARGET_DIR%
    java %JAVA_OPTS% -cp "%CLASSPATH%" ExcelIncrementalIndexer --target "%TARGET_DIR%" --index "%INDEX_DIR%" --threads %THREADS% --sleep %SLEEP_MS% %EXTRA_ARGS%
    exit /b %ERRORLEVEL%
)

REM バックグラウンド低優先度 (/low /b) で javaw を起動
start "" /low /b javaw %JAVA_OPTS% -cp "%CLASSPATH%" ExcelIncrementalIndexer --target "%TARGET_DIR%" --index "%INDEX_DIR%" --threads %THREADS% --sleep %SLEEP_MS% --log "%LOG_FILE%" %EXTRA_ARGS%

echo [情報] バックグラウンド（低優先度）でインデックス更新を開始しました。
echo [情報] 対象フォルダ: %TARGET_DIR%
echo [情報] ログ出力先  : %LOG_FILE%
endlocal
exit /b 0
