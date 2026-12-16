@echo off
if "%_SEARCH4EXCEL_UTF8%"=="1" goto :utf8_main
chcp 65001 >nul
setlocal
set "_SEARCH4EXCEL_UTF8=1"
cmd /c ""%~f0" %*"
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%

:utf8_main
setlocal enabledelayedexpansion

REM ============================================================================
REM  Excel 差分インデックス バックグラウンド更新スクリプト
REM  - 対象フォルダ（複数可）・除外フォルダ・除外ファイルは search4excel.conf で設定
REM  - Windows 低優先度 (/low) + javaw で画面を出さず静かに実行
REM
REM  使用方法:
REM    run_indexer.bat                            (search4excel.conf の設定でバックグラウンド更新)
REM    run_indexer.bat --foreground               (フォアグラウンド実行・進捗表示)
REM    run_indexer.bat --full                     (差分無視・全再構築)
REM    run_indexer.bat "D:\Docs1" --foreground    (特定フォルダのみ一時更新・他フォルダは保持)
REM    run_indexer.bat --threads 4 --foreground   (オプション指定をそのまま引き渡し)
REM ============================================================================

set "APP_DIR=%~dp0"
set "CONFIG_FILE=%APP_DIR%search4excel.conf"
set "LOG_DIR=%APP_DIR%logs"
set "JAVA_OPTS=-Xms64m -Xmx512m -Dfile.encoding=UTF-8"

set "FOREGROUND=0"
set "EXTRA_ARGS="

REM 引数解析（オプションはそのまま透過し、ハイフンで始まらない位置引数のみ --target 扱い）
:parse_args
if "%~1"=="" goto args_done
set "ARG=%~1"
if /i "%ARG%"=="--foreground" (
    set "FOREGROUND=1"
) else if /i "%ARG%"=="-fg" (
    set "FOREGROUND=1"
) else if /i "%ARG%"=="--full" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --full"
) else if /i "%ARG%"=="--config" (
    set "CONFIG_FILE=%~2"
    shift
) else if /i "%ARG%"=="-c" (
    set "CONFIG_FILE=%~2"
    shift
) else if /i "%ARG%"=="--target" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --target "%~2""
    shift
) else if /i "%ARG%"=="-t" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --target "%~2""
    shift
) else if /i "%ARG%"=="--index" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --index "%~2""
    shift
) else if /i "%ARG%"=="-i" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --index "%~2""
    shift
) else if /i "%ARG%"=="--threads" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --threads %~2"
    shift
) else if /i "%ARG%"=="--sleep" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --sleep %~2"
    shift
) else if /i "%ARG%"=="--exclude-dir" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --exclude-dir "%~2""
    shift
) else if /i "%ARG%"=="-xd" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --exclude-dir "%~2""
    shift
) else if /i "%ARG%"=="--exclude-file" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --exclude-file "%~2""
    shift
) else if /i "%ARG%"=="-xf" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --exclude-file "%~2""
    shift
) else if /i "%ARG%"=="--log" (
    set "EXTRA_ARGS=!EXTRA_ARGS! --log "%~2""
    shift
) else if "!ARG:~0,1!"=="-" (
    set "EXTRA_ARGS=!EXTRA_ARGS! !ARG!"
) else (
    set "EXTRA_ARGS=!EXTRA_ARGS! --target "%~1""
)
shift
goto parse_args
:args_done

if not exist "%APP_DIR%classes\ExcelIncrementalIndexer.class" (
    echo [エラー] コンパイル済みクラスが見つかりません。先に build.bat を実行してください。
    exit /b 1
)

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
    echo [情報] 設定ファイル: %CONFIG_FILE%
    java %JAVA_OPTS% -cp "%CLASSPATH%" ExcelIncrementalIndexer --config "%CONFIG_FILE%" !EXTRA_ARGS!
    exit /b !ERRORLEVEL!
)

REM バックグラウンド低優先度 (/low /b) で javaw を起動
start "" /low /b javaw %JAVA_OPTS% -cp "%CLASSPATH%" ExcelIncrementalIndexer --config "%CONFIG_FILE%" --log "%LOG_FILE%" !EXTRA_ARGS!

echo [情報] バックグラウンド（低優先度）でインデックス更新を開始しました。
echo [情報] 設定ファイル: %CONFIG_FILE%
echo [情報] ログ出力先  : %LOG_FILE%
endlocal
exit /b 0
