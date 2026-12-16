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
REM  Excel検索ツール コンパイルスクリプト (JDK 8 対応)
REM ============================================================================

set "APP_DIR=%~dp0"
set "SRC_DIR=%APP_DIR%src"
set "LIB_DIR=%APP_DIR%lib"
set "OUT_DIR=%APP_DIR%classes"

REM javac の存在確認
where javac >nul 2>&1
if errorlevel 1 (
    echo [エラー] javac コマンドが見つかりません。
    echo JDK 8 をインストールし、PATH または JAVA_HOME を設定してください。
    pause
    exit /b 1
)

REM 必須JARの存在確認
if not exist "%LIB_DIR%\*.jar" (
    echo [エラー] lib フォルダに JAR ファイルが配置されていません。
    echo lib\DEPENDENCIES.txt を参照するか、オンライン環境で download_libs.bat を実行してください。
    pause
    exit /b 1
)

echo [情報] JDK バージョン確認:
javac -version

if not exist "%OUT_DIR%" (
    mkdir "%OUT_DIR%"
)

echo [情報] Javaソースをコンパイルしています...
set "SRC_FILES="
for %%f in ("%SRC_DIR%\*.java") do (
    set "SRC_FILES=!SRC_FILES! "%%~f""
)
if "!SRC_FILES!"=="" (
    echo [エラー] src フォルダに .java ファイルが見つかりません。
    pause
    exit /b 1
)

javac -J-Dfile.encoding=UTF-8 -encoding UTF-8 -source 1.8 -target 1.8 -cp "%LIB_DIR%\*" -d "%OUT_DIR%" !SRC_FILES!
if errorlevel 1 (
    echo.
    echo [エラー] コンパイルに失敗しました。依存JARの不足またはJDKバージョンを確認してください。
    pause
    exit /b 1
)

echo.
echo [完了] コンパイルが正常に終了しました。出力先: %OUT_DIR%
endlocal
exit /b 0
