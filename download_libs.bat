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
REM  依存JAR 一括ダウンロードスクリプト（オンライン事前準備用）
REM  取得した lib フォルダごとオフライン現場環境へコピーして使用してください。
REM ============================================================================

set "LIB_DIR=%~dp0lib"
if not exist "%LIB_DIR%" mkdir "%LIB_DIR%"

echo [情報] Maven Central から JDK 8 対応の依存JARをダウンロードします...
echo [情報] 保存先: %LIB_DIR%
echo.

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;" ^
  "$base = 'https://repo1.maven.org/maven2';" ^
  "$libs = @(" ^
  "  'org/dhatim/fastexcel-reader/0.16.6/fastexcel-reader-0.16.6.jar'," ^
  "  'org/apache/poi/poi/5.2.5/poi-5.2.5.jar'," ^
  "  'org/apache/lucene/lucene-core/8.11.4/lucene-core-8.11.4.jar'," ^
  "  'org/apache/lucene/lucene-analyzers-common/8.11.4/lucene-analyzers-common-8.11.4.jar'," ^
  "  'com/fasterxml/aalto-xml/1.3.2/aalto-xml-1.3.2.jar'," ^
  "  'org/codehaus/woodstox/stax2-api/4.2.1/stax2-api-4.2.1.jar'," ^
  "  'org/apache/commons/commons-compress/1.25.0/commons-compress-1.25.0.jar'," ^
  "  'commons-io/commons-io/2.15.0/commons-io-2.15.0.jar'," ^
  "  'commons-codec/commons-codec/1.16.0/commons-codec-1.16.0.jar'," ^
  "  'org/apache/commons/commons-collections4/4.4/commons-collections4-4.4.jar'," ^
  "  'org/apache/commons/commons-math3/3.6.1/commons-math3-3.6.1.jar'," ^
  "  'com/zaxxer/SparseBitSet/1.3/SparseBitSet-1.3.jar'," ^
  "  'org/apache/logging/log4j/log4j-api/2.21.1/log4j-api-2.21.1.jar'" ^
  ");" ^
  "foreach ($rel in $libs) {" ^
  "  $file = Split-Path $rel -Leaf;" ^
  "  $dest = Join-Path '%LIB_DIR%' $file;" ^
  "  if (Test-Path $dest) {" ^
  "    Write-Host ('[スキップ] 既存: ' + $file);" ^
  "  } else {" ^
  "    $url = $base + '/' + $rel;" ^
  "    Write-Host ('[取得中] ' + $file);" ^
  "    Invoke-WebRequest -Uri $url -OutFile $dest -UseBasicParsing;" ^
  "  }" ^
  "}"

if errorlevel 1 (
    echo.
    echo [エラー] ダウンロードに失敗したファイルがあります。ネットワーク接続またはプロキシ設定を確認してください。
    pause
    exit /b 1
)

echo.
echo [完了] すべての依存JARを lib フォルダに配置しました。
endlocal
exit /b 0
