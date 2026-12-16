# Excel 高速全文検索ツール（JDK 8 / 日本語設計書対応）

数千件規模の `.xlsx` / `.xlsm` / `.xls` ファイルをバックグラウンドで低負荷差分インデックス化し、
セル本文だけでなく **吹き出し・オートシェイプ・グループ化図形・セルコメント** まで含めて
ミリ秒単位で高速検索できるスタンドアロンツールです。

## 主な特徴

- **JDK 8 ネイティブ互換・グリーン配置**: フォルダをコピーするだけでオフライン現場環境で動作します。
- **日本語 NFKC 正規化 + N-Gram 部分一致**: 半角カタカナ（例: `ﾃｽﾄ` / `ﾃﾞｽﾄ`）と全角カタカナ（`テスト` / `デスト`）、全角・半角英数字、大文字・小文字を透過的に一致させます。
- **図形・吹き出し・コメント完全抽出**:
  - `.xlsx` / `.xlsm`: `FastExcel`（セル）+ JDK標準 `ZipFile` / `StAX`（`drawing*.xml` 内の `<xdr:sp>` / `<xdr:grpSp>`、`comments*.xml`）を組み合わせ、`workbook.xml` および `.rels` から実際の日本語シート名を復元します。
  - `.xls`: Apache POI `HSSFEventFactory` イベント駆動により DOM を生成せず省メモリ抽出し、`TextObjectRecord` (`0x01B6`) から吹き出し・図形・コメント内テキストも漏れなく取得します。
- **差分更新と低負荷バックグラウンド実行**:
  - `index_data/manifest.dat` に「絶対パス・更新日時・ファイルサイズ」を記録し、変更・新規・削除ファイルのみを差分反映します。
  - Windows 低優先度（`/low`）+ 固定2スレッド（`Thread.MIN_PRIORITY`）+ ファイル毎スリープにより、通常業務の Excel 操作を妨げません。

## フォルダ構成

```text
search4excel/
├── lib/                                   # 依存JAR配置フォルダ（DEPENDENCIES.txt 参照）
├── src/
│   ├── JapaneseExcelAnalyzer.java         # NFKC正規化 + N-Gram 日本語アナライザー
│   ├── XlsxShapeExtractor.java            # .xlsx 図形・吹き出し・コメント抽出＆シート名解決
│   ├── ExcelIncrementalIndexer.java       # 差分インデックス構築エンジン（.xlsx / .xls両対応）
│   └── ExcelFastSearcher.java             # 高速検索クライアント（対話・CLI・CSV出力対応）
├── index_data/                            # Luceneインデックスおよび manifest.dat 保存先
├── build.bat                              # JDK 8 コンパイルスクリプト
├── run_indexer.bat                        # バックグラウンド低優先度 差分更新スクリプト
├── run_search.bat                         # 検索クライアント起動スクリプト
└── download_libs.bat                      # 事前準備用 依存JAR一括取得スクリプト
```

## セットアップ手順

### 1. 依存JARの準備
オンライン環境で `download_libs.bat` を実行すると、`lib\` フォルダに必要な JAR が一括配置されます。
（手動取得する場合は `lib\DEPENDENCIES.txt` の URL 一覧を参照してください。）

### 2. コンパイル（JDK 8）
```bat
build.bat
```
`classes\` フォルダにクラスファイルが生成されます。

### 3. インデックス構築・定期差分更新
`run_indexer.bat` 先頭の `TARGET_DIR` を対象フォルダへ書き換えるか、引数で指定して実行します。

```bat
REM バックグラウンド（低優先度 / 画面なし）で差分更新
run_indexer.bat "D:\DesignDocs"

REM 初回進捗をコンソールで確認しながら実行する場合
run_indexer.bat "D:\DesignDocs" --foreground

REM インデックスを強制的に全再構築する場合
run_indexer.bat "D:\DesignDocs" --full
```

Windows タスクスケジューラに `run_indexer.bat` を登録（例: 30分〜1時間おき）しておけば、
業務中のファイル更新を自動でバックグラウンド反映できます。多重起動時は Lucene ロックにより安全にスキップされます。

### 4. 高速検索の実行

**対話モード:**
```bat
run_search.bat
```
起動後にキーワードを入力します（例: `ﾃｽﾄ`、`請求書 エラー`、`":type shape"`、`:export`）。

**コマンドライン単発検索 + CSV出力:**
```bat
run_search.bat -q "ﾃｽﾄ 仕様" -n 200 -o result.csv
```
出力される CSV は UTF-8（BOM付き）のため、Microsoft Excel で直接開いても日本語が文字化けしません。
