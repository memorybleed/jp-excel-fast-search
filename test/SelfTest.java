import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Arrays;
import java.util.Calendar;
import java.util.Collections;
import java.util.GregorianCalendar;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

import org.apache.poi.hssf.usermodel.HSSFCell;
import org.apache.poi.hssf.usermodel.HSSFCellStyle;
import org.apache.poi.hssf.usermodel.HSSFClientAnchor;
import org.apache.poi.hssf.usermodel.HSSFComment;
import org.apache.poi.hssf.usermodel.HSSFFormulaEvaluator;
import org.apache.poi.hssf.usermodel.HSSFPatriarch;
import org.apache.poi.hssf.usermodel.HSSFRichTextString;
import org.apache.poi.hssf.usermodel.HSSFRow;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.util.CellRangeAddress;

/**
 * 外部テストフレームワーク不要の自動回帰テストスイート（JDK 8 対応）。
 * <p>
 * 合成 .xlsx / .xls ファイルを一時フォルダへ自動生成し、P0/P1および復核指摘11項目を一括検証する。
 * </p>
 */
public class SelfTest {

    private static int passed = 0;
    private static int failed = 0;

    public static void main(String[] args) throws Exception {
        Path tempRoot = Files.createTempDirectory("search4excel_selftest_");
        System.out.println("テスト用一時フォルダ: " + tempRoot.toAbsolutePath());

        try {
            testGeneralNotDateFormat();
            testAppConfigQuotePreservation(tempRoot);
            testNegatedQuotedPhraseParsing();
            testEndToEndIndexingAndSearch(tempRoot);
            testReloadInvalidatesOldSearchResult(tempRoot);
            testPartialScanFailureBlocksFullCreate(tempRoot);
            testSchemaVersionAutoRebuildAndOfflineGuard(tempRoot);
            testConfigModeCleansRemovedRoot(tempRoot);
        } finally {
            deleteRecursively(tempRoot.toFile());
        }

        System.out.println("==================================================");
        System.out.println("回帰テスト完了: 成功=" + passed + " 件, 失敗=" + failed + " 件");
        System.out.println("==================================================");
        if (failed > 0) {
            System.exit(1);
        }
    }

    /**
     * 指摘1: General / General"件" に含まれる "g" が和暦と誤認されないことを単体検証する。
     */
    private static void testGeneralNotDateFormat() {
        assertTrue("numFmtId=0 (General) は日付ではない",
                !XlsxShapeExtractor.isExcelDateFormat(0, "General"), "0/General");
        assertTrue("カスタム General は日付ではない",
                !XlsxShapeExtractor.isExcelDateFormat(164, "General"), "164/General");
        assertTrue("カスタム General\"件\" は日付ではない",
                !XlsxShapeExtractor.isExcelDateFormat(165, "General\"件\""), "165/General\"件\"");
        assertTrue("和暦書式 ggge\"年\"m\"月\"d\"日\" は日付と判定",
                XlsxShapeExtractor.isExcelDateFormat(166, "ggge\"年\"m\"月\"d\"日\""), "166/wareki");
        assertTrue("時刻書式 h:mm は日時と判定",
                XlsxShapeExtractor.isExcelDateFormat(167, "h:mm"), "167/time");
    }

    /**
     * search_query.conf の query.keyword = "収入 保障" の外側引用符が保持されることを検証する。
     */
    private static void testAppConfigQuotePreservation(Path tempRoot) throws IOException {
        Path qConf = tempRoot.resolve("test_query.conf");
        String content = "query.keyword = \"収入 保障\"\n"
                + "query.include.dir = \"C:\\Temp\\Docs\"\n";
        Files.write(qConf, content.getBytes(StandardCharsets.UTF_8));

        AppConfig cfg = AppConfig.loadIfExists(qConf);
        List<String> kws = cfg.getList("query.keyword");
        assertTrue("query.keyword の引用符保持",
                kws.size() == 1 && "\"収入 保障\"".equals(kws.get(0)),
                "実際値=" + kws);
        List<String> dirs = cfg.getList("query.include.dir");
        assertTrue("通常設定値の外側引用符除去とバックスラッシュ保持",
                dirs.size() == 1 && "C:\\Temp\\Docs".equals(dirs.get(0)),
                "実際値=" + dirs);
    }

    /**
     * -"旧 版" が除外フレーズとして正しく解析されることを検証する。
     */
    private static void testNegatedQuotedPhraseParsing() {
        ExcelFastSearcher.ParsedKeywords parsed =
                ExcelFastSearcher.parseKeywords("収入保障 -\"旧 版\" \"完全 一致\" -廃止");
        assertTrue("肯定語2件", parsed.positive.size() == 2, "positive=" + parsed.positive);
        assertTrue("肯定語に完全一致フレーズを含む",
                parsed.positive.contains("収入保障") && parsed.positive.contains("完全 一致"),
                "positive=" + parsed.positive);
        assertTrue("除外語2件（-\"旧 版\" と -廃止）",
                parsed.negative.size() == 2
                        && parsed.negative.contains("旧 版")
                        && parsed.negative.contains("廃止"),
                "negative=" + parsed.negative);
    }

    /**
     * .xlsx / .xls のインデックス構築・数値General・日付相互一致・時刻HH:mm・
     * 配列数式・附属XML部分失敗・DocValues FILE単位AND・CSV採番を一括検証する。
     */
    private static void testEndToEndIndexingAndSearch(Path tempRoot) throws Exception {
        Path dirA = tempRoot.resolve("dirA");
        Path dirB = tempRoot.resolve("dirB");
        Path dirExclude = dirA.resolve("bk");
        Path indexDir = tempRoot.resolve("index_data");
        Path exportDir = tempRoot.resolve("exports");
        Files.createDirectories(dirA);
        Files.createDirectories(dirB);
        Files.createDirectories(dirExclude);
        Files.createDirectories(exportDir);

        Path sampleXlsx = dirA.resolve("設計書_テスト対象.xlsx");
        createRichSampleXlsx(sampleXlsx);

        Path sampleXls = dirB.resolve("旧形式_予算表.xls");
        createRichSampleXls(sampleXls);

        Path excludedXlsx = dirExclude.resolve("除外されるべき.xlsx");
        createSimpleXlsx(excludedXlsx, "除外専用キーワード");

        Path brokenSheetXlsx = dirA.resolve("破損シート.xlsx");
        createTruncatedSheetXlsx(brokenSheetXlsx);

        Path brokenAuxXlsx = dirA.resolve("附属破損ブック.xlsx");
        createBrokenAuxChartXlsx(brokenAuxXlsx);

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            ExcelIncrementalIndexer indexer1 = new ExcelIncrementalIndexer(
                    Arrays.asList(dirA, dirB),
                    Collections.singletonList("bk"),
                    Collections.<String>emptyList(),
                    indexDir,
                    2,
                    0L,
                    true,
                    false,
                    logger);
            ExcelIncrementalIndexer.RunSummary s1 = indexer1.run();

            assertTrue("コアXML破損は完全失敗1件", s1.errorFiles == 1, "errorFiles=" + s1.errorFiles);
            assertTrue("附属XML破損は部分失敗1件", s1.partialErrorFiles == 1,
                    "partialErrorFiles=" + s1.partialErrorFiles);
            assertTrue("正常2ファイルが成功", s1.successFiles == 2, "successFiles=" + s1.successFiles);

            String manifestText = new String(
                    Files.readAllBytes(indexDir.resolve(ExcelIncrementalIndexer.MANIFEST_FILE_NAME)),
                    StandardCharsets.UTF_8);
            assertTrue("manifest.dat に schema_version=2 が記録される",
                    manifestText.contains("# schema_version=" + ExcelIncrementalIndexer.INDEX_SCHEMA_VERSION),
                    "manifest=" + manifestText);
            assertTrue("破損シートは manifest.dat へ登録されない",
                    !manifestText.contains("破損シート.xlsx"),
                    "manifest=" + manifestText);
            assertTrue("部分失敗ファイルは再試行のため manifest.dat へ完了登録されない",
                    !manifestText.contains("附属破損ブック.xlsx"),
                    "manifest=" + manifestText);

            // 単一フォルダ一時指定（partialTargetOverride=true）で他フォルダが削除されないこと
            ExcelIncrementalIndexer indexerPartial = new ExcelIncrementalIndexer(
                    Collections.singletonList(dirA),
                    Collections.singletonList("bk"),
                    Collections.<String>emptyList(),
                    indexDir,
                    2,
                    0L,
                    false,
                    true,
                    logger);
            ExcelIncrementalIndexer.RunSummary sPartial = indexerPartial.run();
            assertTrue("単一フォルダ一時指定時に他フォルダが削除されない", sPartial.deletedFiles == 0,
                    "deleted=" + sPartial.deletedFiles);
        } finally {
            logger.close();
        }

        ExcelFastSearcher searcher = new ExcelFastSearcher(
                indexDir, 20000, 200, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                exportDir, "search_result", ExcelFastSearcher.ExportKeywordMode.FIRST);
        try {
            searcher.open();

            // 除外フォルダ
            assertHitCount("除外フォルダ(bk)のファイルは検索されない", searcher, "除外専用キーワード", 0);

            // 指摘9: 附属XML破損時でもセル本文とファイル名はインデックス保持される
            assertHitCount("附属XML破損ブックのセル本文は検索ヒット", searcher, "附属破損セル保持確認", 1);
            assertHitCount("附属XML破損ブックのファイル名は検索ヒット", searcher, "附属破損ブック", 1);

            // 指摘1: General / General"件" の数値が日付化されずにそのまま検索ヒットする
            assertHitCount(".xlsx General 数値 45000 が日付にならずヒット", searcher, "45000", 2);
            assertHitCount(".xlsx General\"件\" 数値 45001 が日付にならずヒット", searcher, "45001", 1);
            assertHitCount(".xls デフォルト数値 42 が日付にならずヒット", searcher, "数値ラベル42 42", 1);
            assertHitCount(".xls デフォルト数値 1234.5 が日付にならずヒット", searcher, "1234.5", 1);

            // セル内改行・全角スペース・列座標
            ExcelFastSearcher.SearchResult rNewline = searcher.search("収入保障");
            assertTrue("セル内改行(収入\\n保障)が収入保障でヒット", rNewline.getFetchedCount() >= 1,
                    "hits=" + rNewline.getFetchedCount());
            if (rNewline.getFetchedCount() >= 1) {
                ExcelFastSearcher.SearchHit h = searcher.getHit(rNewline, 0);
                assertTrue("方式3-A列座標がB2として特定される", "B2".equals(h.location),
                        "location=" + h.location);
            }
            assertHitCount("全角スペース(項　目名)が項目名でヒット", searcher, "項目名", 1);
            assertHitCount("隣セル境界を跨いだ誤マッチ(中部長)は発生しない", searcher, "中部長", 0);

            // 波ダッシュ・半角濁音
            assertHitCount("波ダッシュ(〜)と全角チルダ(～)の相互一致", searcher, "10～20", 1);
            assertHitCount("半角濁音(ﾃﾞｽﾄ)が全角デストに一致", searcher, "ﾃﾞｽﾄ", 1);

            // 指摘5: 日付相互一致（2025/04/01 ⇔ 2025/4/1 ⇔ 2025年4月1日）
            ExcelFastSearcher.SearchResult rDate1 = searcher.search("2025/04/01");
            assertTrue("日付 2025/04/01 が日付セル＋和暦文字列の双方にヒット", rDate1.getFetchedCount() == 2,
                    "hits=" + rDate1.getFetchedCount());
            ExcelFastSearcher.SearchResult rDate2 = searcher.search("2025/4/1");
            assertTrue("日付 2025/4/1 が相互ヒット", rDate2.getFetchedCount() == 2,
                    "hits=" + rDate2.getFetchedCount());
            ExcelFastSearcher.SearchResult rDate3 = searcher.search("2025年4月1日");
            assertTrue("日付 2025年4月1日 が相互ヒット", rDate3.getFetchedCount() == 2,
                    "hits=" + rDate3.getFetchedCount());
            if (rDate3.getFetchedCount() >= 1) {
                ExcelFastSearcher.SearchHit hDate = searcher.getHit(rDate3, 0);
                assertTrue("2025年4月1日検索でも日付セルの列座標A3を解決", "A3".equals(hDate.location),
                        "location=" + hDate.location);
            }

            // 指摘6: 1未満の時刻値（.xlsx 0.375 -> 09:00, .xls 0.5625 -> 13:30）
            assertHitCount(".xlsx時刻(0.375 -> 09:00)がヒット", searcher, "09:00", 1);
            assertHitCount(".xls時刻(0.5625 -> 13:30)がヒット", searcher, "13:30", 1);

            // グラフ・SmartArt・ファイル名
            assertHitCount(".xlsxグラフタイトルが検索ヒット", searcher, "売上推移グラフ", 1);
            assertHitCount(".xlsx SmartArtが検索ヒット", searcher, "スマートアート手順", 1);
            assertHitCount("ファイル名自体が検索ヒット", searcher, "設計書_テスト対象", 1);

            // 指摘7: .xls 文字列結果数式（通常数式 =A1&B1 および 配列数式 ArrayRecord経由 =A1&"配列"）
            assertHitCount(".xls通常文字列数式(=A1&B1)がヒット", searcher, "東京支店", 1);
            assertHitCount(".xls配列文字列数式(ArrayRecord経由)がヒット", searcher, "東京配列", 1);
            assertHitCount(".xls日付(2026/01/15)が2026年1月15日で相互ヒット", searcher, "2026年1月15日", 1);

            // -"旧 版" 除外フレーズ
            assertHitCount("-\"旧 版\" による除外検索", searcher, "共通ワード -\"旧 版\"", 1);

            // CSV 自動命名 + 重複 _1 採番
            Path csv1 = searcher.resolveExportPath(null, Collections.singletonList("収入保障"));
            searcher.exportCsv(rNewline, csv1);
            assertTrue("1回目CSV名に_収入保障が付く",
                    csv1.getFileName().toString().equals("search_result_収入保障.csv"),
                    "csv1=" + csv1.getFileName());
            Path csv2 = searcher.resolveExportPath(null, Collections.singletonList("収入保障"));
            searcher.exportCsv(rNewline, csv2);
            assertTrue("2回目重複時に_1が付く",
                    csv2.getFileName().toString().equals("search_result_収入保障_1.csv"),
                    "csv2=" + csv2.getFileName());
        } finally {
            searcher.close();
        }

        // .xls コメント種別（TYPE_COMMENT）検証
        ExcelFastSearcher commentSearcher = new ExcelFastSearcher(
                indexDir, 20000, 200, 160, "COMMENT", ExcelFastSearcher.SearchScope.ROW,
                false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                exportDir, "search_result", ExcelFastSearcher.ExportKeywordMode.FIRST);
        try {
            commentSearcher.open();
            assertHitCount(".xlsセルコメントがCOMMENTフィルタでヒット", commentSearcher, "旧形式セル注釈", 1);
        } finally {
            commentSearcher.close();
        }

        // 指摘10: DocValues (dv_file_path) による FILE単位AND 検証
        ExcelFastSearcher fileScopeSearcher = new ExcelFastSearcher(
                indexDir, 20000, 200, 160, "ALL", ExcelFastSearcher.SearchScope.FILE,
                false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                exportDir, "search_result", ExcelFastSearcher.ExportKeywordMode.ALL);
        try {
            fileScopeSearcher.open();
            ExcelFastSearcher.SearchResult rFileAnd = fileScopeSearcher.search("収入保障 売上推移グラフ");
            assertTrue("DocValues FILE単位ANDで別行・別オブジェクト間の2語がヒット",
                    rFileAnd.getFetchedCount() >= 2,
                    "hits=" + rFileAnd.getFetchedCount());
            ExcelFastSearcher.SearchResult rFileNeg = fileScopeSearcher.search("収入保障 -売上推移グラフ");
            assertTrue("DocValues FILE単位ANDの除外語(-売上推移グラフ)でファイル除外",
                    rFileNeg.getFetchedCount() == 0,
                    "hits=" + rFileNeg.getFetchedCount());
        } finally {
            fileScopeSearcher.close();
        }
    }

    /**
     * 指摘2: reloadIfChanged() 後に旧 SearchResult を参照した場合、新 reader の誤った docID を読まず
     * IllegalStateException で安全に拒否されることを検証する。
     */
    private static void testReloadInvalidatesOldSearchResult(Path tempRoot) throws Exception {
        Path docsDir = tempRoot.resolve("reload_docs");
        Path indexDir = tempRoot.resolve("reload_index");
        Files.createDirectories(docsDir);

        createSimpleXlsx(docsDir.resolve("doc1.xlsx"), "リロード確認ワード");

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();

            ExcelFastSearcher searcher = new ExcelFastSearcher(
                    indexDir, 100, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                    false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                    tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
            try {
                searcher.open();
                ExcelFastSearcher.SearchResult staleResult = searcher.search("リロード確認ワード");
                assertTrue("初回検索で1件ヒット（未展開状態）", staleResult.getFetchedCount() == 1,
                        "count=" + staleResult.getFetchedCount());

                // インデックスを更新して新しい reader へ切り替え
                createSimpleXlsx(docsDir.resolve("doc2.xlsx"), "追加ドキュメント");
                new ExcelIncrementalIndexer(
                        Collections.singletonList(docsDir),
                        Collections.<String>emptyList(),
                        Collections.<String>emptyList(),
                        indexDir, 1, 0L, false, false, logger).run();

                boolean reloaded = searcher.reloadIfChanged();
                assertTrue("reloadIfChanged() が更新を検知", reloaded, "reloaded=" + reloaded);

                boolean threw = false;
                try {
                    searcher.getHit(staleResult, 0);
                } catch (IllegalStateException expected) {
                    threw = true;
                }
                assertTrue("reload後の旧SearchResult参照でIllegalStateException送出", threw, "threw=" + threw);
            } finally {
                searcher.close();
            }
        } finally {
            logger.close();
        }
    }

    /**
     * 指摘3: --full 指定時でも一部サブフォルダの読取失敗（scannedCleanly=false）があれば
     * OpenMode.CREATE を実行せず既存インデックスを保持することを検証する。
     */
    private static void testPartialScanFailureBlocksFullCreate(Path tempRoot) throws Exception {
        Path docsDir = tempRoot.resolve("partial_fail_docs");
        Path indexDir = tempRoot.resolve("partial_fail_index");
        Files.createDirectories(docsDir);
        createSimpleXlsx(docsDir.resolve("keep.xlsx"), "保護されるべき既存データ");

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();

            // 1) サブフォルダの listFiles() が null（読取失敗 -> scannedCleanly=false）を返すケースで --full 実行
            Path subDir = docsDir.resolve("unreadable_sub");
            Files.createDirectories(subDir);
            ExcelIncrementalIndexer simulatedSubFail = new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger) {
                @Override
                protected File[] listDirectoryChildren(File dir) {
                    if ("unreadable_sub".equals(dir.getName())) {
                        return null;
                    }
                    return super.listDirectoryChildren(dir);
                }
            };
            ExcelIncrementalIndexer.RunSummary simSum = simulatedSubFail.run();
            assertTrue("--full + サブフォルダ読取失敗(scannedCleanly=false)時は OpenMode.CREATE を実行しない",
                    !simSum.usedCreateMode, "usedCreateMode=" + simSum.usedCreateMode);

            // 2) 未到達ルート混在ケースでも --full で OpenMode.CREATE を実行しない
            Path missingDir = tempRoot.resolve("missing_sub_root");
            ExcelIncrementalIndexer fullWithMissing = new ExcelIncrementalIndexer(
                    Arrays.asList(docsDir, missingDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger);
            ExcelIncrementalIndexer.RunSummary sum = fullWithMissing.run();
            assertTrue("--full + 未到達ルート混在時は OpenMode.CREATE を実行しない",
                    !sum.usedCreateMode, "usedCreateMode=" + sum.usedCreateMode);

            // 既存データが消失していないことを確認
            ExcelFastSearcher searcher = new ExcelFastSearcher(
                    indexDir, 100, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                    false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                    tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
            try {
                searcher.open();
                assertHitCount("既存インデックスが保護されている", searcher, "保護されるべき既存データ", 1);
            } finally {
                searcher.close();
            }
        } finally {
            logger.close();
        }
    }

    /**
     * 指摘4: 旧スキーマ(v1) manifest.dat 検知時に自動で全量再構築が発動すること、
     * および対象フォルダ未到達時はスキーマ不一致でも既存インデックスを消去しないことを検証する。
     */
    private static void testSchemaVersionAutoRebuildAndOfflineGuard(Path tempRoot) throws Exception {
        Path docsDir = tempRoot.resolve("schema_docs");
        Path indexDir = tempRoot.resolve("schema_index");
        Files.createDirectories(docsDir);
        Path docFile = docsDir.resolve("schema_test.xlsx");
        createSimpleXlsx(docFile, "スキーマ更新確認テキスト");

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            // 初回インデックス構築
            new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();

            // manifest.dat を旧スキーマ（schema_version ヘッダなし = v1）へ書き換え
            Path manifestPath = indexDir.resolve(ExcelIncrementalIndexer.MANIFEST_FILE_NAME);
            String legacyManifest = "# path\tlastModified\tfileSize\n"
                    + docFile.toAbsolutePath().normalize().toString() + "\t"
                    + docFile.toFile().lastModified() + "\t" + docFile.toFile().length() + "\n";
            Files.write(manifestPath, legacyManifest.getBytes(StandardCharsets.UTF_8));

            // 1) 未到達フォルダがある状態で実行 → 全量再構築を中止し既存インデックスを保護
            Path offlineDir = tempRoot.resolve("schema_offline_dir");
            ExcelIncrementalIndexer offlineRun = new ExcelIncrementalIndexer(
                    Arrays.asList(docsDir, offlineDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, false, false, logger);
            ExcelIncrementalIndexer.RunSummary offlineSum = offlineRun.run();
            assertTrue("スキーマ不一致＋未到達時は OpenMode.CREATE で消去しない",
                    offlineSum.schemaRebuildTriggered && !offlineSum.usedCreateMode,
                    "triggered=" + offlineSum.schemaRebuildTriggered + ", create=" + offlineSum.usedCreateMode);

            // 2) 全フォルダ到達可能状態で実行 → 自動全量再構築が発動し schema_version=2 へ更新
            ExcelIncrementalIndexer onlineRun = new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, false, false, logger);
            ExcelIncrementalIndexer.RunSummary onlineSum = onlineRun.run();
            assertTrue("スキーマ不一致＋全到達時は自動で全量再構築が発動",
                    onlineSum.schemaRebuildTriggered && onlineSum.usedCreateMode && onlineSum.successFiles == 1,
                    "triggered=" + onlineSum.schemaRebuildTriggered
                            + ", create=" + onlineSum.usedCreateMode
                            + ", success=" + onlineSum.successFiles);
        } finally {
            logger.close();
        }
    }

    /**
     * 指摘8: 設定ファイル実行（partialTargetOverride=false）で設定から外されたルートの
     * 古いインデックスが自動削除されることを検証する。
     */
    private static void testConfigModeCleansRemovedRoot(Path tempRoot) throws Exception {
        Path root1 = tempRoot.resolve("cfg_root1");
        Path root2 = tempRoot.resolve("cfg_root2");
        Path indexDir = tempRoot.resolve("cfg_index");
        Files.createDirectories(root1);
        Files.createDirectories(root2);

        createSimpleXlsx(root1.resolve("stay.xlsx"), "継続ルート文書");
        createSimpleXlsx(root2.resolve("removed.xlsx"), "設定外れルート文書");

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            // 初回: root1 + root2 を設定で構築
            new ExcelIncrementalIndexer(
                    Arrays.asList(root1, root2),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();

            // 2回目: 設定ファイルから root2 を外し root1 のみで実行（partialTargetOverride=false）
            ExcelIncrementalIndexer.RunSummary s2 = new ExcelIncrementalIndexer(
                    Collections.singletonList(root1),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, false, false, logger).run();

            assertTrue("設定から外れたroot2の旧インデックスが自動削除される", s2.deletedFiles == 1,
                    "deletedFiles=" + s2.deletedFiles);

            ExcelFastSearcher searcher = new ExcelFastSearcher(
                    indexDir, 100, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                    false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                    tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
            try {
                searcher.open();
                assertHitCount("継続ルート文書は残存", searcher, "継続ルート文書", 1);
                assertHitCount("設定外れルート文書は削除済み", searcher, "設定外れルート文書", 0);
            } finally {
                searcher.close();
            }
        } finally {
            logger.close();
        }
    }

    private static void assertHitCount(String name, ExcelFastSearcher searcher, String query, int expected)
            throws IOException {
        ExcelFastSearcher.SearchResult res = searcher.search(query);
        assertTrue(name, res.getFetchedCount() == expected,
                "query=[" + query + "] expected=" + expected + ", actual=" + res.getFetchedCount());
    }

    private static void assertTrue(String name, boolean condition, String detail) {
        if (condition) {
            passed++;
            System.out.println("[PASS] " + name);
        } else {
            failed++;
            System.err.println("[FAIL] " + name + " -> " + detail);
        }
    }

    /**
     * セル内改行・全角スペース・波ダッシュ・日付・和暦文字列・時刻・General数値・
     * 吹き出し・グラフ・SmartArtを含む .xlsx を生成する。
     */
    private static void createRichSampleXlsx(Path path) throws IOException {
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(path.toFile()))) {
            writeZipEntry(zos, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                            + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                            + "<sheets><sheet name=\"仕様シート\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                            + "</workbook>");
            writeZipEntry(zos, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                            + "</Relationships>");
            writeZipEntry(zos, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<numFmts count=\"3\">"
                            + "<numFmt numFmtId=\"164\" formatCode=\"General\"/>"
                            + "<numFmt numFmtId=\"165\" formatCode=\"General&quot;件&quot;\"/>"
                            + "<numFmt numFmtId=\"166\" formatCode=\"h:mm\"/>"
                            + "</numFmts>"
                            + "<cellXfs count=\"5\">"
                            + "<xf numFmtId=\"0\"/>"
                            + "<xf numFmtId=\"14\"/>"
                            + "<xf numFmtId=\"164\"/>"
                            + "<xf numFmtId=\"165\"/>"
                            + "<xf numFmtId=\"166\"/>"
                            + "</cellXfs>"
                            + "</styleSheet>");
            writeZipEntry(zos, "xl/sharedStrings.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<si><t>田中</t></si>"
                            + "<si><t>部長</t></si>"
                            + "<si><t>収入\n保障</t></si>"
                            + "<si><t>項\u3000目名</t></si>"
                            + "<si><t>期間10\u301C20日</t></si>"
                            + "<si><t>結合デスト計画</t></si>"
                            + "<si><t>共通ワード 旧 版</t></si>"
                            + "<si><t>共通ワード 最新版</t></si>"
                            + "<si><t>手動記入2025年4月1日</t></si>"
                            + "</sst>");
            writeZipEntry(zos, "xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<sheetData>"
                            + "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>1</v></c></row>"
                            + "<row r=\"2\"><c r=\"B2\" t=\"s\"><v>2</v></c><c r=\"C2\" t=\"s\"><v>3</v></c></row>"
                            + "<row r=\"3\"><c r=\"A3\" s=\"1\"><v>45748</v></c><c r=\"B3\" t=\"s\"><v>4</v></c></row>"
                            + "<row r=\"4\"><c r=\"A4\" t=\"s\"><v>5</v></c><c r=\"B4\" s=\"4\"><v>0.375</v></c></row>"
                            + "<row r=\"5\"><c r=\"A5\" t=\"s\"><v>6</v></c></row>"
                            + "<row r=\"6\"><c r=\"A6\" t=\"s\"><v>7</v></c></row>"
                            + "<row r=\"7\"><c r=\"A7\" s=\"2\"><v>45000</v></c><c r=\"B7\" s=\"3\"><v>45001</v></c></row>"
                            + "<row r=\"8\"><c r=\"A8\" t=\"s\"><v>8</v></c></row>"
                            + "</sheetData>"
                            + "</worksheet>");
            writeZipEntry(zos, "xl/worksheets/_rels/sheet1.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>"
                            + "</Relationships>");
            writeZipEntry(zos, "xl/drawings/drawing1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\""
                            + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
                            + "<xdr:sp><xdr:txBody><a:p><a:r><a:t>吹き出し説明文</a:t></a:r></a:p></xdr:txBody></xdr:sp>"
                            + "</xdr:wsDr>");
            writeZipEntry(zos, "xl/drawings/_rels/drawing1.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"/>"
                            + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData\" Target=\"../diagrams/data1.xml\"/>"
                            + "</Relationships>");
            writeZipEntry(zos, "xl/charts/chart1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\""
                            + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
                            + "<c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>売上推移グラフ</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart>"
                            + "</c:chartSpace>");
            writeZipEntry(zos, "xl/diagrams/data1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<dgm:dataModel xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\""
                            + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
                            + "<dgm:ptLst><dgm:pt><dgm:t><a:p><a:r><a:t>スマートアート手順</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst>"
                            + "</dgm:dataModel>");
        }
    }

    private static void createSimpleXlsx(Path path, String text) throws IOException {
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(path.toFile()))) {
            writeZipEntry(zos, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                            + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                            + "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                            + "</workbook>");
            writeZipEntry(zos, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                            + "</Relationships>");
            writeZipEntry(zos, "xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>" + text + "</t></is></c></row></sheetData>"
                            + "</worksheet>");
        }
    }

    private static void createTruncatedSheetXlsx(Path path) throws IOException {
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(path.toFile()))) {
            writeZipEntry(zos, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                            + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                            + "<sheets><sheet name=\"Broken\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                            + "</workbook>");
            writeZipEntry(zos, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                            + "</Relationships>");
            writeZipEntry(zos, "xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>途中切断");
        }
    }

    /**
     * 指摘9用: 正常なセルと途中切断された附属 chart1.xml を持つ .xlsx を生成する。
     */
    private static void createBrokenAuxChartXlsx(Path path) throws IOException {
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(path.toFile()))) {
            writeZipEntry(zos, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                            + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                            + "<sheets><sheet name=\"正常シート\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                            + "</workbook>");
            writeZipEntry(zos, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                            + "</Relationships>");
            writeZipEntry(zos, "xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>附属破損セル保持確認</t></is></c></row></sheetData>"
                            + "</worksheet>");
            writeZipEntry(zos, "xl/charts/chart1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?><c:chartSpace><c:chart><c:title>破損グラフ");
        }
    }

    /**
     * POI HSSFWorkbook を使い、通常文字列数式・配列文字列数式(ArrayRecord)・
     * General数値(45000/42/1234.5)・日付・時刻(13:30)・セルコメントを含む .xls を生成する。
     */
    private static void createRichSampleXls(Path path) throws IOException {
        try (HSSFWorkbook wb = new HSSFWorkbook()) {
            HSSFSheet sheet = wb.createSheet("予算シート");

            // Row 0: 通常文字列数式 (=A1&B1) および 配列文字列数式 (ArrayRecord経由 =A1&"配列")
            HSSFRow row0 = sheet.createRow(0);
            row0.createCell(0).setCellValue("東京");
            row0.createCell(1).setCellValue("支店");
            HSSFCell formulaCell = row0.createCell(2);
            formulaCell.setCellFormula("A1&B1");
            sheet.setArrayFormula("A1&\"配列\"", CellRangeAddress.valueOf("D1:D1"));
            HSSFFormulaEvaluator.evaluateAllFormulaCells(wb);

            // Row 1: 日付セル (2026/01/15) + セルコメント
            HSSFRow row1 = sheet.createRow(1);
            HSSFCell dateCell = row1.createCell(0);
            Calendar cal = new GregorianCalendar(2026, Calendar.JANUARY, 15);
            dateCell.setCellValue(cal.getTime());
            HSSFCellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.getCreationHelper().createDataFormat().getFormat("yyyy/mm/dd"));
            dateCell.setCellStyle(dateStyle);

            HSSFPatriarch patriarch = sheet.createDrawingPatriarch();
            HSSFComment comment = patriarch.createCellComment(
                    new HSSFClientAnchor(0, 0, 0, 0, (short) 1, 1, (short) 3, 3));
            comment.setString(new HSSFRichTextString("旧形式セル注釈メモ"));
            row1.createCell(1).setCellComment(comment);

            // Row 2: 時刻セル (0.5625 = 13:30)
            HSSFRow row2 = sheet.createRow(2);
            HSSFCell timeCell = row2.createCell(0);
            timeCell.setCellValue(0.5625);
            HSSFCellStyle timeStyle = wb.createCellStyle();
            timeStyle.setDataFormat(wb.getCreationHelper().createDataFormat().getFormat("hh:mm"));
            timeCell.setCellStyle(timeStyle);

            // Row 3: デフォルト書式(General)の数値 (45000 / 42 / 1234.5)
            HSSFRow row3 = sheet.createRow(3);
            row3.createCell(0).setCellValue("数値ラベル42");
            row3.createCell(1).setCellValue(42);
            row3.createCell(2).setCellValue(45000);
            row3.createCell(3).setCellValue(1234.5);

            try (FileOutputStream fos = new FileOutputStream(path.toFile())) {
                wb.write(fos);
            }
        }
    }

    private static void writeZipEntry(ZipOutputStream zos, String name, String xml) throws IOException {
        zos.putNextEntry(new ZipEntry(name));
        zos.write(xml.getBytes(StandardCharsets.UTF_8));
        zos.closeEntry();
    }

    private static void deleteRecursively(File f) {
        if (f == null || !f.exists()) {
            return;
        }
        if (f.isDirectory()) {
            File[] children = f.listFiles();
            if (children != null) {
                for (File c : children) {
                    deleteRecursively(c);
                }
            }
        }
        f.delete();
    }
}
