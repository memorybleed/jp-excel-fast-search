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
            testDateNoFalsePositive(tempRoot);
            testTextDateWithTimeNewlineAndFullwidth(tempRoot);
            testReloadInvalidatesOldSearchResult(tempRoot);
            testPartialScanFailureBlocksFullCreate(tempRoot);
            testSchemaVersionAutoRebuildAndOfflineGuard(tempRoot);
            testSchemaVersionPreservedOnPartialUpdate(tempRoot);
            testPartialFailureRetryAndDeletionCleanup(tempRoot);
            testConfigModeCleansRemovedRoot(tempRoot);
            testXlsPhoneticLengthMismatch(tempRoot);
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
        assertTrue("累計時間書式 [h]:mm は ELAPSED_HM と判定",
                XlsxShapeExtractor.classifyExcelFormat(168, "[h]:mm") == XlsxShapeExtractor.NumberFormatKind.ELAPSED_HM,
                "168/[h]:mm");
        assertTrue("累計時間書式 [h]:mm:ss は ELAPSED_HMS と判定",
                XlsxShapeExtractor.classifyExcelFormat(169, "[h]:mm:ss") == XlsxShapeExtractor.NumberFormatKind.ELAPSED_HMS,
                "169/[h]:mm:ss");
        assertTrue("内蔵書式 46 は ELAPSED_HMS と判定",
                XlsxShapeExtractor.classifyExcelFormat(46, null) == XlsxShapeExtractor.NumberFormatKind.ELAPSED_HMS,
                "46/[h]:mm:ss");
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
            assertTrue("manifest.dat に schema_version=" + ExcelIncrementalIndexer.INDEX_SCHEMA_VERSION + " が記録される",
                    manifestText.contains("# schema_version=" + ExcelIncrementalIndexer.INDEX_SCHEMA_VERSION),
                    "manifest=" + manifestText);
            assertTrue("破損シートは manifest.dat へ登録されない",
                    !manifestText.contains("破損シート.xlsx"),
                    "manifest=" + manifestText);
            assertTrue("部分失敗ファイルは再試行・削除検知用に -1,-1 で manifest.dat へ登録される",
                    manifestText.contains("附属破損ブック.xlsx\t-1\t-1"),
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

            // 指摘6 & オプション: 1未満の時刻値と累計時間 [h]:mm / [h]:mm:ss（重複しない別時刻で検証）
            assertHitCount(".xlsx時刻(0.375 -> 09:00)がヒット", searcher, "09:00", 1);
            assertHitCount(".xls時刻(0.5625 -> 13:30)がヒット", searcher, "13:30", 1);
            assertHitCount(".xlsx累計時間([h]:mm 1.0625 -> 25:30)がヒット", searcher, "25:30", 1);
            assertHitCount(".xls累計時間([h]:mm:ss -> 27:45:15)がヒット", searcher, "27:45:15", 1);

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
     * 追加指摘1: 2025/4/1 検索時に 2025/04/10 や 2025/04/19 へ誤ヒットしないこと、
     * および除外語 -2025/4/1 でも 4/10・4/19 が誤除外されないことを検証する。
     */
    private static void testDateNoFalsePositive(Path tempRoot) throws Exception {
        Path docsDir = tempRoot.resolve("date_precision_docs");
        Path indexDir = tempRoot.resolve("date_precision_index");
        Files.createDirectories(docsDir);

        Path dateFile = docsDir.resolve("dates.xlsx");
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(dateFile.toFile()))) {
            writeZipEntry(zos, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                            + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                            + "<sheets><sheet name=\"日程\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                            + "</workbook>");
            writeZipEntry(zos, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                            + "</Relationships>");
            writeZipEntry(zos, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<cellXfs count=\"2\"><xf numFmtId=\"0\"/><xf numFmtId=\"14\"/></cellXfs>"
                            + "</styleSheet>");
            // 45748=2025/04/01, 45749=2025/04/02, 45757=2025/04/10, 45766=2025/04/19
            writeZipEntry(zos, "xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                            + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                            + "<sheetData>"
                            + "<row r=\"1\"><c r=\"A1\" s=\"1\"><v>45748</v></c><c r=\"B1\" t=\"inlineStr\"><is><t>日程行</t></is></c></row>"
                            + "<row r=\"2\"><c r=\"A2\" s=\"1\"><v>45749</v></c><c r=\"B2\" t=\"inlineStr\"><is><t>日程行</t></is></c></row>"
                            + "<row r=\"3\"><c r=\"A3\" s=\"1\"><v>45757</v></c><c r=\"B3\" t=\"inlineStr\"><is><t>日程行</t></is></c></row>"
                            + "<row r=\"4\"><c r=\"A4\" s=\"1\"><v>45766</v></c><c r=\"B4\" t=\"inlineStr\"><is><t>日程行</t></is></c></row>"
                            + "</sheetData>"
                            + "</worksheet>");
        }

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();
        } finally {
            logger.close();
        }

        ExcelFastSearcher searcher = new ExcelFastSearcher(
                indexDir, 100, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
        try {
            searcher.open();
            assertHitCount("2025/4/1 は 4/10・4/19 に誤ヒットせず1件のみ", searcher, "2025/4/1", 1);
            assertHitCount("2025/04/01 も1件のみ", searcher, "2025/04/01", 1);
            assertHitCount("2025年4月1日 も1件のみ", searcher, "2025年4月1日", 1);
            assertHitCount("除外語 -2025/4/1 で 4/2・4/10・4/19 の3件が残る", searcher, "日程行 -2025/4/1", 3);
        } finally {
            searcher.close();
        }
    }

    /**
     * 文字日付＋時刻／改行／全角日付の漏検および粘着誤ヒット（4/19化）がないことを検証する。
     */
    private static void testTextDateWithTimeNewlineAndFullwidth(Path tempRoot) throws Exception {
        // 1) analyzeMatches / ハイライトで "2025/4/1 9" が 2025/4/19 として誤ハイライトされないこと
        String noFalseHl = ExcelFastSearcher.buildHighlightedSnippet(
                "2025/4/1 9", Collections.singletonList("2025/4/19"), 160, false);
        assertTrue("\"2025/4/1 9\" を 2025/4/19 で誤ハイライトしない",
                !noFalseHl.contains("【"), "snippet=" + noFalseHl);
        String okHl = ExcelFastSearcher.buildHighlightedSnippet(
                "2025/4/1 9:00", Collections.singletonList("2025/4/1"), 160, false);
        assertTrue("\"2025/4/1 9:00\" を 2025/4/1 で正しくハイライトする",
                okHl.contains("【2025/4/1】"), "snippet=" + okHl);

        // 2) 各文字日付パターンを別々のファイルへ格納し、2025/4/1=1件・2025/4/19=0件を個別検証
        String[][] cases = new String[][] {
                { "space_9", "2025/4/1 9:00" },
                { "newline_9", "2025/4/1\n9:00" },
                { "space_10", "2025/4/1 10:00" },
                { "fullwidth", "２０２５／４／１" }
        };

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            for (String[] tc : cases) {
                String label = tc[0];
                String cellText = tc[1];
                Path caseDir = tempRoot.resolve("textdate_dir_" + label);
                Path caseIdx = tempRoot.resolve("textdate_idx_" + label);
                Files.createDirectories(caseDir);
                createSimpleXlsx(caseDir.resolve(label + ".xlsx"), cellText);

                new ExcelIncrementalIndexer(
                        Collections.singletonList(caseDir),
                        Collections.<String>emptyList(),
                        Collections.<String>emptyList(),
                        caseIdx, 1, 0L, true, false, logger).run();

                ExcelFastSearcher searcher = new ExcelFastSearcher(
                        caseIdx, 100, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                        false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                        tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
                try {
                    searcher.open();
                    assertHitCount("文字日付[" + label + "] 2025/4/1 が1件ヒット", searcher, "2025/4/1", 1);
                    assertHitCount("文字日付[" + label + "] 2025/4/19 は0件", searcher, "2025/4/19", 0);
                } finally {
                    searcher.close();
                }
            }
        } finally {
            logger.close();
        }
    }

    /**
     * 追加指摘2: v2 旧スキーマ状態で --target により B のみ局部更新した場合、
     * manifest.dat の schema_version が現行バージョンへ誤昇格せず v2 を保持し、
     * 次回通常実行時に A も含めて自動全量再構築されることを検証する。
     */
    private static void testSchemaVersionPreservedOnPartialUpdate(Path tempRoot) throws Exception {
        Path dirA = tempRoot.resolve("sv_dirA");
        Path dirB = tempRoot.resolve("sv_dirB");
        Path indexDir = tempRoot.resolve("sv_index");
        Files.createDirectories(dirA);
        Files.createDirectories(dirB);

        Path fileA = dirA.resolve("docA.xlsx");
        Path fileB = dirB.resolve("docB.xlsx");
        createSimpleXlsx(fileA, "ディレクトリA本文");
        createSimpleXlsx(fileB, "ディレクトリB本文");

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            // 初回構築
            new ExcelIncrementalIndexer(
                    Arrays.asList(dirA, dirB),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();

            // manifest.dat を旧スキーマ v2 へ書き換え（現行は v4）
            Path manifestPath = indexDir.resolve(ExcelIncrementalIndexer.MANIFEST_FILE_NAME);
            String v2Manifest = "# schema_version=2\n# path\tlastModified\tfileSize\n"
                    + fileA.toAbsolutePath().normalize().toString() + "\t"
                    + fileA.toFile().lastModified() + "\t" + fileA.toFile().length() + "\n"
                    + fileB.toAbsolutePath().normalize().toString() + "\t"
                    + fileB.toFile().lastModified() + "\t" + fileB.toFile().length() + "\n";
            Files.write(manifestPath, v2Manifest.getBytes(StandardCharsets.UTF_8));

            // --target により dirB のみ局部更新（partialTargetOverride=true -> CREATE しない）
            ExcelIncrementalIndexer.RunSummary partialSum = new ExcelIncrementalIndexer(
                    Collections.singletonList(dirB),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, false, true, logger).run();
            assertTrue("局部更新では OpenMode.CREATE を実行しない", !partialSum.usedCreateMode,
                    "usedCreateMode=" + partialSum.usedCreateMode);

            String afterPartialManifest = new String(Files.readAllBytes(manifestPath), StandardCharsets.UTF_8);
            assertTrue("局部更新後の manifest.dat は旧バージョン(v2)を保持する",
                    afterPartialManifest.contains("# schema_version=2"),
                    "manifest=" + afterPartialManifest);

            // 次回通常実行（dirA, dirB 両方）→ v2→v4 自動全量再構築が発動し A も再構築される
            ExcelIncrementalIndexer.RunSummary fullSum = new ExcelIncrementalIndexer(
                    Arrays.asList(dirA, dirB),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, false, false, logger).run();
            assertTrue("次回通常実行で自動全量再構築が発動し A・B 両方が再構築される",
                    fullSum.schemaRebuildTriggered && fullSum.usedCreateMode && fullSum.successFiles == 2,
                    "triggered=" + fullSum.schemaRebuildTriggered
                            + ", create=" + fullSum.usedCreateMode
                            + ", success=" + fullSum.successFiles);

            String afterFullManifest = new String(Files.readAllBytes(manifestPath), StandardCharsets.UTF_8);
            assertTrue("全量再構築後は manifest.dat が現行スキーマ(v" + ExcelIncrementalIndexer.INDEX_SCHEMA_VERSION + ")へ更新される",
                    afterFullManifest.contains("# schema_version=" + ExcelIncrementalIndexer.INDEX_SCHEMA_VERSION),
                    "manifest=" + afterFullManifest);
        } finally {
            logger.close();
        }
    }

    /**
     * 追加指摘3: 附属XML破損による部分失敗ファイルが manifest に -1,-1 で登録され、
     * 次回は再試行され、ファイル削除後の更新ではインデックスから完全に除去されることを検証する。
     */
    private static void testPartialFailureRetryAndDeletionCleanup(Path tempRoot) throws Exception {
        Path docsDir = tempRoot.resolve("pf_docs");
        Path indexDir = tempRoot.resolve("pf_index");
        Files.createDirectories(docsDir);

        Path brokenAux = docsDir.resolve("部分失敗対象.xlsx");
        createBrokenAuxChartXlsx(brokenAux);

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            // 1回目: 部分失敗（セル・ファイル名は登録済み、manifest に -1,-1）
            ExcelIncrementalIndexer.RunSummary s1 = new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();
            assertTrue("1回目: 部分失敗1件", s1.partialErrorFiles == 1, "partial=" + s1.partialErrorFiles);

            // 2回目（ファイル変更なし）: -1,-1 のため自動で再試行される
            ExcelIncrementalIndexer.RunSummary s2 = new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, false, false, logger).run();
            assertTrue("2回目: 部分失敗ファイルが自動で再試行される", s2.partialErrorFiles == 1,
                    "partial=" + s2.partialErrorFiles);

            // ファイル削除後に3回目実行 → 削除検知により Lucene インデックスから完全除去される
            Files.delete(brokenAux);
            ExcelIncrementalIndexer.RunSummary s3 = new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(),
                    Collections.<String>emptyList(),
                    indexDir, 1, 0L, false, false, logger).run();
            assertTrue("削除後更新: 削除件数1件", s3.deletedFiles == 1, "deleted=" + s3.deletedFiles);
        } finally {
            logger.close();
        }

        ExcelFastSearcher searcher = new ExcelFastSearcher(
                indexDir, 100, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
        try {
            searcher.open();
            assertHitCount("削除済み部分失敗ファイルのセル本文は0件", searcher, "附属破損セル保持確認", 0);
            assertHitCount("削除済み部分失敗ファイルのファイル名は0件", searcher, "部分失敗対象", 0);
        } finally {
            searcher.close();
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

            // 2) 全フォルダ到達可能状態で実行 → 自動全量再構築が発動し現行スキーマ(v4)へ更新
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

    /**
     * ふりがなブロックの内部長と外側の cbExtRst が食い違う .xls（POI 単体では Invalid compressFlag や
     * 文字ずれになる）でも全文字列を正しく読めること、および SST 破損時は読取済み分を保持して
     * 部分失敗になることを検証する。
     */
    private static void testXlsPhoneticLengthMismatch(Path tempRoot) throws Exception {
        Path docsDir = tempRoot.resolve("sst_docs");
        Path brokenDir = tempRoot.resolve("sst_broken_docs");
        Path indexDir = tempRoot.resolve("sst_index");
        Path brokenIndexDir = tempRoot.resolve("sst_broken_index");
        Files.createDirectories(docsDir);
        Files.createDirectories(brokenDir);
        createPhoneticXls(docsDir.resolve("ふりがな.xls"), false);
        createPhoneticXls(brokenDir.resolve("破損.xls"), true);

        ExcelIncrementalIndexer.Logger logger = new ExcelIncrementalIndexer.Logger(null);
        try {
            ExcelIncrementalIndexer.RunSummary ok = new ExcelIncrementalIndexer(
                    Collections.singletonList(docsDir),
                    Collections.<String>emptyList(), Collections.<String>emptyList(),
                    indexDir, 1, 0L, true, false, logger).run();
            assertTrue("ふりがな長不一致 .xls が完全成功する",
                    ok.successFiles == 1 && ok.partialErrorFiles == 0 && ok.errorFiles == 0,
                    "success=" + ok.successFiles + ", partial=" + ok.partialErrorFiles + ", error=" + ok.errorFiles);
            ExcelIncrementalIndexer.RunSummary ng = new ExcelIncrementalIndexer(
                    Collections.singletonList(brokenDir),
                    Collections.<String>emptyList(), Collections.<String>emptyList(),
                    brokenIndexDir, 1, 0L, true, false, logger).run();
            assertTrue("SST 破損 .xls は部分失敗になる", ng.partialErrorFiles == 1 && ng.errorFiles == 0,
                    "partial=" + ng.partialErrorFiles + ", error=" + ng.errorFiles);
        } finally {
            logger.close();
        }

        ExcelFastSearcher searcher = new ExcelFastSearcher(
                indexDir, 5000, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
        try {
            searcher.open();
            assertHitCount("ふりがな付き全1200文字列がヒット", searcher, "キョウ処理", 1200);
            assertHitCount("先頭の文字列がヒット", searcher, "番号1000番", 1);
            assertHitCount("末尾の文字列がヒット", searcher, "番号2199番", 1);
            assertHitCount("ふりがな自体は検索対象外", searcher, "ショリバンゴウ", 0);
        } finally {
            searcher.close();
        }

        ExcelFastSearcher brokenSearcher = new ExcelFastSearcher(
                brokenIndexDir, 5000, 100, 160, "ALL", ExcelFastSearcher.SearchScope.ROW,
                false, Collections.<String>emptyList(), Collections.<String>emptyList(),
                tempRoot, "out", ExcelFastSearcher.ExportKeywordMode.NONE);
        try {
            brokenSearcher.open();
            assertHitCount("SST 破損前の文字列は保持される", brokenSearcher, "番号1000番", 1);
            assertHitCount("SST 破損後の文字列は登録されない", brokenSearcher, "番号2199番", 0);
        } finally {
            brokenSearcher.close();
        }
    }

    /** 1200 個のふりがな付き共有文字列を持つ .xls を生成する（SST は手組みで差し替える）。 */
    private static void createPhoneticXls(Path path, boolean truncateSst) throws IOException {
        int count = 1200;
        byte[] book;
        try (HSSFWorkbook wb = new HSSFWorkbook()) {
            HSSFSheet sheet = wb.createSheet("ふりがな");
            for (int i = 0; i < count; i++) {
                sheet.createRow(i).createCell(0).setCellValue("仮" + i);
            }
            book = wb.getBytes();
        }

        // SST を CONTINUE 境界（8224 バイト）で分割しながら組み立てる
        java.util.List<byte[]> segments = new java.util.ArrayList<byte[]>();
        java.io.ByteArrayOutputStream seg = new java.io.ByteArrayOutputStream();
        writeLe(seg, count, 4);
        writeLe(seg, count, 4);
        byte[] kana = "ショリバンゴウ".getBytes(StandardCharsets.UTF_16LE);
        for (int i = 0; i < count; i++) {
            String text = "キョウ処理番号" + (1000 + i) + "番";
            // 一部だけ外側の長さを 4 バイト余分にして POI の誤読条件を再現する
            int padding = i % 100 == 50 ? 4 : 0;
            int extSize = 14 + kana.length + 6 + padding;
            if (seg.size() + 9 > 8224) {
                segments.add(seg.toByteArray());
                seg = new java.io.ByteArrayOutputStream();
            }
            writeLe(seg, text.length(), 2);
            seg.write(5);
            writeLe(seg, extSize, 4);
            for (int c = 0; c < text.length(); c++) {
                if (seg.size() + 2 > 8224) {
                    segments.add(seg.toByteArray());
                    seg = new java.io.ByteArrayOutputStream();
                    seg.write(1);
                }
                writeLe(seg, text.charAt(c), 2);
            }
            java.io.ByteArrayOutputStream ext = new java.io.ByteArrayOutputStream();
            writeLe(ext, 1, 2);
            writeLe(ext, 10 + kana.length + 6, 2);
            writeLe(ext, 0, 4);
            writeLe(ext, 1, 2);
            writeLe(ext, kana.length / 2, 2);
            writeLe(ext, kana.length / 2, 2);
            ext.write(kana, 0, kana.length);
            writeLe(ext, 0, 4);
            writeLe(ext, 3, 2);
            writeLe(ext, 0, padding);
            for (byte b : ext.toByteArray()) {
                if (seg.size() >= 8224) {
                    segments.add(seg.toByteArray());
                    seg = new java.io.ByteArrayOutputStream();
                }
                seg.write(b);
            }
        }
        segments.add(seg.toByteArray());
        if (truncateSst) {
            segments = segments.subList(0, segments.size() / 2);
        }

        java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
        boolean skipContinue = false;
        for (int p = 0; p + 4 <= book.length;) {
            int sid = (book[p] & 0xFF) | ((book[p + 1] & 0xFF) << 8);
            int size = 4 + ((book[p + 2] & 0xFF) | ((book[p + 3] & 0xFF) << 8));
            if (sid == 0xFC) {
                for (int i = 0; i < segments.size(); i++) {
                    writeLe(out, i == 0 ? 0xFC : 0x3C, 2);
                    writeLe(out, segments.get(i).length, 2);
                    out.write(segments.get(i));
                }
                skipContinue = true;
            } else if (!(skipContinue && sid == 0x3C)) {
                skipContinue = false;
                out.write(book, p, size);
            }
            p += size;
        }
        try (org.apache.poi.poifs.filesystem.POIFSFileSystem fs =
                     new org.apache.poi.poifs.filesystem.POIFSFileSystem();
             java.io.OutputStream fos = Files.newOutputStream(path)) {
            fs.createDocument(new java.io.ByteArrayInputStream(out.toByteArray()), "Workbook");
            fs.writeFilesystem(fos);
        }
    }

    private static void writeLe(java.io.ByteArrayOutputStream out, int value, int bytes) {
        for (int i = 0; i < bytes; i++) {
            out.write(value >> (8 * i));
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
                            + "<numFmts count=\"4\">"
                            + "<numFmt numFmtId=\"164\" formatCode=\"General\"/>"
                            + "<numFmt numFmtId=\"165\" formatCode=\"General&quot;件&quot;\"/>"
                            + "<numFmt numFmtId=\"166\" formatCode=\"h:mm\"/>"
                            + "<numFmt numFmtId=\"167\" formatCode=\"[h]:mm\"/>"
                            + "</numFmts>"
                            + "<cellXfs count=\"6\">"
                            + "<xf numFmtId=\"0\"/>"
                            + "<xf numFmtId=\"14\"/>"
                            + "<xf numFmtId=\"164\"/>"
                            + "<xf numFmtId=\"165\"/>"
                            + "<xf numFmtId=\"166\"/>"
                            + "<xf numFmtId=\"167\"/>"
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
                            + "<row r=\"4\"><c r=\"A4\" t=\"s\"><v>5</v></c><c r=\"B4\" s=\"4\"><v>0.375</v></c><c r=\"C4\" s=\"5\"><v>1.0625</v></c></row>"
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

            // Row 2: 時刻セル (0.5625 = 13:30) および 累計時間セル ([h]:mm:ss = 27:45:15)
            HSSFRow row2 = sheet.createRow(2);
            HSSFCell timeCell = row2.createCell(0);
            timeCell.setCellValue(0.5625);
            HSSFCellStyle timeStyle = wb.createCellStyle();
            timeStyle.setDataFormat(wb.getCreationHelper().createDataFormat().getFormat("hh:mm"));
            timeCell.setCellStyle(timeStyle);

            HSSFCell elapsedCell = row2.createCell(1);
            elapsedCell.setCellValue((27.0 * 3600.0 + 45.0 * 60.0 + 15.0) / 86400.0);
            HSSFCellStyle elapsedStyle = wb.createCellStyle();
            elapsedStyle.setDataFormat(wb.getCreationHelper().createDataFormat().getFormat("[h]:mm:ss"));
            elapsedCell.setCellStyle(elapsedStyle);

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
