import java.io.BufferedInputStream;
import java.io.BufferedReader;
import java.io.BufferedWriter;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.InputStreamReader;
import java.io.OutputStreamWriter;
import java.io.PrintWriter;
import java.math.BigDecimal;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.text.SimpleDateFormat;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Date;
import java.util.Deque;
import java.util.HashSet;
import java.util.Iterator;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.ThreadFactory;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.concurrent.atomic.AtomicLong;
import java.util.function.Consumer;
import java.util.stream.Collectors;
import java.util.stream.Stream;

import org.apache.lucene.analysis.Analyzer;
import org.apache.lucene.document.Document;
import org.apache.lucene.document.Field;
import org.apache.lucene.document.StringField;
import org.apache.lucene.document.TextField;
import org.apache.lucene.index.IndexWriter;
import org.apache.lucene.index.IndexWriterConfig;
import org.apache.lucene.index.Term;
import org.apache.lucene.store.Directory;
import org.apache.lucene.store.FSDirectory;
import org.apache.lucene.store.LockObtainFailedException;
import org.apache.poi.hssf.eventusermodel.HSSFEventFactory;
import org.apache.poi.hssf.eventusermodel.HSSFListener;
import org.apache.poi.hssf.eventusermodel.HSSFRequest;
import org.apache.poi.hssf.record.BOFRecord;
import org.apache.poi.hssf.record.BoolErrRecord;
import org.apache.poi.hssf.record.BoundSheetRecord;
import org.apache.poi.hssf.record.EOFRecord;
import org.apache.poi.hssf.record.FormulaRecord;
import org.apache.poi.hssf.record.LabelRecord;
import org.apache.poi.hssf.record.LabelSSTRecord;
import org.apache.poi.hssf.record.MulRKRecord;
import org.apache.poi.hssf.record.NumberRecord;
import org.apache.poi.hssf.record.RKRecord;
import org.apache.poi.hssf.record.Record;
import org.apache.poi.hssf.record.SSTRecord;
import org.apache.poi.hssf.record.StringRecord;
import org.apache.poi.hssf.record.TextObjectRecord;
import org.apache.poi.hssf.record.common.UnicodeString;
import org.apache.poi.hssf.usermodel.HSSFRichTextString;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;
import org.dhatim.fastexcel.reader.Cell;
import org.dhatim.fastexcel.reader.ReadableWorkbook;
import org.dhatim.fastexcel.reader.ReadingOptions;
import org.dhatim.fastexcel.reader.Row;
import org.dhatim.fastexcel.reader.Sheet;

/**
 * バックグラウンド低負荷・差分更新対応のExcel全文インデックス構築エンジン。
 * <p>
 * 主な機能:
 * <ul>
 *   <li>絶対パス + 最終更新日時 + ファイルサイズによる差分検知（manifest.dat管理）</li>
 *   <li>.xlsx / .xlsm: FastExcelによるストリーミングセル抽出 + XlsxShapeExtractorによる吹き出し・コメント抽出</li>
 *   <li>.xls: Apache POI HSSFEventFactoryによるイベント駆動抽出（TextObjectRecordの吹き出し・コメント含む）</li>
 *   <li>固定2スレッド（Thread.MIN_PRIORITY）およびファイル単位のスリープによるI/O平滑化</li>
 * </ul>
 * </p>
 */
public class ExcelIncrementalIndexer {

    /** Luceneフィールド名定義（検索クライアントと共通） */
    public static final String FIELD_FILE_PATH = "file_path";
    public static final String FIELD_FILE_NAME = "file_name";
    public static final String FIELD_SHEET_NAME = "sheet_name";
    public static final String FIELD_LOCATION = "location";
    public static final String FIELD_ITEM_TYPE = "item_type";
    public static final String FIELD_CONTENT = "content";

    /** アイテム種別コード */
    public static final String TYPE_CELL = "CELL";
    public static final String TYPE_SHAPE = XlsxShapeExtractor.TYPE_SHAPE;
    public static final String TYPE_COMMENT = XlsxShapeExtractor.TYPE_COMMENT;

    /** マニフェストファイル名 */
    public static final String MANIFEST_FILE_NAME = "manifest.dat";

    /** 既定の並列スレッド数（低負荷実行のため2固定推奨） */
    private static final int DEFAULT_THREADS = 2;

    /** 既定のファイル処理間隔スリープ（ミリ秒） */
    private static final long DEFAULT_SLEEP_MS = 10L;

    /** 途中コミット間隔（ファイル数） */
    private static final int CHECKPOINT_INTERVAL = 200;

    /** LuceneのRAMバッファ上限（MB） */
    private static final double LUCENE_RAM_BUFFER_MB = 32.0;

    /** 1セル/1行あたりの最大インデックス文字数（異常データ対策） */
    private static final int MAX_CONTENT_LENGTH = 65536;

    private final List<Path> targetDirs;
    private final Path indexDir;
    private final int threadCount;
    private final long sleepMs;
    private final boolean fullRebuild;
    private final Logger logger;

    private final Object commitLock = new Object();

    /**
     * ファイル差分判定用フィンガープリント。
     */
    private static final class FileFingerprint {
        final long lastModified;
        final long fileSize;

        FileFingerprint(long lastModified, long fileSize) {
            this.lastModified = lastModified;
            this.fileSize = fileSize;
        }

        boolean matches(FileFingerprint other) {
            return other != null && this.lastModified == other.lastModified && this.fileSize == other.fileSize;
        }
    }

    /**
     * ファイル先頭マジックバイトに基づく実フォーマット種別。
     */
    private enum ExcelFormat {
        XLSX_ZIP,
        XLS_OLE2,
        UNKNOWN
    }

    public ExcelIncrementalIndexer(
            List<Path> targetDirs,
            Path indexDir,
            int threadCount,
            long sleepMs,
            boolean fullRebuild,
            Logger logger) {
        this.targetDirs = targetDirs;
        this.indexDir = indexDir;
        this.threadCount = Math.max(1, threadCount);
        this.sleepMs = Math.max(0L, sleepMs);
        this.fullRebuild = fullRebuild;
        this.logger = logger;
    }

    public static void main(String[] args) {
        List<Path> targetDirs = new ArrayList<Path>();
        Path indexDir = Paths.get("index_data");
        int threads = DEFAULT_THREADS;
        long sleepMs = DEFAULT_SLEEP_MS;
        boolean fullRebuild = false;
        Path logFile = null;

        for (int i = 0; i < args.length; i++) {
            String arg = args[i];
            if ("--target".equals(arg) || "-t".equals(arg)) {
                if (i + 1 < args.length) {
                    targetDirs.add(Paths.get(args[++i]));
                }
            } else if ("--index".equals(arg) || "-i".equals(arg)) {
                if (i + 1 < args.length) {
                    indexDir = Paths.get(args[++i]);
                }
            } else if ("--threads".equals(arg)) {
                if (i + 1 < args.length) {
                    threads = parseIntOrDefault(args[++i], DEFAULT_THREADS);
                }
            } else if ("--sleep".equals(arg)) {
                if (i + 1 < args.length) {
                    sleepMs = parseLongOrDefault(args[++i], DEFAULT_SLEEP_MS);
                }
            } else if ("--full".equals(arg)) {
                fullRebuild = true;
            } else if ("--log".equals(arg)) {
                if (i + 1 < args.length) {
                    logFile = Paths.get(args[++i]);
                }
            } else if ("--help".equals(arg) || "-h".equals(arg)) {
                printUsage();
                return;
            } else if (!arg.startsWith("-")) {
                // 位置引数: 1番目を対象フォルダ、2番目をインデックスフォルダとして扱う
                if (targetDirs.isEmpty()) {
                    targetDirs.add(Paths.get(arg));
                } else {
                    indexDir = Paths.get(arg);
                }
            }
        }

        if (targetDirs.isEmpty()) {
            printUsage();
            System.exit(1);
            return;
        }

        Logger logger = null;
        try {
            logger = new Logger(logFile);
            ExcelIncrementalIndexer indexer = new ExcelIncrementalIndexer(
                    targetDirs, indexDir, threads, sleepMs, fullRebuild, logger);
            indexer.run();
        } catch (Exception e) {
            if (logger != null) {
                logger.error("インデックス構築中に致命的なエラーが発生しました: " + e.getMessage(), e);
            } else {
                e.printStackTrace(System.err);
            }
            System.exit(1);
        } finally {
            if (logger != null) {
                logger.close();
            }
        }
    }

    /**
     * 差分インデックス構築のメイン処理を実行する。
     */
    public void run() throws IOException {
        long startTime = System.currentTimeMillis();
        Files.createDirectories(indexDir);
        Path manifestPath = indexDir.resolve(MANIFEST_FILE_NAME);

        logger.info("==================================================");
        logger.info("Excel 差分インデックス構築を開始します");
        logger.info("対象フォルダ: " + targetDirs);
        logger.info("インデックス保存先: " + indexDir.toAbsolutePath());
        logger.info("設定: スレッド数=" + threadCount + ", スリープ=" + sleepMs + "ms, 全再構築=" + fullRebuild);

        // 1. 既存マニフェストを読み込み
        final Map<String, FileFingerprint> manifest = new ConcurrentHashMap<String, FileFingerprint>();
        if (!fullRebuild) {
            loadManifest(manifestPath, manifest);
            logger.info("既存マニフェスト読込完了: " + manifest.size() + " 件");
        } else {
            logger.info("全再構築モードが指定されたため、既存インデックスを初期化します");
        }

        // 2. 対象ディレクトリを走査し、現在のExcelファイル一覧とフィンガープリントを収集
        final Map<String, FileFingerprint> discoveredFiles = new ConcurrentHashMap<String, FileFingerprint>();
        for (Path dir : targetDirs) {
            if (!Files.exists(dir)) {
                logger.warn("対象フォルダが存在しません（スキップ）: " + dir.toAbsolutePath());
                continue;
            }
            scanDirectory(dir, discoveredFiles);
        }
        logger.info("対象Excelファイル検出数: " + discoveredFiles.size() + " 件");

        // 3. 差分判定（新規・更新対象と削除対象を抽出）
        final List<String> filesToIndex = new ArrayList<String>();
        for (Map.Entry<String, FileFingerprint> entry : discoveredFiles.entrySet()) {
            String pathStr = entry.getKey();
            FileFingerprint currentFp = entry.getValue();
            FileFingerprint oldFp = manifest.get(pathStr);
            if (fullRebuild || !currentFp.matches(oldFp)) {
                filesToIndex.add(pathStr);
            }
        }

        final List<String> filesToDelete = new ArrayList<String>();
        if (!fullRebuild) {
            Set<String> currentKeys = discoveredFiles.keySet();
            for (String oldPath : manifest.keySet()) {
                if (!currentKeys.contains(oldPath)) {
                    filesToDelete.add(oldPath);
                }
            }
        }

        logger.info("差分判定結果: 新規/更新=" + filesToIndex.size()
                + " 件, 削除=" + filesToDelete.size()
                + " 件, 変更なし=" + (discoveredFiles.size() - filesToIndex.size()) + " 件");

        if (!fullRebuild && filesToIndex.isEmpty() && filesToDelete.isEmpty()) {
            logger.info("更新対象がないため処理を終了します。");
            return;
        }

        // 4. Lucene IndexWriter をオープン（多重起動時はロック例外で安全スキップ）
        Directory luceneDir = FSDirectory.open(indexDir);
        Analyzer analyzer = new JapaneseExcelAnalyzer();
        IndexWriterConfig config = new IndexWriterConfig(analyzer);
        config.setRAMBufferSizeMB(LUCENE_RAM_BUFFER_MB);
        config.setOpenMode(fullRebuild
                ? IndexWriterConfig.OpenMode.CREATE
                : IndexWriterConfig.OpenMode.CREATE_OR_APPEND);

        IndexWriter writer = null;
        try {
            try {
                writer = new IndexWriter(luceneDir, config);
            } catch (LockObtainFailedException e) {
                logger.warn("別のインデックス更新プロセスが実行中のため、今回の実行をスキップします。");
                return;
            }

            // 5. 削除済みファイルのドキュメントをインデックスから除去
            if (!filesToDelete.isEmpty()) {
                for (String deletedPath : filesToDelete) {
                    writer.deleteDocuments(new Term(FIELD_FILE_PATH, deletedPath));
                    manifest.remove(deletedPath);
                }
                logger.info("削除済みファイルのインデックスを除去しました: " + filesToDelete.size() + " 件");
            }

            // 6. 低優先度スレッドプールで新規・更新ファイルを並列抽出＆インデックス登録
            final AtomicInteger processedCount = new AtomicInteger(0);
            final AtomicInteger successCount = new AtomicInteger(0);
            final AtomicInteger errorCount = new AtomicInteger(0);
            final AtomicLong totalDocsAdded = new AtomicLong(0);
            final int totalTargets = filesToIndex.size();
            final IndexWriter activeWriter = writer;

            ExecutorService executor = Executors.newFixedThreadPool(threadCount, new ThreadFactory() {
                private final AtomicInteger seq = new AtomicInteger(1);

                @Override
                public Thread newThread(Runnable r) {
                    Thread t = new Thread(r, "excel-indexer-" + seq.getAndIncrement());
                    // バックグラウンド業務影響を最小化するため最低優先度を設定
                    t.setPriority(Thread.MIN_PRIORITY);
                    t.setDaemon(false);
                    return t;
                }
            });

            try {
                for (final String filePathStr : filesToIndex) {
                    final FileFingerprint fp = discoveredFiles.get(filePathStr);
                    executor.submit(new Runnable() {
                        @Override
                        public void run() {
                            try {
                                long docs = indexSingleFile(activeWriter, filePathStr);
                                if (docs >= 0) {
                                    manifest.put(filePathStr, fp);
                                    successCount.incrementAndGet();
                                    totalDocsAdded.addAndGet(docs);
                                } else {
                                    errorCount.incrementAndGet();
                                }
                            } catch (Throwable t) {
                                errorCount.incrementAndGet();
                                logger.warn("ファイル処理失敗（スキップ）: " + filePathStr + " -> " + t.getMessage());
                            } finally {
                                int done = processedCount.incrementAndGet();
                                if (done % CHECKPOINT_INTERVAL == 0) {
                                    checkpoint(activeWriter, manifestPath, manifest, done, totalTargets);
                                }
                                // 連続ディスクI/Oを抑え、他業務への影響を軽減するため微小スリープ
                                if (sleepMs > 0L) {
                                    try {
                                        Thread.sleep(sleepMs);
                                    } catch (InterruptedException ie) {
                                        Thread.currentThread().interrupt();
                                    }
                                }
                            }
                        }
                    });
                }

                executor.shutdown();
                while (!executor.awaitTermination(30, TimeUnit.SECONDS)) {
                    logger.info("処理中... (" + processedCount.get() + " / " + totalTargets + " ファイル完了)");
                }
            } catch (InterruptedException e) {
                Thread.currentThread().interrupt();
                executor.shutdownNow();
                logger.warn("インデックス構築が割り込みにより中断されました。");
            }

            // 7. 最終コミットとマニフェスト保存
            synchronized (commitLock) {
                writer.commit();
                saveManifest(manifestPath, manifest);
            }

            long elapsedSec = (System.currentTimeMillis() - startTime) / 1000L;
            logger.info("インデックス構築完了: 成功=" + successCount.get()
                    + " 件, 失敗=" + errorCount.get()
                    + " 件, 登録レコード=" + totalDocsAdded.get()
                    + " 件, 所要時間=" + elapsedSec + " 秒");
        } finally {
            if (writer != null) {
                try {
                    writer.close();
                } catch (IOException ignored) {
                    // クローズ時エラーは無視
                }
            }
            analyzer.close();
            luceneDir.close();
        }
    }

    /**
     * 途中経過をコミットし、マニフェストを安全に永続化する。
     */
    private void checkpoint(
            IndexWriter writer,
            Path manifestPath,
            Map<String, FileFingerprint> manifest,
            int done,
            int total) {
        synchronized (commitLock) {
            try {
                writer.commit();
                saveManifest(manifestPath, manifest);
                logger.info("途中コミット完了: " + done + " / " + total + " ファイル");
            } catch (IOException e) {
                logger.warn("途中コミットに失敗しました: " + e.getMessage());
            }
        }
    }

    /**
     * 1ファイルのExcel（.xlsx / .xlsm / .xls）を解析し、Luceneへ登録する。
     *
     * @return 追加したLuceneドキュメント数（読み取り不可等で失敗時は -1）
     */
    private long indexSingleFile(final IndexWriter writer, final String filePathStr) throws IOException {
        File file = new File(filePathStr);
        if (!file.isFile() || !file.canRead() || file.length() == 0L) {
            logger.warn("読み取り不可または空ファイルのためスキップ: " + filePathStr);
            return -1L;
        }

        ExcelFormat format = detectExcelFormat(file);
        if (format == ExcelFormat.UNKNOWN) {
            logger.warn("Excel形式ではないファイルをスキップ（拡張子偽装または暗号化等）: " + filePathStr);
            // 毎回再処理されないよう、既存インデックスがあれば削除して0件成功扱いとする
            writer.deleteDocuments(new Term(FIELD_FILE_PATH, filePathStr));
            return 0L;
        }

        final String fileName = file.getName();
        final AtomicLong addedDocs = new AtomicLong(0L);
        final boolean[] oldDeleted = new boolean[] { false };

        if (format == ExcelFormat.XLSX_ZIP) {
            indexXlsxFile(file, filePathStr, fileName, writer, oldDeleted, addedDocs);
        } else {
            indexXlsFile(file, filePathStr, fileName, writer, oldDeleted, addedDocs);
        }

        // ファイルは正常読込できたが文字が1件もなかった場合でも古いインデックスは除去する
        if (!oldDeleted[0]) {
            writer.deleteDocuments(new Term(FIELD_FILE_PATH, filePathStr));
        }
        return addedDocs.get();
    }

    /**
     * .xlsx / .xlsm ファイルをFastExcel + XlsxShapeExtractorの二段構成でストリーミング抽出する。
     */
    private void indexXlsxFile(
            File file,
            final String filePathStr,
            final String fileName,
            final IndexWriter writer,
            final boolean[] oldDeleted,
            final AtomicLong addedDocs) throws IOException {
        // 1. FastExcel によるセルデータ高速ストリーミング抽出
        // withCellFormat=false（高速・省メモリ）、cellInErrorIfParseError=true（不正セルでも中断しない）
        ReadingOptions options = new ReadingOptions(false, true);
        try (ReadableWorkbook workbook = new ReadableWorkbook(file, options)) {
            ensureOldDeleted(writer, filePathStr, oldDeleted);

            List<Sheet> sheets = workbook.getSheets().collect(Collectors.toList());
            for (Sheet sheet : sheets) {
                String sheetName = safeString(sheet.getName());
                try (Stream<Row> rowStream = sheet.openStream()) {
                    Iterator<Row> rowIter = rowStream.iterator();
                    while (rowIter.hasNext()) {
                        Row row = rowIter.next();
                        if (row == null) {
                            continue;
                        }
                        String rowText = buildXlsxRowText(row);
                        if (!rowText.isEmpty()) {
                            String location = "行 " + row.getRowNum();
                            addLuceneDocument(writer, filePathStr, fileName, sheetName, location, TYPE_CELL, rowText);
                            addedDocs.incrementAndGet();
                        }
                    }
                } catch (Exception sheetEx) {
                    logger.warn("シート読み込み警告 [" + fileName + " / " + sheetName + "]: " + sheetEx.getMessage());
                }
            }
        }

        // 2. XlsxShapeExtractor による吹き出し・オートシェイプ・グループ化図形・セルコメント抽出
        try {
            XlsxShapeExtractor.extract(file, new Consumer<XlsxShapeExtractor.ExtractedItem>() {
                @Override
                public void accept(XlsxShapeExtractor.ExtractedItem item) {
                    try {
                        ensureOldDeleted(writer, filePathStr, oldDeleted);
                        addLuceneDocument(
                                writer,
                                filePathStr,
                                fileName,
                                item.getSheetName(),
                                item.getLocation(),
                                item.getItemType(),
                                item.getContent());
                        addedDocs.incrementAndGet();
                    } catch (IOException ioe) {
                        logger.warn("図形・コメント登録失敗 [" + fileName + "]: " + ioe.getMessage());
                    }
                }
            });
        } catch (Exception shapeEx) {
            logger.warn("図形・コメント抽出警告 [" + fileName + "]: " + shapeEx.getMessage());
        }
    }

    /**
     * FastExcelの1行分のセル値を連結したテキストを生成する。
     */
    private static String buildXlsxRowText(Row row) {
        StringBuilder sb = new StringBuilder();
        for (Cell cell : row) {
            if (cell == null) {
                continue;
            }
            String text = extractFastExcelCellText(cell);
            if (!text.isEmpty()) {
                if (sb.length() > 0) {
                    sb.append(' ');
                }
                sb.append(text);
            }
        }
        return sb.toString();
    }

    /**
     * FastExcelセルから安全に文字列を取り出す。
     */
    private static String extractFastExcelCellText(Cell cell) {
        String raw = null;
        try {
            raw = cell.getText();
        } catch (RuntimeException ignored) {
            // 書式不整合時は生値へフォールバック
            try {
                raw = cell.getRawValue();
            } catch (RuntimeException ignored2) {
                return "";
            }
        }
        return XlsxShapeExtractor.cleanControlWhitespace(raw);
    }

    /**
     * .xls（バイナリBIFF8形式）をPOI HSSFEventFactoryイベント駆動でストリーミング抽出する。
     */
    private void indexXlsFile(
            File file,
            final String filePathStr,
            final String fileName,
            final IndexWriter writer,
            final boolean[] oldDeleted,
            final AtomicLong addedDocs) throws IOException {
        try (POIFSFileSystem fs = new POIFSFileSystem(file, true)) {
            ensureOldDeleted(writer, filePathStr, oldDeleted);

            XlsEventIndexListener listener = new XlsEventIndexListener(
                    writer, filePathStr, fileName, addedDocs, logger);
            HSSFRequest request = new HSSFRequest();
            request.addListenerForAllRecords(listener);

            HSSFEventFactory factory = new HSSFEventFactory();
            factory.processWorkbookEvents(request, fs);
            listener.flushPendingRow();
        }
    }

    /**
     * 対象ファイルの旧Luceneドキュメントを初回のみ削除する。
     */
    private static void ensureOldDeleted(IndexWriter writer, String filePathStr, boolean[] oldDeleted)
            throws IOException {
        if (!oldDeleted[0]) {
            writer.deleteDocuments(new Term(FIELD_FILE_PATH, filePathStr));
            oldDeleted[0] = true;
        }
    }

    /**
     * Luceneドキュメントを作成し、IndexWriterへ追加する。
     */
    private static void addLuceneDocument(
            IndexWriter writer,
            String filePath,
            String fileName,
            String sheetName,
            String location,
            String itemType,
            String content) throws IOException {
        String trimmed = content;
        if (trimmed.length() > MAX_CONTENT_LENGTH) {
            trimmed = trimmed.substring(0, MAX_CONTENT_LENGTH);
        }
        Document doc = new Document();
        doc.add(new StringField(FIELD_FILE_PATH, filePath, Field.Store.YES));
        doc.add(new StringField(FIELD_FILE_NAME, fileName, Field.Store.YES));
        doc.add(new StringField(FIELD_SHEET_NAME, safeString(sheetName), Field.Store.YES));
        doc.add(new StringField(FIELD_LOCATION, safeString(location), Field.Store.YES));
        doc.add(new StringField(FIELD_ITEM_TYPE, safeString(itemType), Field.Store.YES));
        doc.add(new TextField(FIELD_CONTENT, trimmed, Field.Store.YES));
        writer.addDocument(doc);
    }

    /**
     * .xls（BIFF8）用のイベント駆動レコードリスナー。
     * DOMを構築せずにセル値およびTextObjectRecord（吹き出し・テキストボックス・コメント）を抽出する。
     */
    private static final class XlsEventIndexListener implements HSSFListener {
        private final IndexWriter writer;
        private final String filePath;
        private final String fileName;
        private final AtomicLong addedDocs;
        private final Logger logger;

        private final List<BoundSheetRecord> boundSheetRecords = new ArrayList<BoundSheetRecord>();
        private BoundSheetRecord[] orderedSheets = null;
        private SSTRecord sstRecord = null;

        private int bofDepth = 0;
        private int sheetIndex = -1;
        private String currentSheetName = "";

        private int currentRow = -1;
        private final StringBuilder currentRowBuffer = new StringBuilder();

        private boolean expectingFormulaString = false;
        private int formulaStringRow = -1;

        XlsEventIndexListener(
                IndexWriter writer,
                String filePath,
                String fileName,
                AtomicLong addedDocs,
                Logger logger) {
            this.writer = writer;
            this.filePath = filePath;
            this.fileName = fileName;
            this.addedDocs = addedDocs;
            this.logger = logger;
        }

        @Override
        public void processRecord(Record record) {
            short sid = record.getSid();

            // 数式結果文字列の待機状態で StringRecord 以外が来た場合はフラグを解除
            if (expectingFormulaString && sid != StringRecord.sid) {
                expectingFormulaString = false;
            }

            switch (sid) {
                case BoundSheetRecord.sid:
                    boundSheetRecords.add((BoundSheetRecord) record);
                    break;

                case SSTRecord.sid:
                    sstRecord = (SSTRecord) record;
                    break;

                case BOFRecord.sid:
                    handleBof((BOFRecord) record);
                    break;

                case EOFRecord.sid:
                    if (bofDepth == 1) {
                        flushPendingRow();
                    }
                    if (bofDepth > 0) {
                        bofDepth--;
                    }
                    break;

                case LabelSSTRecord.sid:
                    if (sstRecord != null) {
                        LabelSSTRecord lrec = (LabelSSTRecord) record;
                        UnicodeString ustr = sstRecord.getString(lrec.getSSTIndex());
                        if (ustr != null) {
                            appendCellValue(lrec.getRow(), ustr.getString());
                        }
                    }
                    break;

                case LabelRecord.sid:
                    LabelRecord labelRec = (LabelRecord) record;
                    appendCellValue(labelRec.getRow(), labelRec.getValue());
                    break;

                case NumberRecord.sid:
                    NumberRecord numRec = (NumberRecord) record;
                    appendCellValue(numRec.getRow(), formatNumber(numRec.getValue()));
                    break;

                case RKRecord.sid:
                    RKRecord rkRec = (RKRecord) record;
                    appendCellValue(rkRec.getRow(), formatNumber(rkRec.getRKNumber()));
                    break;

                case MulRKRecord.sid:
                    MulRKRecord mulRk = (MulRKRecord) record;
                    int numCols = mulRk.getNumColumns();
                    for (int c = 0; c < numCols; c++) {
                        appendCellValue(mulRk.getRow(), formatNumber(mulRk.getRKNumberAt(c)));
                    }
                    break;

                case FormulaRecord.sid:
                    FormulaRecord frec = (FormulaRecord) record;
                    if (Double.isNaN(frec.getValue())) {
                        // 数式のキャッシュ結果が文字列の場合、直後の StringRecord に格納される
                        expectingFormulaString = true;
                        formulaStringRow = frec.getRow();
                    } else {
                        appendCellValue(frec.getRow(), formatNumber(frec.getValue()));
                    }
                    break;

                case StringRecord.sid:
                    if (expectingFormulaString) {
                        StringRecord srec = (StringRecord) record;
                        appendCellValue(formulaStringRow, srec.getString());
                        expectingFormulaString = false;
                    }
                    break;

                case BoolErrRecord.sid:
                    BoolErrRecord berec = (BoolErrRecord) record;
                    if (berec.isBoolean()) {
                        appendCellValue(berec.getRow(), berec.getBooleanValue() ? "TRUE" : "FALSE");
                    }
                    break;

                case TextObjectRecord.sid:
                    // 0x01B6: .xls 内の吹き出し・オートシェイプ・テキストボックス・セルコメント本文
                    TextObjectRecord txo = (TextObjectRecord) record;
                    HSSFRichTextString rts = txo.getStr();
                    if (rts != null) {
                        String text = XlsxShapeExtractor.cleanControlWhitespace(rts.getString());
                        if (!text.isEmpty()) {
                            emitDocument(
                                    currentSheetName,
                                    XlsxShapeExtractor.LOCATION_SHAPE,
                                    TYPE_SHAPE,
                                    text);
                        }
                    }
                    break;

                default:
                    break;
            }
        }

        private void handleBof(BOFRecord bof) {
            bofDepth++;
            // 最上位サブストリーム（depth == 1）かつワークブック全体以外の開始でシート切替と判定
            if (bofDepth == 1 && bof.getType() != BOFRecord.TYPE_WORKBOOK) {
                flushPendingRow();
                if (orderedSheets == null) {
                    orderedSheets = BoundSheetRecord.orderByBofPosition(boundSheetRecords);
                }
                sheetIndex++;
                if (sheetIndex >= 0 && sheetIndex < orderedSheets.length) {
                    currentSheetName = orderedSheets[sheetIndex].getSheetname();
                } else {
                    currentSheetName = "Sheet" + (sheetIndex + 1);
                }
            }
        }

        private void appendCellValue(int rowIndex, String rawValue) {
            String cleaned = XlsxShapeExtractor.cleanControlWhitespace(rawValue);
            if (cleaned.isEmpty()) {
                return;
            }
            if (rowIndex != currentRow) {
                flushPendingRow();
                currentRow = rowIndex;
            }
            if (currentRowBuffer.length() > 0) {
                currentRowBuffer.append(' ');
            }
            currentRowBuffer.append(cleaned);
        }

        void flushPendingRow() {
            if (currentRow >= 0 && currentRowBuffer.length() > 0) {
                // POIの行番号は0始まりなのでExcel表示に合わせて1始まりへ変換
                String location = "行 " + (currentRow + 1);
                emitDocument(currentSheetName, location, TYPE_CELL, currentRowBuffer.toString());
                currentRowBuffer.setLength(0);
            }
            currentRow = -1;
        }

        private void emitDocument(String sheetName, String location, String itemType, String text) {
            try {
                addLuceneDocument(writer, filePath, fileName, sheetName, location, itemType, text);
                addedDocs.incrementAndGet();
            } catch (IOException e) {
                logger.warn(".xlsドキュメント登録失敗 [" + fileName + "]: " + e.getMessage());
            }
        }

        private static String formatNumber(double value) {
            if (Double.isNaN(value) || Double.isInfinite(value)) {
                return "";
            }
            if (value == Math.rint(value) && Math.abs(value) < 1e15) {
                return Long.toString((long) value);
            }
            return BigDecimal.valueOf(value).stripTrailingZeros().toPlainString();
        }
    }

    /**
     * 対象ディレクトリを再帰走査し、対象Excelファイルのフィンガープリントを収集する。
     * <p>
     * Windows環境のOneDrive（ファイルオンデマンド）やDFS・ジャンクションでは、
     * JDK 8 / 11 の NIO（Files.walkFileTree / isRegularFile）が再解析ポイントを
     * isOther扱いとしてスキップする場合があるため、java.io.File ベースの
     * 反復走査＋正規パスによる循環防止方式を採用する。
     * </p>
     */
    private void scanDirectory(Path rootDir, final Map<String, FileFingerprint> result) {
        File rootFile = rootDir.toFile();
        if (!rootFile.exists()) {
            return;
        }

        // 単一ファイルが直接指定された場合にも対応
        if (rootFile.isFile()) {
            registerIfTargetExcel(rootFile, result);
            return;
        }

        Deque<File> dirStack = new ArrayDeque<File>();
        Set<String> visitedDirs = new HashSet<String>();
        dirStack.push(rootFile);

        while (!dirStack.isEmpty()) {
            File currentDir = dirStack.pop();
            String dirKey = resolveCanonicalOrAbsolute(currentDir);
            if (!visitedDirs.add(dirKey)) {
                // シンボリックリンク・ジャンクションによる循環参照を防止
                continue;
            }

            File[] children = currentDir.listFiles();
            if (children == null) {
                logger.warn("フォルダ一覧を取得できないためスキップ: " + currentDir.getAbsolutePath());
                continue;
            }

            for (File child : children) {
                try {
                    if (child.isDirectory()) {
                        dirStack.push(child);
                    } else if (child.isFile()) {
                        registerIfTargetExcel(child, result);
                    }
                } catch (Exception e) {
                    logger.warn("ファイル属性取得失敗（スキップ）: " + child + " -> " + e.getMessage());
                }
            }
        }
    }

    /**
     * 対象Excelファイルであればフィンガープリントをマップへ登録する。
     */
    private void registerIfTargetExcel(File file, Map<String, FileFingerprint> result) {
        String name = file.getName();
        if (!isTargetExcelFileName(name)) {
            return;
        }
        String normalizedPath = file.toPath().toAbsolutePath().normalize().toString();
        long lastModified = file.lastModified();
        long size = file.length();
        result.put(normalizedPath, new FileFingerprint(lastModified, size));
    }

    /**
     * 循環検知用の正規パスを取得する（取得失敗時は絶対パスへフォールバック）。
     */
    private static String resolveCanonicalOrAbsolute(File file) {
        try {
            return file.getCanonicalPath().toLowerCase(Locale.ROOT);
        } catch (IOException e) {
            return file.getAbsolutePath().toLowerCase(Locale.ROOT);
        }
    }

    /**
     * ロックファイル（~$）や隠し一時ファイルを除外し、対象Excel拡張子かを判定する。
     */
    private static boolean isTargetExcelFileName(String name) {
        if (name == null || name.isEmpty()) {
            return false;
        }
        if (name.startsWith("~$") || name.startsWith(".")) {
            return false;
        }
        String lower = name.toLowerCase(Locale.ROOT);
        return lower.endsWith(".xlsx") || lower.endsWith(".xlsm") || lower.endsWith(".xls");
    }

    /**
     * ファイル先頭4バイトのマジックナンバーから実際のExcelバイナリ形式を判定する。
     */
    private static ExcelFormat detectExcelFormat(File file) throws IOException {
        byte[] header = new byte[4];
        try (InputStream is = new BufferedInputStream(new FileInputStream(file), 16)) {
            int n = is.read(header);
            if (n < 4) {
                return ExcelFormat.UNKNOWN;
            }
        }
        // ZIP (OOXML .xlsx / .xlsm): 50 4B 03 04
        if (header[0] == 0x50 && header[1] == 0x4B && header[2] == 0x03 && header[3] == 0x04) {
            return ExcelFormat.XLSX_ZIP;
        }
        // OLE2 (BIFF8 .xls): D0 CF 11 E0
        if ((header[0] & 0xFF) == 0xD0
                && (header[1] & 0xFF) == 0xCF
                && (header[2] & 0xFF) == 0x11
                && (header[3] & 0xFF) == 0xE0) {
            return ExcelFormat.XLS_OLE2;
        }
        return ExcelFormat.UNKNOWN;
    }

    /**
     * manifest.dat（UTF-8 TSV形式）を読み込む。
     */
    private void loadManifest(Path manifestPath, Map<String, FileFingerprint> manifest) {
        if (!Files.isRegularFile(manifestPath)) {
            return;
        }
        try (BufferedReader reader = new BufferedReader(
                new InputStreamReader(new FileInputStream(manifestPath.toFile()), StandardCharsets.UTF_8))) {
            String line;
            while ((line = reader.readLine()) != null) {
                if (line.isEmpty() || line.startsWith("#")) {
                    continue;
                }
                String[] parts = line.split("\t");
                if (parts.length == 3) {
                    try {
                        String path = parts[0];
                        long lastModified = Long.parseLong(parts[1]);
                        long fileSize = Long.parseLong(parts[2]);
                        manifest.put(path, new FileFingerprint(lastModified, fileSize));
                    } catch (NumberFormatException ignored) {
                        // 破損行は無視して再インデックス対象にする
                    }
                }
            }
        } catch (IOException e) {
            logger.warn("manifest.dat 読み込み失敗（全件更新へフォールバック）: " + e.getMessage());
            manifest.clear();
        }
    }

    /**
     * manifest.dat を一時ファイル経由で安全に保存する。
     */
    private void saveManifest(Path manifestPath, Map<String, FileFingerprint> manifest) throws IOException {
        Path tmpPath = manifestPath.resolveSibling(MANIFEST_FILE_NAME + ".tmp");
        try (BufferedWriter writer = new BufferedWriter(
                new OutputStreamWriter(new FileOutputStream(tmpPath.toFile()), StandardCharsets.UTF_8))) {
            writer.write("# path\tlastModified\tfileSize");
            writer.newLine();
            for (Map.Entry<String, FileFingerprint> entry : manifest.entrySet()) {
                FileFingerprint fp = entry.getValue();
                writer.write(entry.getKey());
                writer.write('\t');
                writer.write(Long.toString(fp.lastModified));
                writer.write('\t');
                writer.write(Long.toString(fp.fileSize));
                writer.newLine();
            }
        }
        try {
            Files.move(tmpPath, manifestPath, StandardCopyOption.REPLACE_EXISTING, StandardCopyOption.ATOMIC_MOVE);
        } catch (IOException e) {
            // 環境によってATOMIC_MOVE非対応の場合は通常置換へフォールバック
            Files.move(tmpPath, manifestPath, StandardCopyOption.REPLACE_EXISTING);
        }
    }

    private static String safeString(String s) {
        return s == null ? "" : s;
    }

    private static int parseIntOrDefault(String s, int def) {
        try {
            return Integer.parseInt(s);
        } catch (NumberFormatException e) {
            return def;
        }
    }

    private static long parseLongOrDefault(String s, long def) {
        try {
            return Long.parseLong(s);
        } catch (NumberFormatException e) {
            return def;
        }
    }

    private static void printUsage() {
        System.out.println("使用方法: java -cp \"classes;lib/*\" ExcelIncrementalIndexer [オプション]");
        System.out.println("  --target, -t <dir>   検索対象Excelフォルダ（複数回指定可能）");
        System.out.println("  --index,  -i <dir>   インデックス格納フォルダ（既定: index_data）");
        System.out.println("  --threads <num>      並列スレッド数（既定: 2）");
        System.out.println("  --sleep <ms>         1ファイル処理ごとのスリープ時間ms（既定: 10）");
        System.out.println("  --full               差分を無視してインデックスを全再構築");
        System.out.println("  --log <file>         ログ出力先ファイルパス");
    }

    /**
     * コンソールおよびログファイル出力を兼務する軽量ロガー。
     */
    private static final class Logger {
        private final PrintWriter fileWriter;
        private final SimpleDateFormat dateFormat = new SimpleDateFormat("yyyy-MM-dd HH:mm:ss");

        Logger(Path logFile) throws IOException {
            if (logFile != null) {
                Path parent = logFile.toAbsolutePath().getParent();
                if (parent != null) {
                    Files.createDirectories(parent);
                }
                this.fileWriter = new PrintWriter(
                        new BufferedWriter(
                                new OutputStreamWriter(
                                        new FileOutputStream(logFile.toFile(), true),
                                        StandardCharsets.UTF_8)),
                        true);
            } else {
                this.fileWriter = null;
            }
        }

        synchronized void info(String message) {
            write("INFO ", message, null);
        }

        synchronized void warn(String message) {
            write("WARN ", message, null);
        }

        synchronized void error(String message, Throwable t) {
            write("ERROR", message, t);
        }

        private void write(String level, String message, Throwable t) {
            String line = "[" + dateFormat.format(new Date()) + "] [" + level + "] " + message;
            if (fileWriter != null) {
                fileWriter.println(line);
                if (t != null) {
                    t.printStackTrace(fileWriter);
                }
            } else {
                if ("ERROR".equals(level)) {
                    System.err.println(line);
                    if (t != null) {
                        t.printStackTrace(System.err);
                    }
                } else {
                    System.out.println(line);
                }
            }
        }

        synchronized void close() {
            if (fileWriter != null) {
                fileWriter.flush();
                fileWriter.close();
            }
        }
    }
}
