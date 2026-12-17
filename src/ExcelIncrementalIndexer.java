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
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.TreeMap;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.ThreadFactory;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.concurrent.atomic.AtomicLong;
import java.util.function.Consumer;

import org.apache.lucene.analysis.Analyzer;
import org.apache.lucene.document.Document;
import org.apache.lucene.document.Field;
import org.apache.lucene.document.NumericDocValuesField;
import org.apache.lucene.document.SortedDocValuesField;
import org.apache.lucene.document.StoredField;
import org.apache.lucene.document.StringField;
import org.apache.lucene.document.TextField;
import org.apache.lucene.index.IndexWriter;
import org.apache.lucene.index.IndexWriterConfig;
import org.apache.lucene.index.Term;
import org.apache.lucene.store.Directory;
import org.apache.lucene.store.FSDirectory;
import org.apache.lucene.store.LockObtainFailedException;
import org.apache.lucene.util.BytesRef;
import org.apache.poi.EncryptedDocumentException;
import org.apache.poi.hssf.eventusermodel.FormatTrackingHSSFListener;
import org.apache.poi.hssf.eventusermodel.HSSFEventFactory;
import org.apache.poi.hssf.eventusermodel.HSSFListener;
import org.apache.poi.hssf.eventusermodel.HSSFRequest;
import org.apache.poi.hssf.record.ArrayRecord;
import org.apache.poi.hssf.record.BOFRecord;
import org.apache.poi.hssf.record.BoolErrRecord;
import org.apache.poi.hssf.record.BoundSheetRecord;
import org.apache.poi.hssf.record.CellValueRecordInterface;
import org.apache.poi.hssf.record.CommonObjectDataSubRecord;
import org.apache.poi.hssf.record.DateWindow1904Record;
import org.apache.poi.hssf.record.EOFRecord;
import org.apache.poi.hssf.record.ExtendedFormatRecord;
import org.apache.poi.hssf.record.FilePassRecord;
import org.apache.poi.hssf.record.FormulaRecord;
import org.apache.poi.hssf.record.LabelRecord;
import org.apache.poi.hssf.record.LabelSSTRecord;
import org.apache.poi.hssf.record.MulRKRecord;
import org.apache.poi.hssf.record.NumberRecord;
import org.apache.poi.hssf.record.ObjRecord;
import org.apache.poi.hssf.record.RKRecord;
import org.apache.poi.hssf.record.Record;
import org.apache.poi.hssf.record.SharedFormulaRecord;
import org.apache.poi.hssf.record.StringRecord;
import org.apache.poi.hssf.record.SubRecord;
import org.apache.poi.hssf.record.TableRecord;
import org.apache.poi.hssf.record.TextObjectRecord;
import org.apache.poi.hssf.usermodel.HSSFRichTextString;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;

/**
 * バックグラウンド低負荷・差分更新対応のExcel全文インデックス構築エンジン。
 * <p>
 * 主な機能:
 * <ul>
 *   <li>設定ファイル（search4excel.conf）による複数フォルダ指定・除外サブフォルダ／除外ファイル制御</li>
 *   <li>到達確認できた走査対象ルート配下のみを差分削除対象とし、共有盤切断や一時単体フォルダ指定時の誤削除を防止</li>
 *   <li>.xlsx / .xlsm: JDK標準 ZipFile + StAX による単一オープン抽出（日付書式・列座標・吹き出し・グラフ・SmartArt・コメント）</li>
 *   <li>.xls: Apache POI HSSFEventFactory + FormatTrackingHSSFListener によるイベント駆動抽出（数式文字列・日付・コメント種別対応）</li>
 *   <li>セル内改行・全角スペース吸収用の圧縮検索フィールド（content_compact）とファイル名検索対応</li>
 * </ul>
 * </p>
 */
public class ExcelIncrementalIndexer {

    /** Luceneフィールド名定義（検索クライアントと共通） */
    public static final String FIELD_FILE_PATH = "file_path";
    public static final String FIELD_DIR_PATH = "dir_path";
    public static final String FIELD_DIR_PREFIX = "dir_prefix";
    public static final String FIELD_DIR_SEG = "dir_seg";
    public static final String FIELD_FILE_NAME = "file_name";
    public static final String FIELD_SHEET_NAME = "sheet_name";
    public static final String FIELD_LOCATION = "location";
    public static final String FIELD_ROW_NUM = "row_num";
    public static final String FIELD_COL_MAP = "col_map";
    public static final String FIELD_ITEM_TYPE = "item_type";
    public static final String FIELD_CONTENT = "content";
    public static final String FIELD_CONTENT_COMPACT = "content_compact";

    /** ソート・FILE単位AND用DocValuesフィールド名 */
    public static final String SORT_DIR = "sort_dir";
    public static final String SORT_FILE = "sort_file";
    public static final String SORT_SHEET = "sort_sheet";
    public static final String SORT_ORDER = "sort_order";
    public static final String DV_FILE_PATH = "dv_file_path";

    /** インデックススキーマバージョン（構造・圧縮形式変更時にインクリメントし自動全量再構築をトリガー） */
    public static final int INDEX_SCHEMA_VERSION = 4;

    /** manifest.dat のスキーマバージョンヘッダ接頭辞 */
    private static final String SCHEMA_HEADER_PREFIX = "# schema_version=";

    /** 部分失敗ファイルの再試行＆削除検知用センチネルフィンガープリント（lastModified=-1, fileSize=-1） */
    private static final FileFingerprint RETRY_FINGERPRINT = new FileFingerprint(-1L, -1L);

    /** アイテム種別コード */
    public static final String TYPE_CELL = XlsxShapeExtractor.TYPE_CELL;
    public static final String TYPE_SHAPE = XlsxShapeExtractor.TYPE_SHAPE;
    public static final String TYPE_COMMENT = XlsxShapeExtractor.TYPE_COMMENT;
    public static final String TYPE_FILE = XlsxShapeExtractor.TYPE_FILE;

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

    /** 1セル/1行あたりの最大インデックス文字数 */
    private static final int MAX_CONTENT_LENGTH = XlsxShapeExtractor.MAX_CONTENT_LENGTH;

    /** SortedDocValuesキーの安全上限文字数（Lucene 32KB制限対策） */
    private static final int MAX_SORT_KEY_CHARS = 512;

    private final List<Path> targetDirs;
    private final List<String> excludeDirs;
    private final List<String> excludeFiles;
    private final Path indexDir;
    private final int threadCount;
    private final long sleepMs;
    private final boolean fullRebuild;
    private final boolean partialTargetOverride;
    private final Logger logger;

    private final Object commitLock = new Object();

    /** 暗号化ファイル検知用の内部専用例外 */
    private static final class EncryptedWorkbookSignal extends RuntimeException {
        private static final long serialVersionUID = 1L;

        EncryptedWorkbookSignal(String message) {
            super(message);
        }
    }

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
     * 走査完了したルート範囲（安全な差分削除の判定境界）。
     */
    private static final class ScannedRoot {
        final String normalizedKey;
        final boolean isSingleFile;

        ScannedRoot(String normalizedKey, boolean isSingleFile) {
            this.normalizedKey = normalizedKey;
            this.isSingleFile = isSingleFile;
        }

        boolean contains(String filePath) {
            String fileKey = AppConfig.normalizePathKey(filePath);
            if (isSingleFile) {
                return fileKey.equals(normalizedKey);
            }
            return fileKey.equals(normalizedKey) || fileKey.startsWith(normalizedKey + "/");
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

    /**
     * 実行統計情報（テストおよびログ出力用）。
     */
    public static final class RunSummary {
        public final int discoveredFiles;
        public final int successFiles;
        public final int partialErrorFiles;
        public final int errorFiles;
        public final int deletedFiles;
        public final long addedDocs;
        public final boolean usedCreateMode;
        public final boolean schemaRebuildTriggered;

        public RunSummary(
                int discoveredFiles,
                int successFiles,
                int partialErrorFiles,
                int errorFiles,
                int deletedFiles,
                long addedDocs,
                boolean usedCreateMode,
                boolean schemaRebuildTriggered) {
            this.discoveredFiles = discoveredFiles;
            this.successFiles = successFiles;
            this.partialErrorFiles = partialErrorFiles;
            this.errorFiles = errorFiles;
            this.deletedFiles = deletedFiles;
            this.addedDocs = addedDocs;
            this.usedCreateMode = usedCreateMode;
            this.schemaRebuildTriggered = schemaRebuildTriggered;
        }
    }

    /**
     * 1ファイルのインデックス処理結果。
     */
    private static final class SingleFileResult {
        final long addedDocs;
        final boolean partialFailure;

        SingleFileResult(long addedDocs, boolean partialFailure) {
            this.addedDocs = addedDocs;
            this.partialFailure = partialFailure;
        }
    }

    /**
     * manifest.dat の読込結果（スキーマバージョン＋フィンガープリント）。
     */
    private static final class ManifestData {
        int schemaVersion = 0;
        boolean existed = false;
    }

    public ExcelIncrementalIndexer(
            List<Path> targetDirs,
            List<String> excludeDirs,
            List<String> excludeFiles,
            Path indexDir,
            int threadCount,
            long sleepMs,
            boolean fullRebuild,
            boolean partialTargetOverride,
            Logger logger) {
        this.targetDirs = targetDirs;
        this.excludeDirs = excludeDirs;
        this.excludeFiles = excludeFiles;
        this.indexDir = indexDir;
        this.threadCount = Math.max(1, threadCount);
        this.sleepMs = Math.max(0L, sleepMs);
        this.fullRebuild = fullRebuild;
        this.partialTargetOverride = partialTargetOverride;
        this.logger = logger;
    }

    public static void main(String[] args) {
        Path configPath = Paths.get(AppConfig.DEFAULT_MAIN_CONFIG);
        List<Path> cliTargetDirs = new ArrayList<Path>();
        List<String> cliExcludeDirs = new ArrayList<String>();
        List<String> cliExcludeFiles = new ArrayList<String>();
        Path cliIndexDir = null;
        Integer cliThreads = null;
        Long cliSleepMs = null;
        boolean fullRebuild = false;
        Path logFile = null;

        for (int i = 0; i < args.length; i++) {
            String arg = args[i];
            if ("--config".equals(arg) || "-c".equals(arg)) {
                if (i + 1 < args.length) {
                    configPath = Paths.get(args[++i]);
                }
            } else if ("--target".equals(arg) || "-t".equals(arg)) {
                if (i + 1 < args.length) {
                    cliTargetDirs.add(Paths.get(args[++i]));
                }
            } else if ("--exclude-dir".equals(arg) || "-xd".equals(arg)) {
                if (i + 1 < args.length) {
                    cliExcludeDirs.add(args[++i]);
                }
            } else if ("--exclude-file".equals(arg) || "-xf".equals(arg)) {
                if (i + 1 < args.length) {
                    cliExcludeFiles.add(args[++i]);
                }
            } else if ("--index".equals(arg) || "-i".equals(arg)) {
                if (i + 1 < args.length) {
                    cliIndexDir = Paths.get(args[++i]);
                }
            } else if ("--threads".equals(arg)) {
                if (i + 1 < args.length) {
                    cliThreads = Integer.valueOf(parseIntOrDefault(args[++i], DEFAULT_THREADS));
                }
            } else if ("--sleep".equals(arg)) {
                if (i + 1 < args.length) {
                    cliSleepMs = Long.valueOf(parseLongOrDefault(args[++i], DEFAULT_SLEEP_MS));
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
                cliTargetDirs.add(Paths.get(arg));
            } else {
                System.err.println("[警告] 不明なオプションのため無視します: " + arg);
            }
        }

        Logger logger = null;
        try {
            logger = new Logger(logFile);
            AppConfig config = AppConfig.loadIfExists(configPath);
            if (config.exists()) {
                logger.info("設定ファイルを読み込みました: " + configPath.toAbsolutePath());
            }

            List<Path> targetDirs = new ArrayList<Path>();
            boolean partialOverride = !cliTargetDirs.isEmpty();
            if (partialOverride) {
                targetDirs.addAll(cliTargetDirs);
            } else {
                for (String dirStr : config.getList("indexer.target.dir")) {
                    targetDirs.add(Paths.get(dirStr));
                }
            }

            if (targetDirs.isEmpty()) {
                logger.error("対象フォルダが指定されていません。search4excel.conf または --target で指定してください。", null);
                printUsage();
                System.exit(1);
                return;
            }

            List<String> excludeDirs = new ArrayList<String>(config.getList("indexer.exclude.dir"));
            excludeDirs.addAll(cliExcludeDirs);

            List<String> excludeFiles = new ArrayList<String>(config.getList("indexer.exclude.file"));
            excludeFiles.addAll(cliExcludeFiles);

            Path indexDir = cliIndexDir != null
                    ? cliIndexDir
                    : config.resolvePath(config.getString("indexer.index.dir", "index_data"));
            int threads = cliThreads != null
                    ? cliThreads.intValue()
                    : config.getInt("indexer.threads", DEFAULT_THREADS);
            long sleepMs = cliSleepMs != null
                    ? cliSleepMs.longValue()
                    : config.getLong("indexer.sleep.ms", DEFAULT_SLEEP_MS);

            ExcelIncrementalIndexer indexer = new ExcelIncrementalIndexer(
                    targetDirs, excludeDirs, excludeFiles, indexDir, threads, sleepMs,
                    fullRebuild, partialOverride, logger);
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
     * 差分インデックス構築のメイン処理を実行し、統計情報を返す。
     */
    public RunSummary run() throws IOException {
        long startTime = System.currentTimeMillis();
        Files.createDirectories(indexDir);
        Path manifestPath = indexDir.resolve(MANIFEST_FILE_NAME);

        // 0. 既存マニフェストおよびスキーマバージョンを確認
        final Map<String, FileFingerprint> manifest = new ConcurrentHashMap<String, FileFingerprint>();
        ManifestData manifestMeta = loadManifest(manifestPath, manifest);
        boolean hasExistingLuceneSegments = hasLuceneSegments(indexDir);
        boolean schemaMismatch = false;
        if (manifestMeta.existed && manifestMeta.schemaVersion != INDEX_SCHEMA_VERSION) {
            schemaMismatch = true;
        } else if (!manifestMeta.existed && hasExistingLuceneSegments) {
            schemaMismatch = true;
        }

        boolean effectiveFullRebuild = fullRebuild || schemaMismatch;
        boolean recreateWholeIndex = effectiveFullRebuild && !partialTargetOverride;

        logger.info("==================================================");
        logger.info("Excel 差分インデックス構築を開始します");
        logger.info("対象フォルダ: " + targetDirs);
        if (!excludeDirs.isEmpty()) {
            logger.info("除外フォルダ: " + excludeDirs);
        }
        if (!excludeFiles.isEmpty()) {
            logger.info("除外ファイル: " + excludeFiles);
        }
        logger.info("インデックス保存先: " + indexDir.toAbsolutePath());
        logger.info("設定: スレッド数=" + threadCount + ", スリープ=" + sleepMs + "ms, 全再構築=" + effectiveFullRebuild);
        if (schemaMismatch) {
            logger.info("インデックスのスキーマバージョン変更を検知しました（旧: v"
                    + manifestMeta.schemaVersion + " → 新: v" + INDEX_SCHEMA_VERSION
                    + "）。自動的に全量再構築モードへ切り替えます。");
        }

        // 1. 対象ディレクトリを走査し、到達できたルートおよび完全走査できたルートを記録する
        final Map<String, FileFingerprint> discoveredFiles = new ConcurrentHashMap<String, FileFingerprint>();
        final List<ScannedRoot> configuredRoots = new ArrayList<ScannedRoot>();
        final List<ScannedRoot> scannedRoots = new ArrayList<ScannedRoot>();
        int unreachableRoots = 0;
        int partialScanFailures = 0;

        for (Path dir : targetDirs) {
            File rootFile = dir.toFile();
            String rootKey = AppConfig.normalizePathKey(rootFile.toPath().toAbsolutePath().normalize().toString());
            boolean rootIsFile = rootFile.exists() && rootFile.isFile();
            configuredRoots.add(new ScannedRoot(rootKey, rootIsFile));

            if (!rootFile.exists()) {
                logger.warn("対象フォルダへ到達できません（既存インデックスは保護します）: " + dir.toAbsolutePath());
                unreachableRoots++;
                continue;
            }
            if (rootFile.isDirectory() && rootFile.listFiles() == null) {
                logger.warn("対象フォルダの一覧取得に失敗しました（既存インデックスは保護します）: " + dir.toAbsolutePath());
                unreachableRoots++;
                continue;
            }
            boolean scannedCleanly = scanDirectory(dir, discoveredFiles);
            if (scannedCleanly) {
                scannedRoots.add(new ScannedRoot(rootKey, rootIsFile));
            } else {
                partialScanFailures++;
                logger.warn("一部サブフォルダの読取に失敗したため、このルートの自動削除および全削除初期化を抑制します: "
                        + dir.toAbsolutePath());
            }
        }

        logger.info("対象Excelファイル検出数: " + discoveredFiles.size() + " 件");

        // すべての対象フォルダが未到達の場合（ネットワーク切断等）、インデックスを絶対に初期化・削除しない
        if (scannedRoots.isEmpty() && discoveredFiles.isEmpty() && (unreachableRoots > 0 || partialScanFailures > 0)) {
            logger.warn("到達可能な対象フォルダが1件も存在しないため、既存インデックスを保持したまま終了します。");
            return new RunSummary(0, 0, 0, 0, 0, 0L, false, schemaMismatch);
        }

        // 未到達ルートまたは一部サブフォルダ読取失敗がある場合、OpenMode.CREATE による全削除初期化を絶対に実行しない
        if (recreateWholeIndex && (unreachableRoots > 0 || partialScanFailures > 0)) {
            if (schemaMismatch && !fullRebuild) {
                logger.warn("対象フォルダに未到達または一部読取失敗があるため、スキーマ更新に伴う全量再構築を中止します（既存インデックスを保護しました）。");
                return new RunSummary(discoveredFiles.size(), 0, 0, 0, 0, 0L, false, true);
            }
            logger.warn("未到達フォルダまたは一部サブフォルダ読取失敗が存在するため、OpenMode.CREATE による全削除初期化を中止し、到達分のみの再構築へ切り替えます。");
            recreateWholeIndex = false;
        }

        // スキーマ不一致かつ OpenMode.CREATE で全再構築していない場合は旧バージョン番号を保持し、
        // 次回全ルート到達時に自動全量再構築が確実に発動するようにする
        final int schemaVersionToSave;
        if (recreateWholeIndex || (!manifestMeta.existed && !hasExistingLuceneSegments)) {
            schemaVersionToSave = INDEX_SCHEMA_VERSION;
        } else if (schemaMismatch) {
            schemaVersionToSave = manifestMeta.schemaVersion;
        } else {
            schemaVersionToSave = INDEX_SCHEMA_VERSION;
        }

        if (recreateWholeIndex) {
            manifest.clear();
            logger.info("全再構築モード（OpenMode.CREATE）でインデックスを初期化します");
        } else {
            logger.info("既存マニフェスト読込完了: " + manifest.size() + " 件 (schema v" + manifestMeta.schemaVersion + ")");
        }

        // 2. 差分判定（新規・更新対象と、安全削除条件を満たす削除対象を抽出）
        final List<String> filesToIndex = new ArrayList<String>();
        for (Map.Entry<String, FileFingerprint> entry : discoveredFiles.entrySet()) {
            String pathStr = entry.getKey();
            FileFingerprint currentFp = entry.getValue();
            FileFingerprint oldFp = manifest.get(pathStr);
            if (effectiveFullRebuild || !currentFp.matches(oldFp)) {
                filesToIndex.add(pathStr);
            }
        }

        final List<String> filesToDelete = new ArrayList<String>();
        if (!recreateWholeIndex) {
            Set<String> currentKeys = discoveredFiles.keySet();
            boolean allowRemovedConfigRootCleanup =
                    !partialTargetOverride && unreachableRoots == 0 && partialScanFailures == 0;
            for (String oldPath : manifest.keySet()) {
                if (currentKeys.contains(oldPath)) {
                    continue;
                }
                if (isUnderAnyScannedRoot(oldPath, scannedRoots)) {
                    filesToDelete.add(oldPath);
                } else if (allowRemovedConfigRootCleanup && !isUnderAnyScannedRoot(oldPath, configuredRoots)) {
                    // 設定ファイルから意図的に外されたルートの旧インデックスをクリーンアップ
                    filesToDelete.add(oldPath);
                }
            }
        }

        logger.info("差分判定結果: 新規/更新=" + filesToIndex.size()
                + " 件, 削除=" + filesToDelete.size()
                + " 件, 変更なし=" + (discoveredFiles.size() - filesToIndex.size()) + " 件");

        if (!recreateWholeIndex && filesToIndex.isEmpty() && filesToDelete.isEmpty()) {
            logger.info("更新対象がないため処理を終了します。");
            return new RunSummary(discoveredFiles.size(), 0, 0, 0, 0, 0L, false, schemaMismatch);
        }

        // 3. Lucene IndexWriter をオープン（多重起動時はロック例外で安全スキップ）
        Directory luceneDir = FSDirectory.open(indexDir);
        Analyzer analyzer = new JapaneseExcelAnalyzer();
        IndexWriterConfig config = new IndexWriterConfig(analyzer);
        config.setRAMBufferSizeMB(LUCENE_RAM_BUFFER_MB);
        config.setOpenMode(recreateWholeIndex
                ? IndexWriterConfig.OpenMode.CREATE
                : IndexWriterConfig.OpenMode.CREATE_OR_APPEND);

        IndexWriter writer = null;
        try {
            try {
                writer = new IndexWriter(luceneDir, config);
            } catch (LockObtainFailedException e) {
                logger.warn("別のインデックス更新プロセスが実行中のため、今回の実行をスキップします。");
                return new RunSummary(discoveredFiles.size(), 0, 0, 0, 0, 0L, false, schemaMismatch);
            }

            // 4. 削除・新規除外・設定外れルートのドキュメントを除去
            if (!filesToDelete.isEmpty()) {
                for (String deletedPath : filesToDelete) {
                    writer.deleteDocuments(new Term(FIELD_FILE_PATH, deletedPath));
                    manifest.remove(deletedPath);
                }
                logger.info("削除／除外済みファイルのインデックスを除去しました: " + filesToDelete.size() + " 件");
            }

            // 5. 低優先度スレッドプールで新規・更新ファイルを並列抽出＆インデックス登録
            final AtomicInteger processedCount = new AtomicInteger(0);
            final AtomicInteger successCount = new AtomicInteger(0);
            final AtomicInteger partialErrorCount = new AtomicInteger(0);
            final AtomicInteger errorCount = new AtomicInteger(0);
            final AtomicLong totalDocsAdded = new AtomicLong(0);
            final int totalTargets = filesToIndex.size();
            final IndexWriter activeWriter = writer;

            ExecutorService executor = Executors.newFixedThreadPool(threadCount, new ThreadFactory() {
                private final AtomicInteger seq = new AtomicInteger(1);

                @Override
                public Thread newThread(Runnable r) {
                    Thread t = new Thread(r, "excel-indexer-" + seq.getAndIncrement());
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
                                SingleFileResult res = indexSingleFile(activeWriter, filePathStr);
                                if (res.addedDocs < 0) {
                                    errorCount.incrementAndGet();
                                } else if (res.partialFailure) {
                                    // セル・ファイル名のインデックスを保持しつつ、次回再試行＆削除検知用に -1,-1 で登録
                                    partialErrorCount.incrementAndGet();
                                    totalDocsAdded.addAndGet(res.addedDocs);
                                    manifest.put(filePathStr, RETRY_FINGERPRINT);
                                } else {
                                    manifest.put(filePathStr, fp);
                                    successCount.incrementAndGet();
                                    totalDocsAdded.addAndGet(res.addedDocs);
                                }
                            } catch (Throwable t) {
                                errorCount.incrementAndGet();
                                logger.warn("ファイル処理失敗（次回再試行対象）: " + filePathStr + " -> " + t.getMessage());
                                try {
                                    activeWriter.deleteDocuments(new Term(FIELD_FILE_PATH, filePathStr));
                                    manifest.remove(filePathStr);
                                } catch (IOException ignored) {
                                    // 無視
                                }
                            } finally {
                                int done = processedCount.incrementAndGet();
                                if (done % CHECKPOINT_INTERVAL == 0) {
                                    checkpoint(activeWriter, manifestPath, manifest, schemaVersionToSave, done, totalTargets);
                                }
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

            // 6. 最終コミットとマニフェスト保存
            synchronized (commitLock) {
                writer.commit();
                saveManifest(manifestPath, manifest, schemaVersionToSave);
            }

            long elapsedSec = (System.currentTimeMillis() - startTime) / 1000L;
            logger.info("インデックス構築完了: 成功=" + successCount.get()
                    + " 件, 部分失敗=" + partialErrorCount.get()
                    + " 件, 失敗=" + errorCount.get()
                    + " 件, 登録レコード=" + totalDocsAdded.get()
                    + " 件, 所要時間=" + elapsedSec + " 秒");

            return new RunSummary(
                    discoveredFiles.size(),
                    successCount.get(),
                    partialErrorCount.get(),
                    errorCount.get(),
                    filesToDelete.size(),
                    totalDocsAdded.get(),
                    recreateWholeIndex,
                    schemaMismatch);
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

    private static boolean hasLuceneSegments(Path dir) {
        File[] files = dir.toFile().listFiles();
        if (files == null) {
            return false;
        }
        for (File f : files) {
            if (f.isFile() && f.getName().startsWith("segments_")) {
                return true;
            }
        }
        return false;
    }

    private static boolean isUnderAnyScannedRoot(String pathStr, List<ScannedRoot> roots) {
        for (ScannedRoot root : roots) {
            if (root.contains(pathStr)) {
                return true;
            }
        }
        return false;
    }

    private void checkpoint(
            IndexWriter writer,
            Path manifestPath,
            Map<String, FileFingerprint> manifest,
            int schemaVersionToSave,
            int done,
            int total) {
        synchronized (commitLock) {
            try {
                writer.commit();
                saveManifest(manifestPath, manifest, schemaVersionToSave);
                logger.info("途中コミット完了: " + done + " / " + total + " ファイル");
            } catch (IOException e) {
                logger.warn("途中コミットに失敗しました: " + e.getMessage());
            }
        }
    }

    /**
     * 1ファイルのExcel（.xlsx / .xlsm / .xls）を解析し、Luceneへ登録する。
     */
    private SingleFileResult indexSingleFile(final IndexWriter writer, final String filePathStr) throws IOException {
        File file = new File(filePathStr);
        if (!file.isFile() || !file.canRead() || file.length() == 0L) {
            logger.warn("読み取り不可または空ファイルのためスキップ: " + filePathStr);
            return new SingleFileResult(-1L, false);
        }

        final String fileName = file.getName();
        final String dirPath = file.getParent() != null ? file.getParent() : "";

        ExcelFormat format = detectExcelFormat(file);
        if (format == ExcelFormat.UNKNOWN) {
            logger.warn("Excel形式ではないファイルをスキップ（拡張子偽装等）: " + filePathStr);
            writer.deleteDocuments(new Term(FIELD_FILE_PATH, filePathStr));
            return new SingleFileResult(0L, false);
        }

        final AtomicLong addedDocs = new AtomicLong(0L);
        final boolean[] oldDeleted = new boolean[] { false };
        boolean partialFailure = false;

        if (format == ExcelFormat.XLSX_ZIP) {
            partialFailure = indexXlsxFile(file, filePathStr, dirPath, fileName, writer, oldDeleted, addedDocs);
        } else {
            partialFailure = indexXlsFile(file, filePathStr, dirPath, fileName, writer, oldDeleted, addedDocs);
        }

        // ファイル名自体を検索可能ドキュメント（種別: FILE）として登録
        ensureOldDeleted(writer, filePathStr, oldDeleted);
        addLuceneDocument(
                writer,
                filePathStr,
                dirPath,
                fileName,
                "",
                XlsxShapeExtractor.LOCATION_FILE_NAME,
                0,
                "",
                TYPE_FILE,
                fileName,
                XlsxShapeExtractor.buildCompactTextWithDateVariants(fileName),
                0L);
        addedDocs.incrementAndGet();

        return new SingleFileResult(addedDocs.get(), partialFailure);
    }

    /**
     * .xlsx / .xlsm ファイルをJDK標準 ZipFile + StAX で単一オープン・ストリーミング抽出する。
     *
     * @return 附属XML（図形・グラフ・コメント等）の一部破損があった場合 true
     */
    private boolean indexXlsxFile(
            File file,
            final String filePathStr,
            final String dirPath,
            final String fileName,
            final IndexWriter writer,
            final boolean[] oldDeleted,
            final AtomicLong addedDocs) throws IOException {
        final AtomicLong shapeSeq = new AtomicLong(0L);
        final AtomicLong commentSeq = new AtomicLong(0L);
        final IOException[] writeError = new IOException[] { null };
        final boolean[] hasAuxError = new boolean[] { false };

        XlsxShapeExtractor.extractWorkbook(file, new Consumer<XlsxShapeExtractor.ExtractedItem>() {
            @Override
            public void accept(XlsxShapeExtractor.ExtractedItem item) {
                if (writeError[0] != null) {
                    return;
                }
                try {
                    ensureOldDeleted(writer, filePathStr, oldDeleted);
                    long order;
                    if (TYPE_CELL.equals(item.getItemType())) {
                        order = item.getRowNumber();
                    } else if (TYPE_SHAPE.equals(item.getItemType())) {
                        order = 2_000_000L + shapeSeq.incrementAndGet();
                    } else {
                        order = 3_000_000L + commentSeq.incrementAndGet();
                    }
                    addLuceneDocument(
                            writer,
                            filePathStr,
                            dirPath,
                            fileName,
                            item.getSheetName(),
                            item.getLocation(),
                            item.getRowNumber(),
                            item.getColMap(),
                            item.getItemType(),
                            item.getContent(),
                            item.getCompactContent(),
                            order);
                    addedDocs.incrementAndGet();
                } catch (IOException ioe) {
                    writeError[0] = ioe;
                }
            }
        }, new Consumer<String>() {
            @Override
            public void accept(String auxErrMsg) {
                hasAuxError[0] = true;
                logger.warn("附属XML破損（セル・ファイル名は保持・部分失敗扱い）: " + filePathStr + " -> " + auxErrMsg);
            }
        });

        if (writeError[0] != null) {
            throw writeError[0];
        }
        return hasAuxError[0];
    }

    /**
     * .xls（バイナリBIFF8形式）をPOI HSSFEventFactory + FormatTrackingHSSFListener で抽出する。
     * 暗号化ファイル（EncryptedPackage / FilePassRecord）は警告ログのみ出力してファイル名登録で正常完了させる。
     * 共有文字列（SST）は POI のふりがな長誤読を避けるため XlsWorkbookStream で独自に読み取る。
     *
     * @return 共有文字列の一部が読み取れなかった場合 true（部分失敗）
     */
    private boolean indexXlsFile(
            File file,
            final String filePathStr,
            final String dirPath,
            final String fileName,
            final IndexWriter writer,
            final boolean[] oldDeleted,
            final AtomicLong addedDocs) throws IOException {
        try (POIFSFileSystem fs = new POIFSFileSystem(file, true)) {
            // パスワード暗号化された .xlsx は OLE2 コンテナ内に EncryptedPackage エントリを持つ
            if (fs.getRoot().hasEntry("EncryptedPackage")) {
                logger.warn("暗号化Excelファイルのため本文抽出をスキップ（ファイル名のみ登録）: " + filePathStr);
                return false;
            }

            ensureOldDeleted(writer, filePathStr, oldDeleted);

            XlsEventIndexListener listener = new XlsEventIndexListener(
                    writer, filePathStr, dirPath, fileName, addedDocs);
            FormatTrackingHSSFListener formatListener = new FormatTrackingHSSFListener(listener);
            listener.setFormatListener(formatListener);

            HSSFRequest request = new HSSFRequest();
            request.addListenerForAllRecords(formatListener);

            HSSFEventFactory factory = new HSSFEventFactory();
            String entryName = HSSFWorkbook.getWorkbookDirEntryName(fs.getRoot());
            try (XlsWorkbookStream workbookStream =
                    new XlsWorkbookStream(fs.getRoot().createDocumentInputStream(entryName))) {
                listener.setSharedStrings(workbookStream.getStrings());
                factory.processEvents(request, workbookStream);
                listener.flushPendingRow();
                listener.rethrowIfError();
                if (workbookStream.getSstError() != null) {
                    logger.warn("共有文字列の一部が読取不可（読取済み分は保持・部分失敗扱い）: "
                            + filePathStr + " -> " + workbookStream.getSstError());
                    return true;
                }
            }
        } catch (EncryptedWorkbookSignal | EncryptedDocumentException encEx) {
            logger.warn("暗号化Excelファイルのため本文抽出をスキップ（ファイル名のみ登録）: " + filePathStr);
        }
        return false;
    }

    private static void ensureOldDeleted(IndexWriter writer, String filePathStr, boolean[] oldDeleted)
            throws IOException {
        if (!oldDeleted[0]) {
            writer.deleteDocuments(new Term(FIELD_FILE_PATH, filePathStr));
            oldDeleted[0] = true;
        }
    }

    /**
     * Luceneドキュメント（通常検索・圧縮検索・フォルダ絞り込み・ソート・列座標情報付き）を作成し登録する。
     */
    private static void addLuceneDocument(
            IndexWriter writer,
            String filePath,
            String dirPath,
            String fileName,
            String sheetName,
            String location,
            int rowNumber,
            String colMap,
            String itemType,
            String content,
            String compactContent,
            long sortOrder) throws IOException {
        String trimmed = content;
        if (trimmed.length() > MAX_CONTENT_LENGTH) {
            trimmed = trimmed.substring(0, MAX_CONTENT_LENGTH);
        }
        String trimmedCompact = compactContent == null ? "" : compactContent;
        if (trimmedCompact.length() > MAX_CONTENT_LENGTH) {
            trimmedCompact = trimmedCompact.substring(0, MAX_CONTENT_LENGTH);
        }

        String safeDir = safeString(dirPath);
        String safeFile = safeString(fileName);
        String safeSheet = safeString(sheetName);
        String dirPrefixKey = AppConfig.toDirPrefixKey(safeDir);

        Document doc = new Document();
        doc.add(new StringField(FIELD_FILE_PATH, filePath, Field.Store.YES));
        doc.add(new StoredField(FIELD_DIR_PATH, safeDir));
        doc.add(new StringField(FIELD_DIR_PREFIX, dirPrefixKey, Field.Store.NO));

        if (!dirPrefixKey.isEmpty()) {
            String[] segments = dirPrefixKey.split("/");
            for (String seg : segments) {
                if (!seg.isEmpty() && !seg.endsWith(":")) {
                    doc.add(new StringField(FIELD_DIR_SEG, seg, Field.Store.NO));
                }
            }
        }

        doc.add(new StringField(FIELD_FILE_NAME, safeFile, Field.Store.YES));
        doc.add(new StringField(FIELD_SHEET_NAME, safeSheet, Field.Store.YES));
        doc.add(new StringField(FIELD_LOCATION, safeString(location), Field.Store.YES));
        if (rowNumber > 0) {
            doc.add(new StoredField(FIELD_ROW_NUM, Integer.toString(rowNumber)));
        }
        if (colMap != null && !colMap.isEmpty()) {
            doc.add(new StoredField(FIELD_COL_MAP, colMap));
        }
        doc.add(new StringField(FIELD_ITEM_TYPE, safeString(itemType), Field.Store.YES));
        doc.add(new TextField(FIELD_CONTENT, trimmed, Field.Store.YES));
        if (!trimmedCompact.isEmpty()) {
            // セル内改行・全角スペース吸収用の圧縮インデックスフィールド（保存不要）
            doc.add(new TextField(FIELD_CONTENT_COMPACT, trimmedCompact, Field.Store.NO));
        }

        // フォルダ → ファイル名 → シート名 → 行/オブジェクト順ソートおよびFILE単位AND高速収集用 DocValues
        doc.add(new SortedDocValuesField(SORT_DIR, toSortBytes(dirPrefixKey)));
        doc.add(new SortedDocValuesField(SORT_FILE, toSortBytes(safeFile.toLowerCase(Locale.ROOT))));
        doc.add(new SortedDocValuesField(SORT_SHEET, toSortBytes(safeSheet.toLowerCase(Locale.ROOT))));
        doc.add(new NumericDocValuesField(SORT_ORDER, sortOrder));
        doc.add(new SortedDocValuesField(DV_FILE_PATH, new BytesRef(filePath)));

        writer.addDocument(doc);
    }

    private static BytesRef toSortBytes(String key) {
        if (key == null) {
            return new BytesRef("");
        }
        if (key.length() > MAX_SORT_KEY_CHARS) {
            return new BytesRef(key.substring(0, MAX_SORT_KEY_CHARS));
        }
        return new BytesRef(key);
    }

    /**
     * .xls（BIFF8）用のイベント駆動レコードリスナー。
     * 数式文字列（hasCachedResultString）、日付書式、列座標、コメント/図形種別、暗号化検知に対応する。
     */
    private static final class XlsEventIndexListener implements HSSFListener {
        private final IndexWriter writer;
        private final String filePath;
        private final String dirPath;
        private final String fileName;
        private final AtomicLong addedDocs;

        private FormatTrackingHSSFListener formatListener;
        private final List<Integer> xfFormatIndices = new ArrayList<Integer>();
        private boolean use1904DateWindowing = false;

        private final List<BoundSheetRecord> boundSheetRecords = new ArrayList<BoundSheetRecord>();
        private BoundSheetRecord[] orderedSheets = null;
        private List<String> sharedStrings = new ArrayList<String>();

        private int bofDepth = 0;
        private int sheetIndex = -1;
        private String currentSheetName = "";

        private int currentRow = -1;
        private final TreeMap<Integer, String> currentRowCells = new TreeMap<Integer, String>();
        private long shapeSeq = 0L;
        private long commentSeq = 0L;

        private boolean expectingFormulaString = false;
        private int formulaStringRow = -1;
        private int formulaStringCol = 0;
        private boolean nextTextObjectIsComment = false;
        private IOException writeError = null;

        XlsEventIndexListener(
                IndexWriter writer,
                String filePath,
                String dirPath,
                String fileName,
                AtomicLong addedDocs) {
            this.writer = writer;
            this.filePath = filePath;
            this.dirPath = dirPath;
            this.fileName = fileName;
            this.addedDocs = addedDocs;
        }

        void setSharedStrings(List<String> sharedStrings) {
            this.sharedStrings = sharedStrings;
        }

        void setFormatListener(FormatTrackingHSSFListener formatListener) {
            this.formatListener = formatListener;
        }

        void rethrowIfError() throws IOException {
            if (writeError != null) {
                throw writeError;
            }
        }

        @Override
        public void processRecord(Record record) {
            if (writeError != null) {
                return;
            }
            short sid = record.getSid();

            // FormulaRecord と StringRecord の間に ArrayRecord / SharedFormulaRecord / TableRecord が
            // 挟まる場合があるため、これらの中間レコードでは expectingFormulaString を解除しない
            if (expectingFormulaString
                    && sid != StringRecord.sid
                    && sid != SharedFormulaRecord.sid
                    && sid != ArrayRecord.sid
                    && sid != TableRecord.sid) {
                expectingFormulaString = false;
            }

            switch (sid) {
                case FilePassRecord.sid:
                    throw new EncryptedWorkbookSignal("FilePassRecord検出");

                case DateWindow1904Record.sid:
                    DateWindow1904Record d1904 = (DateWindow1904Record) record;
                    use1904DateWindowing = (d1904.getWindowing() == 1);
                    break;

                case ExtendedFormatRecord.sid:
                    ExtendedFormatRecord xf = (ExtendedFormatRecord) record;
                    xfFormatIndices.add(Integer.valueOf(xf.getFormatIndex() & 0xFFFF));
                    break;

                case BoundSheetRecord.sid:
                    boundSheetRecords.add((BoundSheetRecord) record);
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
                    LabelSSTRecord lrec = (LabelSSTRecord) record;
                    int sstIndex = lrec.getSSTIndex();
                    if (sstIndex >= 0 && sstIndex < sharedStrings.size()) {
                        appendCellValue(lrec.getRow(), lrec.getColumn() & 0xFFFF, sharedStrings.get(sstIndex));
                    }
                    break;

                case LabelRecord.sid:
                    LabelRecord labelRec = (LabelRecord) record;
                    appendCellValue(labelRec.getRow(), labelRec.getColumn() & 0xFFFF, labelRec.getValue());
                    break;

                case NumberRecord.sid:
                    NumberRecord numRec = (NumberRecord) record;
                    appendCellValue(
                            numRec.getRow(),
                            numRec.getColumn() & 0xFFFF,
                            formatNumericOrDateCell(numRec, numRec.getValue()));
                    break;

                case RKRecord.sid:
                    RKRecord rkRec = (RKRecord) record;
                    appendCellValue(
                            rkRec.getRow(),
                            rkRec.getColumn() & 0xFFFF,
                            formatNumericOrDateCell(rkRec, rkRec.getRKNumber()));
                    break;

                case MulRKRecord.sid:
                    MulRKRecord mulRk = (MulRKRecord) record;
                    int firstCol = mulRk.getFirstColumn() & 0xFFFF;
                    int numCols = mulRk.getNumColumns();
                    for (int c = 0; c < numCols; c++) {
                        int xfIdx = mulRk.getXFAt(c) & 0xFFFF;
                        double val = mulRk.getRKNumberAt(c);
                        appendCellValue(mulRk.getRow(), firstCol + c, formatNumericOrDateByXf(xfIdx, val));
                    }
                    break;

                case FormulaRecord.sid:
                    FormulaRecord frec = (FormulaRecord) record;
                    int fCol = frec.getColumn() & 0xFFFF;
                    if (frec.hasCachedResultString()) {
                        // POI 5.x では文字列結果数式でも getValue() が 0.0 のため hasCachedResultString() で判定する
                        expectingFormulaString = true;
                        formulaStringRow = frec.getRow();
                        formulaStringCol = fCol;
                    } else {
                        CellType resultType = frec.getCachedResultTypeEnum();
                        if (resultType == CellType.BOOLEAN) {
                            appendCellValue(frec.getRow(), fCol, frec.getCachedBooleanValue() ? "TRUE" : "FALSE");
                        } else if (resultType == CellType.NUMERIC) {
                            appendCellValue(frec.getRow(), fCol, formatNumericOrDateCell(frec, frec.getValue()));
                        }
                    }
                    break;

                case StringRecord.sid:
                    if (expectingFormulaString) {
                        StringRecord srec = (StringRecord) record;
                        appendCellValue(formulaStringRow, formulaStringCol, srec.getString());
                        expectingFormulaString = false;
                    }
                    break;

                case BoolErrRecord.sid:
                    BoolErrRecord berec = (BoolErrRecord) record;
                    if (berec.isBoolean()) {
                        appendCellValue(
                                berec.getRow(),
                                berec.getColumn() & 0xFFFF,
                                berec.getBooleanValue() ? "TRUE" : "FALSE");
                    }
                    break;

                case ObjRecord.sid:
                    // 直後の TextObjectRecord がセルコメントかどうかを ObjRecord のサブレコードから判別
                    nextTextObjectIsComment = isCommentObjRecord((ObjRecord) record);
                    break;

                case TextObjectRecord.sid:
                    TextObjectRecord txo = (TextObjectRecord) record;
                    boolean isComment = nextTextObjectIsComment;
                    nextTextObjectIsComment = false;
                    HSSFRichTextString rts = txo.getStr();
                    if (rts != null) {
                        String text = XlsxShapeExtractor.cleanControlWhitespace(rts.getString());
                        if (!text.isEmpty()) {
                            String compact = XlsxShapeExtractor.buildCompactTextWithDateVariants(text);
                            if (isComment) {
                                commentSeq++;
                                emitDocument(
                                        currentSheetName,
                                        "[コメント]",
                                        0,
                                        "",
                                        TYPE_COMMENT,
                                        text,
                                        compact,
                                        3_000_000L + commentSeq);
                            } else {
                                shapeSeq++;
                                emitDocument(
                                        currentSheetName,
                                        XlsxShapeExtractor.LOCATION_SHAPE,
                                        0,
                                        "",
                                        TYPE_SHAPE,
                                        text,
                                        compact,
                                        2_000_000L + shapeSeq);
                            }
                        }
                    }
                    break;

                default:
                    break;
            }
        }

        private static boolean isCommentObjRecord(ObjRecord objRecord) {
            List<SubRecord> subRecords = objRecord.getSubRecords();
            if (subRecords == null) {
                return false;
            }
            for (SubRecord sub : subRecords) {
                if (sub instanceof CommonObjectDataSubRecord) {
                    CommonObjectDataSubRecord cmo = (CommonObjectDataSubRecord) sub;
                    if (cmo.getObjectType() == CommonObjectDataSubRecord.OBJECT_TYPE_COMMENT) {
                        return true;
                    }
                }
            }
            return false;
        }

        private String formatNumericOrDateCell(CellValueRecordInterface cell, double value) {
            if (formatListener != null) {
                int fmtIdx = formatListener.getFormatIndex(cell);
                String fmtStr = formatListener.getFormatString(cell);
                String formatted = formatByExcelNumberFormat(fmtIdx, fmtStr, value, use1904DateWindowing);
                if (formatted != null) {
                    return formatted;
                }
            }
            return formatNumber(value);
        }

        private String formatNumericOrDateByXf(int xfIdx, double value) {
            if (formatListener != null && xfIdx >= 0 && xfIdx < xfFormatIndices.size()) {
                int fmtIdx = xfFormatIndices.get(xfIdx).intValue();
                String fmtStr = formatListener.getFormatString(fmtIdx);
                String formatted = formatByExcelNumberFormat(fmtIdx, fmtStr, value, use1904DateWindowing);
                if (formatted != null) {
                    return formatted;
                }
            }
            return formatNumber(value);
        }

        private static String formatByExcelNumberFormat(int fmtIdx, String fmtStr, double value, boolean use1904) {
            if (fmtIdx == 0 || fmtIdx == 49) {
                return null;
            }
            XlsxShapeExtractor.NumberFormatKind kind = XlsxShapeExtractor.classifyExcelFormat(fmtIdx, fmtStr);
            if (kind == XlsxShapeExtractor.NumberFormatKind.ELAPSED_HM) {
                return XlsxShapeExtractor.formatExcelElapsedHours(value, false);
            }
            if (kind == XlsxShapeExtractor.NumberFormatKind.ELAPSED_HMS) {
                return XlsxShapeExtractor.formatExcelElapsedHours(value, true);
            }
            if (kind == XlsxShapeExtractor.NumberFormatKind.DATE
                    || (fmtStr != null && DateUtil.isADateFormat(fmtIdx, fmtStr))) {
                return formatXlsDateOrTime(value, use1904);
            }
            return null;
        }

        private static String formatXlsDateOrTime(double value, boolean use1904) {
            if (value >= 0.0 && value < 1.0) {
                return XlsxShapeExtractor.formatExcelTimeOnly(value);
            }
            if (DateUtil.isValidExcelDate(value)) {
                Date date = DateUtil.getJavaDate(value, use1904);
                String formatted = XlsxShapeExtractor.formatJavaDate(date, value);
                if (!formatted.isEmpty()) {
                    return formatted;
                }
            }
            return null;
        }

        private void handleBof(BOFRecord bof) {
            bofDepth++;
            if (bofDepth == 1 && bof.getType() != BOFRecord.TYPE_WORKBOOK) {
                flushPendingRow();
                shapeSeq = 0L;
                commentSeq = 0L;
                nextTextObjectIsComment = false;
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

        private void appendCellValue(int rowIndex, int colIndex, String rawValue) {
            String cleaned = XlsxShapeExtractor.cleanControlWhitespace(rawValue);
            if (cleaned.isEmpty()) {
                return;
            }
            if (rowIndex != currentRow) {
                flushPendingRow();
                currentRow = rowIndex;
            }
            String existing = currentRowCells.get(colIndex);
            if (existing == null) {
                currentRowCells.put(colIndex, cleaned);
            } else {
                currentRowCells.put(colIndex, existing + " " + cleaned);
            }
        }

        void flushPendingRow() {
            if (currentRow >= 0 && !currentRowCells.isEmpty()) {
                int excelRowNum = currentRow + 1;
                List<XlsxShapeExtractor.CellEntry> entries =
                        new ArrayList<XlsxShapeExtractor.CellEntry>(currentRowCells.size());
                for (Map.Entry<Integer, String> entry : currentRowCells.entrySet()) {
                    String colLetters = XlsxShapeExtractor.colIndexToLetters(entry.getKey().intValue());
                    entries.add(new XlsxShapeExtractor.CellEntry(colLetters, entry.getValue()));
                }
                XlsxShapeExtractor.RowBuildResult built =
                        XlsxShapeExtractor.buildRowWithColMap(excelRowNum, entries);
                if (!built.content.isEmpty()) {
                    emitDocument(
                            currentSheetName,
                            built.defaultLocation,
                            excelRowNum,
                            built.colMap,
                            TYPE_CELL,
                            built.content,
                            built.compactContent,
                            excelRowNum);
                }
                currentRowCells.clear();
            }
            currentRow = -1;
        }

        private void emitDocument(
                String sheetName,
                String location,
                int rowNum,
                String colMap,
                String itemType,
                String text,
                String compactText,
                long sortOrder) {
            try {
                addLuceneDocument(
                        writer, filePath, dirPath, fileName, sheetName,
                        location, rowNum, colMap, itemType, text, compactText, sortOrder);
                addedDocs.incrementAndGet();
            } catch (IOException e) {
                writeError = e;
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
     * 対象ディレクトリを再帰走査し、除外設定を適用しながら対象Excelファイルを収集する。
     *
     * @return すべてのサブフォルダを正常走査できた場合 true（一部権限エラー等があれば false）
     */
    protected boolean scanDirectory(Path rootDir, final Map<String, FileFingerprint> result) {
        File rootFile = rootDir.toFile();
        if (!rootFile.exists()) {
            return false;
        }

        if (rootFile.isFile()) {
            registerIfTargetExcel(rootFile, result);
            return true;
        }

        boolean allDirsReadable = true;
        Deque<File> dirStack = new ArrayDeque<File>();
        Set<String> visitedDirs = new HashSet<String>();
        dirStack.push(rootFile);

        while (!dirStack.isEmpty()) {
            File currentDir = dirStack.pop();
            String dirKey = resolveCanonicalOrAbsolute(currentDir);
            if (!visitedDirs.add(dirKey)) {
                continue;
            }

            File[] children = listDirectoryChildren(currentDir);
            if (children == null) {
                logger.warn("フォルダ一覧を取得できないためスキップ: " + currentDir.getAbsolutePath());
                allDirsReadable = false;
                continue;
            }

            for (File child : children) {
                try {
                    if (child.isDirectory()) {
                        if (AppConfig.isDirectoryExcluded(child, excludeDirs)) {
                            continue;
                        }
                        dirStack.push(child);
                    } else if (child.isFile()) {
                        registerIfTargetExcel(child, result);
                    }
                } catch (Exception e) {
                    logger.warn("ファイル属性取得失敗（スキップ）: " + child + " -> " + e.getMessage());
                }
            }
        }
        return allDirsReadable;
    }

    /**
     * ディレクトリ配下のエントリ一覧を取得する（テスト時の読取失敗模擬用にオーバーライド可能）。
     */
    protected File[] listDirectoryChildren(File dir) {
        return dir.listFiles();
    }

    private void registerIfTargetExcel(File file, Map<String, FileFingerprint> result) {
        String name = file.getName();
        if (!isTargetExcelFileName(name)) {
            return;
        }
        if (AppConfig.isFileExcluded(file, excludeFiles)) {
            return;
        }
        String normalizedPath = file.toPath().toAbsolutePath().normalize().toString();
        long lastModified = file.lastModified();
        long size = file.length();
        result.put(normalizedPath, new FileFingerprint(lastModified, size));
    }

    private static String resolveCanonicalOrAbsolute(File file) {
        try {
            return file.getCanonicalPath().toLowerCase(Locale.ROOT);
        } catch (IOException e) {
            return file.getAbsolutePath().toLowerCase(Locale.ROOT);
        }
    }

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

    private static ExcelFormat detectExcelFormat(File file) throws IOException {
        byte[] header = new byte[4];
        try (InputStream is = new BufferedInputStream(new FileInputStream(file), 16)) {
            int n = is.read(header);
            if (n < 4) {
                return ExcelFormat.UNKNOWN;
            }
        }
        if (header[0] == 0x50 && header[1] == 0x4B && header[2] == 0x03 && header[3] == 0x04) {
            return ExcelFormat.XLSX_ZIP;
        }
        if ((header[0] & 0xFF) == 0xD0
                && (header[1] & 0xFF) == 0xCF
                && (header[2] & 0xFF) == 0x11
                && (header[3] & 0xFF) == 0xE0) {
            return ExcelFormat.XLS_OLE2;
        }
        return ExcelFormat.UNKNOWN;
    }

    private ManifestData loadManifest(Path manifestPath, Map<String, FileFingerprint> manifest) {
        ManifestData meta = new ManifestData();
        if (!Files.isRegularFile(manifestPath)) {
            return meta;
        }
        meta.existed = true;
        // スキーマバージョンヘッダを持たない旧形式 manifest.dat は v1 扱い
        meta.schemaVersion = 1;
        try (BufferedReader reader = new BufferedReader(
                new InputStreamReader(new FileInputStream(manifestPath.toFile()), StandardCharsets.UTF_8))) {
            String line;
            while ((line = reader.readLine()) != null) {
                if (line.isEmpty()) {
                    continue;
                }
                if (line.startsWith(SCHEMA_HEADER_PREFIX)) {
                    meta.schemaVersion = parseIntOrDefault(
                            line.substring(SCHEMA_HEADER_PREFIX.length()).trim(), 1);
                    continue;
                }
                if (line.startsWith("#")) {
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
            meta.schemaVersion = 0;
        }
        return meta;
    }

    private void saveManifest(Path manifestPath, Map<String, FileFingerprint> manifest, int schemaVersion)
            throws IOException {
        Path tmpPath = manifestPath.resolveSibling(MANIFEST_FILE_NAME + ".tmp");
        try (BufferedWriter writer = new BufferedWriter(
                new OutputStreamWriter(new FileOutputStream(tmpPath.toFile()), StandardCharsets.UTF_8))) {
            writer.write(SCHEMA_HEADER_PREFIX + schemaVersion);
            writer.newLine();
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
        System.out.println("  --config, -c <file>       全体設定ファイル（既定: search4excel.conf）");
        System.out.println("  --target, -t <dir>        検索対象Excelフォルダ（複数回指定可能）");
        System.out.println("  --exclude-dir,  -xd <pat> 除外サブフォルダ（フォルダ名 / ワイルドカード / パス）");
        System.out.println("  --exclude-file, -xf <pat> 除外ファイル（ファイル名 / ワイルドカード / パス）");
        System.out.println("  --index,  -i <dir>        インデックス格納フォルダ（既定: index_data）");
        System.out.println("  --threads <num>           並列スレッド数（既定: 2）");
        System.out.println("  --sleep <ms>              1ファイル処理ごとのスリープ時間ms（既定: 10）");
        System.out.println("  --full                    差分を無視してインデックスを全再構築");
        System.out.println("  --log <file>              ログ出力先ファイルパス");
    }

    /**
     * コンソールおよびログファイル出力を兼務する軽量ロガー。
     */
    public static final class Logger {
        private final PrintWriter fileWriter;
        private final SimpleDateFormat dateFormat = new SimpleDateFormat("yyyy-MM-dd HH:mm:ss");

        public Logger(Path logFile) throws IOException {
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

        public synchronized void info(String message) {
            write("INFO ", message, null);
        }

        public synchronized void warn(String message) {
            write("WARN ", message, null);
        }

        public synchronized void error(String message, Throwable t) {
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

        public synchronized void close() {
            if (fileWriter != null) {
                fileWriter.flush();
                fileWriter.close();
            }
        }
    }
}
