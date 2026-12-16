import java.io.BufferedReader;
import java.io.BufferedWriter;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStreamReader;
import java.io.OutputStreamWriter;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.text.Normalizer;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashSet;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.lucene.analysis.Analyzer;
import org.apache.lucene.document.Document;
import org.apache.lucene.index.DirectoryReader;
import org.apache.lucene.index.DocValues;
import org.apache.lucene.index.IndexNotFoundException;
import org.apache.lucene.index.LeafReaderContext;
import org.apache.lucene.index.SortedDocValues;
import org.apache.lucene.index.Term;
import org.apache.lucene.search.BooleanClause;
import org.apache.lucene.search.BooleanQuery;
import org.apache.lucene.search.IndexSearcher;
import org.apache.lucene.search.PrefixQuery;
import org.apache.lucene.search.Query;
import org.apache.lucene.search.ScoreDoc;
import org.apache.lucene.search.ScoreMode;
import org.apache.lucene.search.SimpleCollector;
import org.apache.lucene.search.Sort;
import org.apache.lucene.search.SortField;
import org.apache.lucene.search.TermInSetQuery;
import org.apache.lucene.search.TermQuery;
import org.apache.lucene.search.TopDocs;
import org.apache.lucene.search.TotalHits;
import org.apache.lucene.search.WildcardQuery;
import org.apache.lucene.store.Directory;
import org.apache.lucene.store.FSDirectory;
import org.apache.lucene.util.BytesRef;
import org.apache.lucene.util.QueryBuilder;

/**
 * ローカルLuceneインデックスに対する高速検索クライアント。
 * <p>
 * 主な機能:
 * <ul>
 *   <li>全体設定（search4excel.conf）と検索条件設定（search_query.conf）の分離読み込み</li>
 *   <li>複数キーワードAND検索（ROW単位 / FILE単位切替対応）・除外語（-語句 / -"語 句"）</li>
 *   <li>セル内改行・全角スペース吸収（content_compact連携）および波ダッシュ統一（〜 / ～ / ~）</li>
 *   <li>フォルダ → ファイル名 → シート名 → 行順 の自動ソート</li>
 *   <li>表示対象件数のみを遅延ロード・列座標計算する高速化（CSV出力時のみ全取得分を展開）</li>
 *   <li>CSV出力ファイル名へのキーワード自動付与（NONE / FIRST / ALL）および重複時 _1, _2 採番</li>
 * </ul>
 * </p>
 */
public class ExcelFastSearcher {

    /** 既定の最大検索件数 */
    private static final int DEFAULT_MAX_RESULTS = 20000;

    /** 既定のコンソール最大表示件数 */
    private static final int DEFAULT_CONSOLE_MAX_DISPLAY = 200;

    /** 既定の抜粋表示最大文字数（0で無制限） */
    private static final int DEFAULT_MAX_SNIPPET_LENGTH = 160;

    /** 既定のCSV出力ベース名 */
    private static final String DEFAULT_EXPORT_BASE_NAME = "search_result";

    /** ファイル名に付与するキーワード部の安全上限文字数 */
    private static final int MAX_EXPORT_KEYWORD_SUFFIX_LEN = 80;

    /** ANSIハイライト開始・終了コード（黄色太字） */
    private static final String ANSI_HIGHLIGHT_START = "\u001B[1;33m";
    private static final String ANSI_HIGHLIGHT_END = "\u001B[0m";

    /** 日付クエリ表記ゆらぎ展開用正規表現（2025/4/1, 2025-04-01, 2025年4月1日） */
    private static final Pattern DATE_QUERY_PATTERN = Pattern.compile(
            "^((?:19|20)\\d{2})[/\\-年](0?[1-9]|1[0-2])[/\\-月](0?[1-9]|[12]\\d|3[01])日?$");

    /**
     * 検索結果出力ファイル名へのキーワード付与モード。
     */
    public enum ExportKeywordMode {
        NONE,
        FIRST,
        ALL;

        public static ExportKeywordMode parse(String raw) {
            if (raw == null || raw.trim().isEmpty()) {
                return FIRST;
            }
            String u = raw.trim().toUpperCase(Locale.ROOT);
            if ("NONE".equals(u)) {
                return NONE;
            }
            if ("ALL".equals(u)) {
                return ALL;
            }
            return FIRST;
        }
    }

    /**
     * 複数キーワードAND検索の適用スコープ。
     */
    public enum SearchScope {
        ROW,
        FILE;

        public static SearchScope parse(String raw) {
            if (raw == null || raw.trim().isEmpty()) {
                return ROW;
            }
            return "FILE".equalsIgnoreCase(raw.trim()) ? FILE : ROW;
        }
    }

    /**
     * 検索結果1件を表すデータクラス。
     */
    public static final class SearchHit {
        public final String dirPath;
        public final String filePath;
        public final String fileName;
        public final String sheetName;
        public final String location;
        public final String itemType;
        public final String content;

        SearchHit(String dirPath, String filePath, String fileName, String sheetName,
                  String location, String itemType, String content) {
            this.dirPath = dirPath;
            this.filePath = filePath;
            this.fileName = fileName;
            this.sheetName = sheetName;
            this.location = location;
            this.itemType = itemType;
            this.content = content;
        }
    }

    /**
     * 検索クエリを肯定語・除外語へ分解した結果。
     */
    public static final class ParsedKeywords {
        public final List<String> positive = new ArrayList<String>();
        public final List<String> negative = new ArrayList<String>();
    }

    /**
     * テキスト内のヒット位置とハイライトマスクの解析結果。
     */
    private static final class MatchAnalysis {
        final boolean[] highlightMask;
        final int firstMatchOrigPos;
        final List<int[]> matchSpans;

        MatchAnalysis(boolean[] highlightMask, int firstMatchOrigPos, List<int[]> matchSpans) {
            this.highlightMask = highlightMask;
            this.firstMatchOrigPos = firstMatchOrigPos;
            this.matchSpans = matchSpans;
        }
    }

    /**
     * 遅延展開対応の検索結果コンテナ。
     * コンソール表示時は上位件数のみ展開し、CSV出力時のみ全件を展開することで応答速度を最大化する。
     * 検索時点の DirectoryReader を保持し、reload 後の古い docID 誤参照を防止する。
     */
    public static final class SearchResult {
        public final String rawQuery;
        public final List<String> positiveKeywords;
        public final SearchScope scope;
        public final long totalHits;
        public final boolean totalHitsApproximate;
        public final long elapsedMs;
        private final DirectoryReader boundReader;
        private final ScoreDoc[] scoreDocs;
        private final SearchHit[] cache;

        SearchResult(String rawQuery, List<String> positiveKeywords, SearchScope scope,
                     long totalHits, boolean totalHitsApproximate, long elapsedMs,
                     DirectoryReader boundReader, ScoreDoc[] scoreDocs) {
            this.rawQuery = rawQuery;
            this.positiveKeywords = positiveKeywords;
            this.scope = scope;
            this.totalHits = totalHits;
            this.totalHitsApproximate = totalHitsApproximate;
            this.elapsedMs = elapsedMs;
            this.boundReader = boundReader;
            this.scoreDocs = scoreDocs != null ? scoreDocs : new ScoreDoc[0];
            this.cache = new SearchHit[this.scoreDocs.length];
        }

        public int getFetchedCount() {
            return scoreDocs.length;
        }

        public boolean isEmpty() {
            return scoreDocs.length == 0;
        }
    }

    private final Path indexDir;
    private final Analyzer analyzer;
    private final QueryBuilder queryBuilder;
    private final Sort resultSort;

    private Directory directory;
    private DirectoryReader reader;
    private IndexSearcher searcher;

    private int maxResults;
    private int consoleMaxDisplay;
    private int maxSnippetLength;
    private String typeFilter;
    private SearchScope searchScope;
    private boolean useAnsiColor;
    private final List<String> includeDirs;
    private final List<String> excludeDirs;
    private Path exportDir;
    private String exportBaseName;
    private ExportKeywordMode exportKeywordMode;

    public ExcelFastSearcher(
            Path indexDir,
            int maxResults,
            int consoleMaxDisplay,
            int maxSnippetLength,
            String typeFilter,
            SearchScope searchScope,
            boolean useAnsiColor,
            List<String> includeDirs,
            List<String> excludeDirs,
            Path exportDir,
            String exportBaseName,
            ExportKeywordMode exportKeywordMode) {
        this.indexDir = indexDir;
        this.analyzer = new JapaneseExcelAnalyzer();
        this.queryBuilder = new QueryBuilder(this.analyzer);
        // フォルダ → ファイル名 → シート名 → 行/オブジェクト順 でソート
        this.resultSort = new Sort(
                new SortField(ExcelIncrementalIndexer.SORT_DIR, SortField.Type.STRING),
                new SortField(ExcelIncrementalIndexer.SORT_FILE, SortField.Type.STRING),
                new SortField(ExcelIncrementalIndexer.SORT_SHEET, SortField.Type.STRING),
                new SortField(ExcelIncrementalIndexer.SORT_ORDER, SortField.Type.LONG));
        this.maxResults = Math.max(1, maxResults);
        this.consoleMaxDisplay = Math.max(0, consoleMaxDisplay);
        this.maxSnippetLength = Math.max(0, maxSnippetLength);
        this.typeFilter = normalizeTypeFilter(typeFilter);
        this.searchScope = searchScope != null ? searchScope : SearchScope.ROW;
        this.useAnsiColor = useAnsiColor;
        this.includeDirs = new ArrayList<String>(includeDirs);
        this.excludeDirs = new ArrayList<String>(excludeDirs);
        this.exportDir = exportDir;
        this.exportBaseName = (exportBaseName == null || exportBaseName.trim().isEmpty())
                ? DEFAULT_EXPORT_BASE_NAME
                : exportBaseName.trim();
        this.exportKeywordMode = exportKeywordMode != null ? exportKeywordMode : ExportKeywordMode.FIRST;
    }

    public static void main(String[] args) {
        Path mainConfigPath = Paths.get(AppConfig.DEFAULT_MAIN_CONFIG);
        Path cliQueryConfigPath = null;
        Path cliIndexDir = null;
        List<String> cliQueries = new ArrayList<String>();
        List<String> cliIncludeDirs = new ArrayList<String>();
        List<String> cliExcludeDirs = new ArrayList<String>();
        String cliTypeFilter = null;
        String cliScope = null;
        Integer cliLimit = null;
        Integer cliConsoleLimit = null;
        Integer cliSnippetLen = null;
        String cliExportArg = null;
        String cliKeywordMode = null;
        Boolean cliAnsiColor = null;
        boolean forceInteractive = false;

        for (int i = 0; i < args.length; i++) {
            String arg = args[i];
            if ("--config".equals(arg) || "-c".equals(arg)) {
                if (i + 1 < args.length) {
                    mainConfigPath = Paths.get(args[++i]);
                }
            } else if ("--query-config".equals(arg) || "-qc".equals(arg)) {
                if (i + 1 < args.length) {
                    cliQueryConfigPath = Paths.get(args[++i]);
                }
            } else if ("--index".equals(arg) || "-i".equals(arg)) {
                if (i + 1 < args.length) {
                    cliIndexDir = Paths.get(args[++i]);
                }
            } else if ("--query".equals(arg) || "-q".equals(arg)) {
                if (i + 1 < args.length) {
                    cliQueries.add(args[++i]);
                }
            } else if ("--dir".equals(arg) || "-d".equals(arg)) {
                if (i + 1 < args.length) {
                    cliIncludeDirs.add(args[++i]);
                }
            } else if ("--exclude-dir".equals(arg) || "-x".equals(arg)) {
                if (i + 1 < args.length) {
                    cliExcludeDirs.add(args[++i]);
                }
            } else if ("--type".equals(arg) || "-t".equals(arg)) {
                if (i + 1 < args.length) {
                    cliTypeFilter = args[++i];
                }
            } else if ("--scope".equals(arg) || "-s".equals(arg)) {
                if (i + 1 < args.length) {
                    cliScope = args[++i];
                }
            } else if ("--limit".equals(arg) || "-n".equals(arg)) {
                if (i + 1 < args.length) {
                    cliLimit = Integer.valueOf(parseIntOrDefault(args[++i], DEFAULT_MAX_RESULTS));
                }
            } else if ("--console-limit".equals(arg)) {
                if (i + 1 < args.length) {
                    cliConsoleLimit = Integer.valueOf(parseIntOrDefault(args[++i], DEFAULT_CONSOLE_MAX_DISPLAY));
                }
            } else if ("--snippet".equals(arg)) {
                if (i + 1 < args.length) {
                    cliSnippetLen = Integer.valueOf(parseIntOrDefault(args[++i], DEFAULT_MAX_SNIPPET_LENGTH));
                }
            } else if ("--export".equals(arg) || "-o".equals(arg)) {
                if (i + 1 < args.length) {
                    cliExportArg = args[++i];
                }
            } else if ("--keyword-mode".equals(arg)) {
                if (i + 1 < args.length) {
                    cliKeywordMode = args[++i];
                }
            } else if ("--interactive".equals(arg)) {
                forceInteractive = true;
            } else if ("--no-color".equals(arg)) {
                cliAnsiColor = Boolean.FALSE;
            } else if ("--help".equals(arg) || "-h".equals(arg)) {
                printUsage();
                return;
            } else if (!arg.startsWith("-")) {
                cliQueries.add(arg);
            }
        }

        ExcelFastSearcher app = null;
        try {
            AppConfig mainConfig = AppConfig.loadIfExists(mainConfigPath);

            Path queryConfigPath = cliQueryConfigPath != null
                    ? cliQueryConfigPath
                    : mainConfig.resolvePath(mainConfig.getString("search.query.config", AppConfig.DEFAULT_QUERY_CONFIG));
            AppConfig queryConfig = AppConfig.loadIfExists(queryConfigPath);

            Path indexDir = cliIndexDir != null
                    ? cliIndexDir
                    : mainConfig.resolvePath(mainConfig.getString("indexer.index.dir", "index_data"));
            int maxResults = cliLimit != null
                    ? cliLimit.intValue()
                    : mainConfig.getInt("search.max.results", DEFAULT_MAX_RESULTS);
            int consoleMaxDisplay = cliConsoleLimit != null
                    ? cliConsoleLimit.intValue()
                    : mainConfig.getInt("search.console.max.display", DEFAULT_CONSOLE_MAX_DISPLAY);
            int maxSnippetLen = cliSnippetLen != null
                    ? cliSnippetLen.intValue()
                    : mainConfig.getInt("search.max.snippet.length", DEFAULT_MAX_SNIPPET_LENGTH);
            boolean useAnsiColor = cliAnsiColor != null
                    ? cliAnsiColor.booleanValue()
                    : mainConfig.getBoolean("search.ansi.color", true);
            Path exportDir = Paths.get(mainConfig.getString("search.export.dir", "."));
            String exportBaseName = mainConfig.getString("search.export.base.name", DEFAULT_EXPORT_BASE_NAME);
            ExportKeywordMode keywordMode = ExportKeywordMode.parse(
                    cliKeywordMode != null
                            ? cliKeywordMode
                            : mainConfig.getString("search.export.keyword.mode", "FIRST"));

            List<String> includeDirs = !cliIncludeDirs.isEmpty()
                    ? cliIncludeDirs
                    : new ArrayList<String>(queryConfig.getList("query.include.dir"));
            List<String> excludeDirs = new ArrayList<String>(queryConfig.getList("query.exclude.dir"));
            excludeDirs.addAll(cliExcludeDirs);

            String typeFilter = cliTypeFilter != null
                    ? cliTypeFilter
                    : queryConfig.getString("query.type", "ALL");
            SearchScope searchScope = SearchScope.parse(
                    cliScope != null ? cliScope : queryConfig.getString("query.scope", "ROW"));

            List<String> activeQueryLines = !cliQueries.isEmpty()
                    ? cliQueries
                    : queryConfig.getList("query.keyword");
            String combinedQuery = joinQueryLines(activeQueryLines);

            String effectiveExport = cliExportArg;
            if (effectiveExport == null && cliQueries.isEmpty() && !combinedQuery.isEmpty()) {
                String cfgExport = queryConfig.getString("query.export", "false");
                if ("true".equalsIgnoreCase(cfgExport) || "yes".equalsIgnoreCase(cfgExport) || "1".equals(cfgExport)) {
                    effectiveExport = "AUTO";
                } else if (!"false".equalsIgnoreCase(cfgExport)
                        && !"no".equalsIgnoreCase(cfgExport)
                        && !"0".equals(cfgExport)
                        && !cfgExport.trim().isEmpty()) {
                    effectiveExport = cfgExport.trim();
                }
            }

            app = new ExcelFastSearcher(
                    indexDir,
                    maxResults,
                    consoleMaxDisplay,
                    maxSnippetLen,
                    typeFilter,
                    searchScope,
                    useAnsiColor,
                    includeDirs,
                    excludeDirs,
                    exportDir,
                    exportBaseName,
                    keywordMode);
            app.open();

            if (!forceInteractive && !combinedQuery.isEmpty()) {
                if (cliQueries.isEmpty() && queryConfig.exists()) {
                    System.out.println("[情報] 検索条件設定ファイルを読み込みました: "
                            + queryConfigPath.toAbsolutePath());
                }
                SearchResult result = app.search(combinedQuery);
                app.printSearchResult(result);
                if (effectiveExport != null) {
                    Path outPath = app.resolveExportPath(
                            "AUTO".equalsIgnoreCase(effectiveExport) ? null : effectiveExport,
                            result.positiveKeywords);
                    app.exportCsv(result, outPath);
                }
            } else {
                app.runInteractive();
            }
        } catch (IndexNotFoundException e) {
            System.err.println("エラー: インデックスが見つかりません (" + e.getMessage() + ")");
            System.err.println("先に run_indexer.bat を実行してインデックスを構築してください。");
            System.exit(1);
        } catch (Exception e) {
            System.err.println("エラー: " + e.getMessage());
            System.exit(1);
        } finally {
            if (app != null) {
                app.close();
            }
        }
    }

    public void open() throws IOException {
        if (!Files.isDirectory(indexDir)) {
            throw new IndexNotFoundException("インデックスフォルダが存在しません: " + indexDir.toAbsolutePath());
        }
        this.directory = FSDirectory.open(indexDir);
        this.reader = DirectoryReader.open(directory);
        this.searcher = new IndexSearcher(reader);
    }

    public boolean reloadIfChanged() throws IOException {
        DirectoryReader newReader = DirectoryReader.openIfChanged(reader);
        if (newReader != null) {
            DirectoryReader oldReader = reader;
            reader = newReader;
            searcher = new IndexSearcher(reader);
            oldReader.close();
            return true;
        }
        return false;
    }

    public void close() {
        if (reader != null) {
            try {
                reader.close();
            } catch (IOException ignored) {
                // 無視
            }
        }
        if (directory != null) {
            try {
                directory.close();
            } catch (IOException ignored) {
                // 無視
            }
        }
        analyzer.close();
    }

    /**
     * 指定条件で検索を実行し、遅延展開可能な SearchResult を返す。
     * Lucene検索のみ実行して即座に返却するため、ヒット件数が多い場合も高速に応答する。
     */
    public SearchResult search(String rawQuery) throws IOException {
        long startNs = System.nanoTime();
        ParsedKeywords parsed = parseKeywords(rawQuery);
        if (parsed.positive.isEmpty()) {
            return new SearchResult(rawQuery, parsed.positive, searchScope, 0L, false, 0L, reader, new ScoreDoc[0]);
        }

        Query finalQuery;
        if (searchScope == SearchScope.FILE && (parsed.positive.size() > 1 || !parsed.negative.isEmpty())) {
            finalQuery = buildFileScopeQuery(parsed);
        } else {
            finalQuery = buildRowScopeQuery(parsed);
        }

        if (finalQuery == null) {
            long elapsedMs = (System.nanoTime() - startNs) / 1_000_000L;
            return new SearchResult(rawQuery, parsed.positive, searchScope, 0L, false, elapsedMs, reader, new ScoreDoc[0]);
        }

        TopDocs topDocs;
        try {
            topDocs = searcher.search(finalQuery, maxResults, resultSort);
        } catch (IllegalStateException ise) {
            throw new IOException(
                    "旧形式のインデックスのためソート／フォルダ絞り込みを実行できません。"
                            + "一度 run_indexer.bat --full でインデックスを再構築してください。",
                    ise);
        }

        long elapsedMs = (System.nanoTime() - startNs) / 1_000_000L;
        boolean approx = topDocs.totalHits.relation == TotalHits.Relation.GREATER_THAN_OR_EQUAL_TO;
        return new SearchResult(
                rawQuery,
                parsed.positive,
                searchScope,
                topDocs.totalHits.value,
                approx,
                elapsedMs,
                reader,
                topDocs.scoreDocs);
    }

    /**
     * 同一行／同一図形／同一コメント単位でのAND検索クエリを構築する。
     */
    private Query buildRowScopeQuery(ParsedKeywords parsed) {
        BooleanQuery.Builder boolBuilder = new BooleanQuery.Builder();
        int validPositiveCount = 0;

        for (String kw : parsed.positive) {
            Query kwQuery = buildKeywordClause(kw);
            if (kwQuery != null) {
                boolBuilder.add(kwQuery, BooleanClause.Occur.MUST);
                validPositiveCount++;
            }
        }
        if (validPositiveCount == 0) {
            return null;
        }

        for (String negKw : parsed.negative) {
            Query negQuery = buildKeywordClause(negKw);
            if (negQuery != null) {
                boolBuilder.add(negQuery, BooleanClause.Occur.MUST_NOT);
            }
        }

        addTypeAndDirectoryFilters(boolBuilder);
        return boolBuilder.build();
    }

    /**
     * ファイル単位でのAND検索（異なる行・シート間での複数キーワード一致）クエリを構築する。
     */
    private Query buildFileScopeQuery(ParsedKeywords parsed) throws IOException {
        Set<String> candidateFiles = null;

        // 1. 各肯定キーワードを含むファイルパス集合を取得し、積集合を取る
        for (String kw : parsed.positive) {
            Query kwQuery = buildKeywordClause(kw);
            if (kwQuery == null) {
                continue;
            }
            BooleanQuery.Builder fileFilterQuery = new BooleanQuery.Builder();
            fileFilterQuery.add(kwQuery, BooleanClause.Occur.MUST);
            addDirectoryFiltersOnly(fileFilterQuery);
            if (candidateFiles != null && !candidateFiles.isEmpty()) {
                fileFilterQuery.add(buildFilePathInSetQuery(candidateFiles), BooleanClause.Occur.FILTER);
            }

            Set<String> matchedFiles = collectMatchingFilePaths(fileFilterQuery.build());
            if (candidateFiles == null) {
                candidateFiles = matchedFiles;
            } else {
                candidateFiles.retainAll(matchedFiles);
            }
            if (candidateFiles.isEmpty()) {
                return null;
            }
        }

        if (candidateFiles == null || candidateFiles.isEmpty()) {
            return null;
        }

        // 2. 除外キーワード（-語句）を含むファイルを候補集合から除去
        for (String negKw : parsed.negative) {
            Query negQuery = buildKeywordClause(negKw);
            if (negQuery == null) {
                continue;
            }
            BooleanQuery.Builder negFileQuery = new BooleanQuery.Builder();
            negFileQuery.add(negQuery, BooleanClause.Occur.MUST);
            negFileQuery.add(buildFilePathInSetQuery(candidateFiles), BooleanClause.Occur.FILTER);
            Set<String> excludedFiles = collectMatchingFilePaths(negFileQuery.build());
            candidateFiles.removeAll(excludedFiles);
            if (candidateFiles.isEmpty()) {
                return null;
            }
        }

        // 3. 該当ファイル群の中で、いずれかの肯定キーワードにヒットした行／図形を全件取得する
        BooleanQuery.Builder anyKwBuilder = new BooleanQuery.Builder();
        for (String kw : parsed.positive) {
            Query kwQuery = buildKeywordClause(kw);
            if (kwQuery != null) {
                anyKwBuilder.add(kwQuery, BooleanClause.Occur.SHOULD);
            }
        }
        anyKwBuilder.setMinimumNumberShouldMatch(1);

        BooleanQuery.Builder finalBuilder = new BooleanQuery.Builder();
        finalBuilder.add(anyKwBuilder.build(), BooleanClause.Occur.MUST);
        finalBuilder.add(buildFilePathInSetQuery(candidateFiles), BooleanClause.Occur.FILTER);
        if (!"ALL".equals(typeFilter)) {
            finalBuilder.add(
                    new TermQuery(new Term(ExcelIncrementalIndexer.FIELD_ITEM_TYPE, typeFilter)),
                    BooleanClause.Occur.FILTER);
        }
        return finalBuilder.build();
    }

    /**
     * DocValues（dv_file_path）を用いて一致ファイルパス集合を高速収集する。
     * stored fields を一切読まず、セグメント単位の ordinal 重複排除により大量ヒット時も低負荷で動作する。
     */
    private Set<String> collectMatchingFilePaths(Query query) throws IOException {
        final Set<String> paths = new HashSet<String>();
        searcher.search(query, new SimpleCollector() {
            private SortedDocValues filePathDv = null;
            private Set<Integer> seenOrdsInSegment = null;

            @Override
            public ScoreMode scoreMode() {
                return ScoreMode.COMPLETE_NO_SCORES;
            }

            @Override
            protected void doSetNextReader(LeafReaderContext context) throws IOException {
                this.filePathDv = DocValues.getSorted(context.reader(), ExcelIncrementalIndexer.DV_FILE_PATH);
                this.seenOrdsInSegment = new HashSet<Integer>();
            }

            @Override
            public void collect(int doc) throws IOException {
                if (filePathDv != null && filePathDv.advanceExact(doc)) {
                    int ord = filePathDv.ordValue();
                    if (seenOrdsInSegment.add(Integer.valueOf(ord))) {
                        paths.add(filePathDv.lookupOrd(ord).utf8ToString());
                    }
                }
            }
        });
        return paths;
    }

    private static Query buildFilePathInSetQuery(Set<String> filePaths) {
        List<BytesRef> refs = new ArrayList<BytesRef>(filePaths.size());
        for (String p : filePaths) {
            refs.add(new BytesRef(p));
        }
        return new TermInSetQuery(ExcelIncrementalIndexer.FIELD_FILE_PATH, refs);
    }

    /**
     * 1キーワードの検索クエリを構築する。
     * <p>
     * ・検索語全体が日付表記（2025/4/1, 2025/04/01, 2025年4月1日等）の場合は、
     *   2025/04/10 等への部分一致誤ヒットを防ぐためゼロ埋め形式（2025/04/01）のみで検索する。
     *   除外語（-2025/4/1）にも同様に適用される。
     * ・空白を含まない通常語は content と content_compact のOR検索でセル内改行・全角スペースを吸収する。
     * </p>
     */
    private Query buildKeywordClause(String keyword) {
        String effectiveKw = keyword;
        String canonicalDate = tryCanonicalPaddedDate(keyword);
        if (canonicalDate != null) {
            effectiveKw = canonicalDate;
        }

        Query normalQ = queryBuilder.createPhraseQuery(ExcelIncrementalIndexer.FIELD_CONTENT, effectiveKw);
        if (containsAnyWhitespace(effectiveKw)) {
            return normalQ;
        }
        Query compactQ = queryBuilder.createPhraseQuery(ExcelIncrementalIndexer.FIELD_CONTENT_COMPACT, effectiveKw);
        if (normalQ == null) {
            return compactQ;
        }
        if (compactQ == null) {
            return normalQ;
        }
        BooleanQuery.Builder orBuilder = new BooleanQuery.Builder();
        orBuilder.add(normalQ, BooleanClause.Occur.SHOULD);
        orBuilder.add(compactQ, BooleanClause.Occur.SHOULD);
        orBuilder.setMinimumNumberShouldMatch(1);
        return orBuilder.build();
    }

    /**
     * 検索語全体が日付表記であればゼロ埋め正規化形式（YYYY/MM/DD）へ変換する。日付でなければ null を返す。
     */
    private static String tryCanonicalPaddedDate(String keyword) {
        if (keyword == null) {
            return null;
        }
        String norm = JapaneseExcelAnalyzer.normalizeText(keyword).trim();
        Matcher m = DATE_QUERY_PATTERN.matcher(norm);
        if (!m.matches()) {
            return null;
        }
        String year = m.group(1);
        int month = Integer.parseInt(m.group(2));
        int day = Integer.parseInt(m.group(3));
        return String.format(Locale.ROOT, "%s/%02d/%02d", year, Integer.valueOf(month), Integer.valueOf(day));
    }

    private void addTypeAndDirectoryFilters(BooleanQuery.Builder boolBuilder) {
        if (!"ALL".equals(typeFilter)) {
            boolBuilder.add(
                    new TermQuery(new Term(ExcelIncrementalIndexer.FIELD_ITEM_TYPE, typeFilter)),
                    BooleanClause.Occur.FILTER);
        }
        addDirectoryFiltersOnly(boolBuilder);
    }

    private void addDirectoryFiltersOnly(BooleanQuery.Builder boolBuilder) {
        if (!includeDirs.isEmpty()) {
            BooleanQuery.Builder incBuilder = new BooleanQuery.Builder();
            int incCount = 0;
            for (String incDir : includeDirs) {
                Query dirQ = buildDirectoryQuery(incDir);
                if (dirQ != null) {
                    incBuilder.add(dirQ, BooleanClause.Occur.SHOULD);
                    incCount++;
                }
            }
            if (incCount > 0) {
                incBuilder.setMinimumNumberShouldMatch(1);
                boolBuilder.add(incBuilder.build(), BooleanClause.Occur.FILTER);
            }
        }
        for (String exDir : excludeDirs) {
            Query exQ = buildDirectoryQuery(exDir);
            if (exQ != null) {
                boolBuilder.add(exQ, BooleanClause.Occur.MUST_NOT);
            }
        }
    }

    /**
     * 指定インデックスの SearchHit を遅延生成・キャッシュして返す。
     * 検索後にインデックスが再読み込みされた場合は古い docID 誤参照を防ぐため例外を送出する。
     */
    public SearchHit getHit(SearchResult result, int index) throws IOException {
        if (result.cache[index] != null) {
            return result.cache[index];
        }
        if (result.boundReader != this.reader) {
            throw new IllegalStateException(
                    "インデックスが再読み込みされたため、直前の検索結果は失効しました。再度検索を実行してください。");
        }
        Document doc = searcher.doc(result.scoreDocs[index].doc);
        String filePath = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_FILE_PATH));
        String dirPath = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_DIR_PATH));
        if (dirPath.isEmpty() && !filePath.isEmpty()) {
            File f = new File(filePath);
            dirPath = f.getParent() != null ? f.getParent() : "";
        }
        String fileName = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_FILE_NAME));
        String sheetName = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_SHEET_NAME));
        String storedLocation = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_LOCATION));
        String rowNumStr = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_ROW_NUM));
        String colMap = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_COL_MAP));
        String itemType = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_ITEM_TYPE));
        String content = safeValue(doc.get(ExcelIncrementalIndexer.FIELD_CONTENT));

        String resolvedLocation = resolveHitLocation(
                storedLocation, rowNumStr, colMap, content, result.positiveKeywords);

        SearchHit hit = new SearchHit(
                dirPath, filePath, fileName, sheetName, resolvedLocation, itemType, content);
        result.cache[index] = hit;
        return hit;
    }

    /**
     * 取得済みのすべてのヒットをリストとして展開する（テスト・プログラム呼び出し用）。
     */
    public List<SearchHit> materializeAllHits(SearchResult result) throws IOException {
        List<SearchHit> list = new ArrayList<SearchHit>(result.getFetchedCount());
        for (int i = 0; i < result.getFetchedCount(); i++) {
            list.add(getHit(result, i));
        }
        return list;
    }

    private static Query buildDirectoryQuery(String rawPattern) {
        if (rawPattern == null || rawPattern.trim().isEmpty()) {
            return null;
        }
        String trimmed = rawPattern.trim();
        boolean hasSeparator = trimmed.indexOf('\\') >= 0 || trimmed.indexOf('/') >= 0 || trimmed.indexOf(':') >= 0;
        boolean hasWildcard = trimmed.indexOf('*') >= 0 || trimmed.indexOf('?') >= 0;

        if (!hasSeparator) {
            String lower = trimmed.toLowerCase(Locale.ROOT);
            if (hasWildcard) {
                return new WildcardQuery(new Term(ExcelIncrementalIndexer.FIELD_DIR_SEG, lower));
            }
            return new TermQuery(new Term(ExcelIncrementalIndexer.FIELD_DIR_SEG, lower));
        }

        boolean isAbsolute = trimmed.indexOf(':') >= 0 || trimmed.startsWith("\\\\") || trimmed.startsWith("/");
        String normKey = AppConfig.normalizePathKey(trimmed);
        if (normKey.isEmpty()) {
            return null;
        }
        if (hasWildcard) {
            String wc = isAbsolute ? normKey + "/*" : "*/" + normKey + "/*";
            return new WildcardQuery(new Term(ExcelIncrementalIndexer.FIELD_DIR_PREFIX, wc));
        }
        if (isAbsolute) {
            return new PrefixQuery(new Term(ExcelIncrementalIndexer.FIELD_DIR_PREFIX, normKey + "/"));
        }
        return new WildcardQuery(new Term(ExcelIncrementalIndexer.FIELD_DIR_PREFIX, "*/" + normKey + "/*"));
    }

    private void runInteractive() throws IOException {
        printBanner();
        printStats();

        BufferedReader console = new BufferedReader(new InputStreamReader(System.in, getConsoleCharset()));
        SearchResult lastResult = null;

        while (true) {
            System.out.print("\n検索キーワード> ");
            System.out.flush();
            String line = console.readLine();
            if (line == null) {
                break;
            }
            String trimmed = line.trim();
            if (trimmed.isEmpty()) {
                continue;
            }

            if (":quit".equalsIgnoreCase(trimmed)
                    || ":exit".equalsIgnoreCase(trimmed)
                    || "exit".equalsIgnoreCase(trimmed)
                    || "quit".equalsIgnoreCase(trimmed)) {
                System.out.println("終了します。");
                break;
            }
            if (":help".equalsIgnoreCase(trimmed) || "?".equals(trimmed)) {
                printInteractiveHelp();
                continue;
            }
            if (":stats".equalsIgnoreCase(trimmed)) {
                printStats();
                continue;
            }
            if (":reload".equalsIgnoreCase(trimmed)) {
                if (reloadIfChanged()) {
                    // 再読込後は旧 reader の docID が無効になるため直前検索結果を失効させる
                    lastResult = null;
                    System.out.println("最新のインデックスを再読み込みしました（直前の検索結果キャッシュはクリアされました）。");
                    printStats();
                } else {
                    System.out.println("インデックスは最新状態です。");
                }
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":limit")) {
                String arg = trimmed.substring(":limit".length()).trim();
                int newLimit = parseIntOrDefault(arg, -1);
                if (newLimit > 0) {
                    this.maxResults = newLimit;
                    System.out.println("最大検索件数を " + this.maxResults + " 件に変更しました。");
                } else {
                    System.out.println("指定例: :limit 20000");
                }
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":snippet")) {
                String arg = trimmed.substring(":snippet".length()).trim();
                int newLen = parseIntOrDefault(arg, -1);
                if (newLen >= 0) {
                    this.maxSnippetLength = newLen;
                    System.out.println("最大表示文字数を "
                            + (newLen == 0 ? "無制限" : newLen + " 文字") + " に変更しました。");
                } else {
                    System.out.println("指定例: :snippet 200（0で無制限）");
                }
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":type")) {
                String arg = trimmed.substring(":type".length()).trim();
                this.typeFilter = normalizeTypeFilter(arg);
                System.out.println("検索対象種別を変更しました: " + this.typeFilter);
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":scope")) {
                String arg = trimmed.substring(":scope".length()).trim();
                this.searchScope = SearchScope.parse(arg);
                System.out.println("AND検索スコープを変更しました: " + this.searchScope);
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":dir")) {
                String arg = trimmed.substring(":dir".length()).trim();
                if ("clear".equalsIgnoreCase(arg)) {
                    this.includeDirs.clear();
                    System.out.println("対象フォルダ指定をクリアしました。");
                } else if (!arg.isEmpty()) {
                    this.includeDirs.add(arg);
                    System.out.println("対象フォルダを追加しました: " + this.includeDirs);
                } else {
                    System.out.println("現在の対象フォルダ: " + this.includeDirs + " (解除は ':dir clear')");
                }
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":exdir")) {
                String arg = trimmed.substring(":exdir".length()).trim();
                if ("clear".equalsIgnoreCase(arg)) {
                    this.excludeDirs.clear();
                    System.out.println("除外フォルダ指定をクリアしました。");
                } else if (!arg.isEmpty()) {
                    this.excludeDirs.add(arg);
                    System.out.println("除外フォルダを追加しました: " + this.excludeDirs);
                } else {
                    System.out.println("現在の除外フォルダ: " + this.excludeDirs + " (解除は ':exdir clear')");
                }
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":kwmode")) {
                String arg = trimmed.substring(":kwmode".length()).trim();
                this.exportKeywordMode = ExportKeywordMode.parse(arg);
                System.out.println("CSVファイル名キーワード付与モードを変更しました: " + this.exportKeywordMode);
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":export")) {
                if (lastResult == null || lastResult.isEmpty()) {
                    System.out.println("出力可能な直前の検索結果がありません。");
                    continue;
                }
                String fileArg = trimmed.substring(":export".length()).trim();
                Path outPath = resolveExportPath(
                        fileArg.isEmpty() ? null : fileArg,
                        lastResult.positiveKeywords);
                exportCsv(lastResult, outPath);
                continue;
            }

            try {
                reloadIfChanged();
            } catch (IOException ignored) {
                // 再読込失敗時は現在のリーダーで継続
            }

            lastResult = search(trimmed);
            printSearchResult(lastResult);
        }
    }

    /**
     * コンソールへ検索結果を表示する（表示上限件数のみを遅延展開する）。
     */
    public void printSearchResult(SearchResult result) throws IOException {
        int fetched = result.getFetchedCount();
        String hitSuffix = result.totalHitsApproximate ? "+ 件" : " 件";
        int displayLimit = (consoleMaxDisplay <= 0)
                ? fetched
                : Math.min(consoleMaxDisplay, fetched);

        System.out.println("------------------------------------------------------------------------");
        System.out.println("検索語: \"" + result.rawQuery + "\"  |  対象: " + typeFilter
                + "  |  単位: " + result.scope
                + "  |  ヒット数: " + result.totalHits + hitSuffix
                + " (取得上限内: " + fetched + " 件 / 表示: " + displayLimit + " 件)"
                + "  |  検索時間: " + result.elapsedMs + " ms");
        if (!includeDirs.isEmpty()) {
            System.out.println("対象フォルダ: " + includeDirs);
        }
        if (!excludeDirs.isEmpty()) {
            System.out.println("除外フォルダ: " + excludeDirs);
        }
        System.out.println("------------------------------------------------------------------------");

        if (fetched == 0) {
            System.out.println("該当するデータが見つかりませんでした。");
            return;
        }

        for (int i = 0; i < displayLimit; i++) {
            SearchHit hit = getHit(result, i);
            System.out.println("[" + (i + 1) + "] " + hit.filePath);
            System.out.println("    シート: " + hit.sheetName + "  |  位置: " + hit.location);
            String snippet = buildHighlightedSnippet(
                    hit.content, result.positiveKeywords, maxSnippetLength, useAnsiColor);
            System.out.println("    内容  : " + snippet);
        }

        boolean truncatedByConsole = fetched > displayLimit;
        boolean truncatedByMaxResults = result.totalHits > fetched
                || (result.totalHitsApproximate && fetched >= maxResults);

        if (truncatedByConsole || truncatedByMaxResults) {
            System.out.println("------------------------------------------------------------------------");
        }
        if (truncatedByConsole) {
            System.out.println("※ コンソール表示は上位 " + displayLimit + " 件に制限しています（取得件数: "
                    + fetched + " 件）。CSV出力時は ':export' または '-o' を使用してください。");
        }
        if (truncatedByMaxResults) {
            System.out.println("※ 注意: 該当件数が最大取得上限（" + maxResults + " 件）を超過しているため、"
                    + "CSV出力も上位 " + fetched + " 件で打ち切られます。"
                    + "全件必要な場合は search4excel.conf の search.max.results を引き上げてください。");
        }
    }

    /**
     * CSV出力先ファイルパスを決定する（キーワード自動付与＋同名存在時は末尾 _1, _2...）。
     */
    public Path resolveExportPath(String requestedPath, List<String> positiveKeywords) {
        Path parentDir;
        String baseStem;
        String ext;

        if (requestedPath == null || requestedPath.trim().isEmpty()) {
            parentDir = exportDir != null ? exportDir : Paths.get(".");
            baseStem = exportBaseName;
            ext = ".csv";
        } else {
            Path p = Paths.get(requestedPath.trim());
            parentDir = p.getParent() != null ? p.getParent() : (exportDir != null ? exportDir : Paths.get("."));
            String rawName = p.getFileName().toString();
            int dot = rawName.lastIndexOf('.');
            if (dot > 0) {
                baseStem = rawName.substring(0, dot);
                ext = rawName.substring(dot);
            } else {
                baseStem = rawName;
                ext = ".csv";
            }
        }

        String keywordSuffix = buildKeywordFilenameSuffix(positiveKeywords, exportKeywordMode);
        String stemWithKeyword = baseStem + keywordSuffix;

        Path candidate = parentDir.resolve(stemWithKeyword + ext);
        if (!Files.exists(candidate)) {
            return candidate;
        }

        int seq = 1;
        while (true) {
            Path numbered = parentDir.resolve(stemWithKeyword + "_" + seq + ext);
            if (!Files.exists(numbered)) {
                return numbered;
            }
            seq++;
        }
    }

    private static String buildKeywordFilenameSuffix(List<String> keywords, ExportKeywordMode mode) {
        if (mode == ExportKeywordMode.NONE || keywords == null || keywords.isEmpty()) {
            return "";
        }
        StringBuilder sb = new StringBuilder();
        int count = (mode == ExportKeywordMode.FIRST) ? 1 : keywords.size();
        for (int i = 0; i < count; i++) {
            String safe = sanitizeForFilename(keywords.get(i));
            if (safe.isEmpty()) {
                continue;
            }
            if (sb.length() + 1 + safe.length() > MAX_EXPORT_KEYWORD_SUFFIX_LEN) {
                int remain = MAX_EXPORT_KEYWORD_SUFFIX_LEN - sb.length() - 1;
                if (remain > 0) {
                    sb.append('_').append(safe.substring(0, remain));
                }
                break;
            }
            sb.append('_').append(safe);
        }
        return sb.toString();
    }

    private static String sanitizeForFilename(String raw) {
        if (raw == null) {
            return "";
        }
        StringBuilder sb = new StringBuilder(raw.length());
        for (int i = 0; i < raw.length(); i++) {
            char c = raw.charAt(i);
            if (c < 0x20 || c == '\\' || c == '/' || c == ':' || c == '*'
                    || c == '?' || c == '"' || c == '<' || c == '>' || c == '|'
                    || c == ' ' || c == '\u3000' || c == '\t') {
                sb.append('_');
            } else {
                sb.append(c);
            }
        }
        int end = sb.length();
        while (end > 0 && (sb.charAt(end - 1) == '.' || sb.charAt(end - 1) == '_')) {
            end--;
        }
        int start = 0;
        while (start < end && sb.charAt(start) == '_') {
            start++;
        }
        return sb.substring(start, end);
    }

    /**
     * 検索結果をUTF-8（BOM付き）CSVとして出力する（このタイミングで全取得件数を展開する）。
     */
    public void exportCsv(SearchResult result, Path outputPath) {
        try {
            Path parent = outputPath.toAbsolutePath().getParent();
            if (parent != null) {
                Files.createDirectories(parent);
            }
            int fetched = result.getFetchedCount();
            try (FileOutputStream fos = new FileOutputStream(outputPath.toFile());
                 BufferedWriter bw = new BufferedWriter(new OutputStreamWriter(fos, StandardCharsets.UTF_8))) {
                bw.write('\uFEFF');
                bw.write("No,フォルダ,ファイル名,ファイルパス,シート名,位置,種別,内容");
                bw.newLine();

                for (int i = 0; i < fetched; i++) {
                    SearchHit hit = getHit(result, i);
                    bw.write(Integer.toString(i + 1));
                    bw.write(',');
                    bw.write(csvEscape(hit.dirPath));
                    bw.write(',');
                    bw.write(csvEscape(hit.fileName));
                    bw.write(',');
                    bw.write(csvEscape(hit.filePath));
                    bw.write(',');
                    bw.write(csvEscape(hit.sheetName));
                    bw.write(',');
                    bw.write(csvEscape(hit.location));
                    bw.write(',');
                    bw.write(csvEscape(hit.itemType));
                    bw.write(',');
                    bw.write(csvEscape(hit.content));
                    bw.newLine();
                }
            }
            System.out.println("CSV出力完了: " + outputPath.toAbsolutePath() + " (" + fetched + " 件)");
        } catch (IOException e) {
            System.err.println("CSV出力エラー: " + e.getMessage());
        }
    }

    /**
     * 方式3-A: 列座標マップ（"B:0:4;D:5:12"）と検索ヒット範囲を照合し、
     * ヒットしたセルの正確な列記号＋行番号（例: "D12" や "B12, G12"）を解決する。
     */
    private static String resolveHitLocation(
            String storedLocation,
            String rowNumStr,
            String colMap,
            String content,
            List<String> positiveKeywords) {
        if (colMap == null || colMap.isEmpty() || rowNumStr == null || rowNumStr.isEmpty()) {
            return storedLocation;
        }

        MatchAnalysis analysis = analyzeMatches(content, positiveKeywords);
        if (analysis.matchSpans.isEmpty()) {
            return storedLocation;
        }

        Set<String> matchedCols = new LinkedHashSet<String>();
        String[] entries = colMap.split(";");
        for (String entry : entries) {
            int c1 = entry.indexOf(':');
            if (c1 <= 0) {
                continue;
            }
            int c2 = entry.indexOf(':', c1 + 1);
            if (c2 <= c1 + 1) {
                continue;
            }
            String colLetters = entry.substring(0, c1);
            int colStart = parseIntOrDefault(entry.substring(c1 + 1, c2), -1);
            int colEnd = parseIntOrDefault(entry.substring(c2 + 1), -1);
            if (colStart < 0 || colEnd <= colStart) {
                continue;
            }

            for (int[] span : analysis.matchSpans) {
                if (span[0] < colEnd && span[1] > colStart) {
                    matchedCols.add(colLetters + rowNumStr);
                    break;
                }
            }
        }

        if (matchedCols.isEmpty()) {
            return storedLocation;
        }
        StringBuilder sb = new StringBuilder();
        for (String coord : matchedCols) {
            if (sb.length() > 0) {
                sb.append(", ");
            }
            sb.append(coord);
        }
        return sb.toString();
    }

    /**
     * NFKC正規化・波ダッシュ統一・大小文字無視およびセル内空白無視で
     * テキスト内の全ヒット位置とハイライトマスクを算出する。
     */
    private static MatchAnalysis analyzeMatches(String original, List<String> keywords) {
        if (original == null || original.isEmpty()) {
            return new MatchAnalysis(new boolean[0], -1, new ArrayList<int[]>());
        }

        StringBuilder normBuilder = new StringBuilder(original.length());
        List<Integer> startMap = new ArrayList<Integer>(original.length());
        List<Integer> endMap = new ArrayList<Integer>(original.length());

        StringBuilder compactBuilder = new StringBuilder(original.length());
        List<Integer> compactStartMap = new ArrayList<Integer>(original.length());
        List<Integer> compactEndMap = new ArrayList<Integer>(original.length());
        boolean compactPendingSpace = false;
        char compactLastNonSpace = 0;

        int i = 0;
        while (i < original.length()) {
            int clusterStart = i;
            i++;
            while (i < original.length() && isClusterContinuation(original.charAt(i))) {
                i++;
            }
            int clusterEnd = i;
            String cluster = original.substring(clusterStart, clusterEnd);
            String normCluster = JapaneseExcelAnalyzer.normalizeJapaneseSymbols(
                    Normalizer.normalize(cluster, Normalizer.Form.NFKC)).toLowerCase(Locale.ROOT);
            for (int k = 0; k < normCluster.length(); k++) {
                char nc = normCluster.charAt(k);
                normBuilder.append(nc);
                startMap.add(Integer.valueOf(clusterStart));
                endMap.add(Integer.valueOf(clusterEnd));
                if (isIgnorableSpace(nc)) {
                    if (compactBuilder.length() > 0) {
                        compactPendingSpace = true;
                    }
                } else {
                    if (compactPendingSpace) {
                        // 空白の前後が共に数字の場合は日付や数値の粘着誤ハイライトを防ぐため区切りを挿入
                        if (isAsciiDigit(compactLastNonSpace) && isAsciiDigit(nc)) {
                            compactBuilder.append(XlsxShapeExtractor.CELL_BOUNDARY_SEP);
                            compactStartMap.add(Integer.valueOf(clusterStart));
                            compactEndMap.add(Integer.valueOf(clusterStart));
                        }
                        compactPendingSpace = false;
                    }
                    compactBuilder.append(nc);
                    compactStartMap.add(Integer.valueOf(clusterStart));
                    compactEndMap.add(Integer.valueOf(clusterEnd));
                    compactLastNonSpace = nc;
                }
            }
        }

        String normText = normBuilder.toString();
        String compactText = compactBuilder.toString();
        boolean[] highlightMask = new boolean[original.length()];
        List<int[]> matchSpans = new ArrayList<int[]>();
        int firstMatchOrigPos = -1;

        for (String kw : keywords) {
            boolean isWholeDateQuery = tryCanonicalPaddedDate(kw) != null;
            List<String> kwVariants = expandQueryDateVariants(kw);
            for (String kwItem : kwVariants) {
                String normKw = JapaneseExcelAnalyzer.normalizeText(kwItem).toLowerCase(Locale.ROOT);
                if (normKw.isEmpty()) {
                    continue;
                }
                boolean foundNormal = false;
                int searchFrom = 0;
                while (true) {
                    int found = normText.indexOf(normKw, searchFrom);
                    if (found < 0) {
                        break;
                    }
                    int matchEndPos = found + normKw.length();
                    // 日付検索時は "2025/4/1" が "2025/4/10" の先頭に誤一致しないよう直後数字を除外
                    if (isWholeDateQuery && isDateBoundaryViolation(normText, found, matchEndPos)) {
                        searchFrom = found + 1;
                        continue;
                    }
                    foundNormal = true;
                    int origStart = startMap.get(found).intValue();
                    int origEnd = endMap.get(matchEndPos - 1).intValue();
                    matchSpans.add(new int[] { origStart, origEnd });
                    if (firstMatchOrigPos < 0 || origStart < firstMatchOrigPos) {
                        firstMatchOrigPos = origStart;
                    }
                    for (int p = origStart; p < origEnd && p < highlightMask.length; p++) {
                        highlightMask[p] = true;
                    }
                    searchFrom = matchEndPos;
                }

                // 通常テキストで見つからなかった場合（セル内改行・全角スペース跨ぎヒット）は圧縮テキスト上で位置特定
                if (!foundNormal && !containsAnyWhitespace(normKw)) {
                    int cFrom = 0;
                    while (true) {
                        int found = compactText.indexOf(normKw, cFrom);
                        if (found < 0) {
                            break;
                        }
                        int matchEndPos = found + normKw.length();
                        if (isWholeDateQuery && isDateBoundaryViolation(compactText, found, matchEndPos)) {
                            cFrom = found + 1;
                            continue;
                        }
                        int origStart = compactStartMap.get(found).intValue();
                        int origEnd = compactEndMap.get(matchEndPos - 1).intValue();
                        matchSpans.add(new int[] { origStart, origEnd });
                        if (firstMatchOrigPos < 0 || origStart < firstMatchOrigPos) {
                            firstMatchOrigPos = origStart;
                        }
                        for (int p = origStart; p < origEnd && p < highlightMask.length; p++) {
                            highlightMask[p] = true;
                        }
                        cFrom = matchEndPos;
                    }
                }
            }
        }

        return new MatchAnalysis(highlightMask, firstMatchOrigPos, matchSpans);
    }

    private static boolean isDateBoundaryViolation(String text, int start, int end) {
        if (start > 0 && isAsciiDigit(text.charAt(start - 1))) {
            return true;
        }
        if (end < text.length() && isAsciiDigit(text.charAt(end))) {
            return true;
        }
        return false;
    }

    private static boolean isAsciiDigit(char c) {
        return c >= '0' && c <= '9';
    }

    /**
     * 日付形式の検索語に対して相互表記（2025/04/01, 2025/4/1, 2025年4月1日, 2025-04-01等）を展開し、
     * ハイライト表示および列記号解決が表記差異を超えて機能するようにする。
     */
    private static List<String> expandQueryDateVariants(String kw) {
        List<String> list = new ArrayList<String>(5);
        list.add(kw);
        String norm = JapaneseExcelAnalyzer.normalizeText(kw).trim();
        Matcher m = DATE_QUERY_PATTERN.matcher(norm);
        if (m.matches()) {
            String year = m.group(1);
            int month = Integer.parseInt(m.group(2));
            int day = Integer.parseInt(m.group(3));
            addUnique(list, String.format(Locale.ROOT, "%s/%02d/%02d", year, Integer.valueOf(month), Integer.valueOf(day)));
            addUnique(list, year + "/" + month + "/" + day);
            addUnique(list, year + "年" + month + "月" + day + "日");
            addUnique(list, String.format(Locale.ROOT, "%s年%02d月%02d日", year, Integer.valueOf(month), Integer.valueOf(day)));
            addUnique(list, String.format(Locale.ROOT, "%s-%02d-%02d", year, Integer.valueOf(month), Integer.valueOf(day)));
        }
        return list;
    }

    private static void addUnique(List<String> list, String v) {
        if (!list.contains(v)) {
            list.add(v);
        }
    }

    static String buildHighlightedSnippet(
            String original,
            List<String> keywords,
            int maxLen,
            boolean ansi) {
        if (original == null || original.isEmpty()) {
            return "";
        }

        MatchAnalysis analysis = analyzeMatches(original, keywords);
        int windowStart = 0;
        int windowEnd = original.length();
        if (maxLen > 0 && original.length() > maxLen) {
            int center = analysis.firstMatchOrigPos >= 0 ? analysis.firstMatchOrigPos : 0;
            int lead = Math.min(40, maxLen / 4);
            windowStart = Math.max(0, center - lead);
            windowEnd = Math.min(original.length(), windowStart + maxLen);
            if (windowEnd - windowStart < maxLen) {
                windowStart = Math.max(0, windowEnd - maxLen);
            }
        }

        String openMark = ansi ? ANSI_HIGHLIGHT_START : "【";
        String closeMark = ansi ? ANSI_HIGHLIGHT_END : "】";

        StringBuilder out = new StringBuilder();
        if (windowStart > 0) {
            out.append("...");
        }
        boolean inHighlight = false;
        for (int p = windowStart; p < windowEnd; p++) {
            if (analysis.highlightMask[p] && !inHighlight) {
                out.append(openMark);
                inHighlight = true;
            } else if (!analysis.highlightMask[p] && inHighlight) {
                out.append(closeMark);
                inHighlight = false;
            }
            out.append(original.charAt(p));
        }
        if (inHighlight) {
            out.append(closeMark);
        }
        if (windowEnd < original.length()) {
            out.append("...");
        }
        return out.toString();
    }

    private static boolean isClusterContinuation(char c) {
        if (c == '\uFF9E' || c == '\uFF9F') {
            return true;
        }
        if (Character.isLowSurrogate(c)) {
            return true;
        }
        int type = Character.getType(c);
        return type == Character.NON_SPACING_MARK
                || type == Character.COMBINING_SPACING_MARK
                || type == Character.ENCLOSING_MARK;
    }

    private static boolean isIgnorableSpace(char c) {
        return c == ' ' || c == '\t' || c == '\r' || c == '\n' || c == '\u3000' || c == '\u00A0';
    }

    private static boolean containsAnyWhitespace(String s) {
        for (int i = 0; i < s.length(); i++) {
            if (isIgnorableSpace(s.charAt(i))) {
                return true;
            }
        }
        return false;
    }

    /**
     * 入力クエリを肯定語と除外語へ分割する。
     * 半角・全角スペース区切り、二重引用符 "..."、および除外フレーズ -"旧 版" に対応する。
     */
    public static ParsedKeywords parseKeywords(String rawQuery) {
        ParsedKeywords parsed = new ParsedKeywords();
        if (rawQuery == null) {
            return parsed;
        }

        StringBuilder current = new StringBuilder();
        boolean inQuote = false;
        boolean inToken = false;
        boolean negated = false;

        for (int i = 0; i < rawQuery.length(); i++) {
            char c = rawQuery.charAt(i);
            if (!inToken && !inQuote && isIgnorableSpace(c)) {
                continue;
            }
            if (!inToken && !inQuote && c == '-') {
                // 直後に空白以外の文字が続く場合のみ除外修飾子として扱う（-"旧 版" にも対応）
                if (i + 1 < rawQuery.length() && !isIgnorableSpace(rawQuery.charAt(i + 1))) {
                    negated = true;
                    inToken = true;
                    continue;
                }
            }
            if (c == '"') {
                inQuote = !inQuote;
                inToken = true;
            } else if (!inQuote && isIgnorableSpace(c)) {
                flushParsedToken(parsed, current.toString(), negated);
                current.setLength(0);
                inToken = false;
                negated = false;
            } else {
                inToken = true;
                current.append(c);
            }
        }
        flushParsedToken(parsed, current.toString(), negated);
        return parsed;
    }

    private static void flushParsedToken(ParsedKeywords parsed, String token, boolean negated) {
        if (token == null || token.isEmpty()) {
            return;
        }
        if (negated) {
            parsed.negative.add(token);
        } else {
            parsed.positive.add(token);
        }
    }

    private static String joinQueryLines(List<String> lines) {
        if (lines == null || lines.isEmpty()) {
            return "";
        }
        StringBuilder sb = new StringBuilder();
        for (String line : lines) {
            if (line == null || line.trim().isEmpty()) {
                continue;
            }
            if (sb.length() > 0) {
                sb.append(' ');
            }
            sb.append(line.trim());
        }
        return sb.toString();
    }

    private void printBanner() {
        System.out.println("========================================================================");
        System.out.println("  Excel 高速全文検索クライアント (列座標・日付・図形・コメント・ファイル名対応)");
        System.out.println("========================================================================");
        System.out.println("  ※ 半角/全角カナ・英数字・波ダッシュ（〜/～）・セル内改行を吸収して検索します");
        System.out.println("  ※ スペース区切りでAND検索、先頭「-」で除外検索、\":help\" でコマンド一覧");
    }

    private void printStats() {
        int numDocs = reader != null ? reader.numDocs() : 0;
        File manifestFile = indexDir.resolve(ExcelIncrementalIndexer.MANIFEST_FILE_NAME).toFile();
        String updatedAt = manifestFile.isFile()
                ? new SimpleDateFormat("yyyy-MM-dd HH:mm:ss").format(new Date(manifestFile.lastModified()))
                : "未作成";
        System.out.println("  [インデックス情報] 登録レコード: " + numDocs
                + " 件 | 最終更新: " + updatedAt
                + " | 最大取得: " + maxResults + " 件"
                + " | 最大文字数: " + (maxSnippetLength == 0 ? "無制限" : maxSnippetLength)
                + " | 対象: " + typeFilter
                + " | 単位: " + searchScope);
        if (!includeDirs.isEmpty()) {
            System.out.println("  [対象フォルダ] " + includeDirs);
        }
        if (!excludeDirs.isEmpty()) {
            System.out.println("  [除外フォルダ] " + excludeDirs);
        }
    }

    private static void printInteractiveHelp() {
        System.out.println("--- 操作コマンド一覧 ---");
        System.out.println("  <キーワード>                          部分一致検索（スペースAND、-語句 / -\"語 句\" で除外）");
        System.out.println("  \"<語句 語句>\"                         スペースを含む完全連続一致検索");
        System.out.println("  :scope <row|file>                     AND検索の適用単位（ROW:同一行 / FILE:同一ファイル）");
        System.out.println("  :dir <フォルダ | clear>               対象フォルダを追加／解除");
        System.out.println("  :exdir <フォルダ/パターン | clear>     除外フォルダを追加／解除");
        System.out.println("  :type <all|cell|shape|comment|file>   検索対象種別の絞り込み");
        System.out.println("  :limit <件数>                         最大検索件数の変更（既定: 20000）");
        System.out.println("  :snippet <文字数>                     コンソール表示文字数の変更（0で無制限）");
        System.out.println("  :kwmode <none|first|all>              CSVファイル名のキーワード付与モード変更");
        System.out.println("  :export [ファイル名]                  直前の検索結果をUTF-8(BOM付) CSVへ出力");
        System.out.println("  :reload                               最新インデックスを再読込");
        System.out.println("  :stats                                インデックス統計・現在条件を表示");
        System.out.println("  :quit / :exit                         終了");
    }

    private static void printUsage() {
        System.out.println("使用方法: java -cp \"classes;lib/*\" ExcelFastSearcher [オプション]");
        System.out.println("  --config,       -c  <file>  全体設定ファイル（既定: search4excel.conf）");
        System.out.println("  --query-config, -qc <file>  検索条件設定ファイル（既定: search_query.conf）");
        System.out.println("  --index,        -i  <dir>   インデックスフォルダ（既定: index_data）");
        System.out.println("  --query,        -q  <kw>    検索キーワード（複数回指定可・スペースAND対応）");
        System.out.println("  --scope,        -s  <scope> AND検索単位（row / file、既定: row）");
        System.out.println("  --dir,          -d  <dir>   対象フォルダ絞り込み（複数回指定可）");
        System.out.println("  --exclude-dir,  -x  <pat>   除外フォルダ指定（複数回指定可）");
        System.out.println("  --type,         -t  <type>  検索対象種別（all / cell / shape / comment / file）");
        System.out.println("  --limit,        -n  <num>   最大検索件数（既定: 20000）");
        System.out.println("  --console-limit     <num>   コンソール最大表示件数（0で全件）");
        System.out.println("  --snippet           <num>   コンソール最大表示文字数（0で無制限）");
        System.out.println("  --export,       -o  <file>  CSV出力先（AUTO で設定ファイルの規則に従い自動命名）");
        System.out.println("  --keyword-mode      <mode>  出力名キーワード付与（none / first / all）");
        System.out.println("  --interactive               search_query.conf に語句があっても対話モードで起動");
        System.out.println("  --no-color                  ANSIカラー強調を無効化し【】強調を使用");
    }

    private static String normalizeTypeFilter(String raw) {
        if (raw == null || raw.trim().isEmpty()) {
            return "ALL";
        }
        String upper = raw.trim().toUpperCase(Locale.ROOT);
        if ("CELL".equals(upper)
                || "SHAPE".equals(upper)
                || "COMMENT".equals(upper)
                || "FILE".equals(upper)) {
            return upper;
        }
        return "ALL";
    }

    private static String csvEscape(String value) {
        if (value == null) {
            return "\"\"";
        }
        String escaped = value.replace("\"", "\"\"");
        return "\"" + escaped + "\"";
    }

    private static String safeValue(String s) {
        return s == null ? "" : s;
    }

    private static int parseIntOrDefault(String s, int def) {
        try {
            return Integer.parseInt(s);
        } catch (NumberFormatException e) {
            return def;
        }
    }

    private static String getConsoleCharset() {
        String enc = System.getProperty("sun.stdin.encoding");
        if (enc == null || enc.isEmpty()) {
            enc = System.getProperty("file.encoding", "UTF-8");
        }
        return enc;
    }
}
