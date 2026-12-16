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
import java.util.List;
import java.util.Locale;

import org.apache.lucene.analysis.Analyzer;
import org.apache.lucene.document.Document;
import org.apache.lucene.index.DirectoryReader;
import org.apache.lucene.index.IndexNotFoundException;
import org.apache.lucene.index.Term;
import org.apache.lucene.search.BooleanClause;
import org.apache.lucene.search.BooleanQuery;
import org.apache.lucene.search.IndexSearcher;
import org.apache.lucene.search.Query;
import org.apache.lucene.search.ScoreDoc;
import org.apache.lucene.search.TermQuery;
import org.apache.lucene.search.TopDocs;
import org.apache.lucene.search.TotalHits;
import org.apache.lucene.store.Directory;
import org.apache.lucene.store.FSDirectory;
import org.apache.lucene.util.QueryBuilder;

/**
 * ローカルLuceneインデックスに対するミリ秒級高速検索クライアント。
 * <p>
 * 元のExcelファイルには一切アクセスせず、事前構築済みのインデックスを検索する。
 * 半角/全角カタカナ・英数字をNFKC正規化で透過的に一致させ、
 * 連続フレーズクエリ（QueryBuilder.createPhraseQuery）により語順通りの高精度検索を実現する。
 * </p>
 */
public class ExcelFastSearcher {

    /** 既定の最大表示件数 */
    private static final int DEFAULT_LIMIT = 100;

    /** 結果抜粋表示時の最大文字数 */
    private static final int MAX_SNIPPET_LENGTH = 160;

    /** ANSIハイライト開始・終了コード（黄色太字） */
    private static final String ANSI_HIGHLIGHT_START = "\u001B[1;33m";
    private static final String ANSI_HIGHLIGHT_END = "\u001B[0m";

    /**
     * 検索結果1件を表すデータクラス。
     */
    public static final class SearchHit {
        final String filePath;
        final String fileName;
        final String sheetName;
        final String location;
        final String itemType;
        final String content;
        final float score;

        SearchHit(String filePath, String fileName, String sheetName,
                  String location, String itemType, String content, float score) {
            this.filePath = filePath;
            this.fileName = fileName;
            this.sheetName = sheetName;
            this.location = location;
            this.itemType = itemType;
            this.content = content;
            this.score = score;
        }
    }

    /**
     * 検索結果をまとめて保持するコンテナ。
     */
    private static final class SearchResult {
        final String rawQuery;
        final List<String> keywords;
        final long totalHits;
        final boolean totalHitsApproximate;
        final long elapsedMs;
        final List<SearchHit> hits;

        SearchResult(String rawQuery, List<String> keywords, long totalHits,
                     boolean totalHitsApproximate, long elapsedMs, List<SearchHit> hits) {
            this.rawQuery = rawQuery;
            this.keywords = keywords;
            this.totalHits = totalHits;
            this.totalHitsApproximate = totalHitsApproximate;
            this.elapsedMs = elapsedMs;
            this.hits = hits;
        }
    }

    private final Path indexDir;
    private final Analyzer analyzer;
    private final QueryBuilder queryBuilder;
    private Directory directory;
    private DirectoryReader reader;
    private IndexSearcher searcher;

    private int maxResults;
    private String typeFilter;
    private boolean useAnsiColor;

    public ExcelFastSearcher(Path indexDir, int maxResults, String typeFilter, boolean useAnsiColor) {
        this.indexDir = indexDir;
        this.analyzer = new JapaneseExcelAnalyzer();
        this.queryBuilder = new QueryBuilder(this.analyzer);
        this.maxResults = Math.max(1, maxResults);
        this.typeFilter = normalizeTypeFilter(typeFilter);
        this.useAnsiColor = useAnsiColor;
    }

    public static void main(String[] args) {
        Path indexDir = Paths.get("index_data");
        String singleQuery = null;
        String exportPath = null;
        String typeFilter = "ALL";
        int limit = DEFAULT_LIMIT;
        boolean useAnsiColor = true;

        for (int i = 0; i < args.length; i++) {
            String arg = args[i];
            if ("--index".equals(arg) || "-i".equals(arg)) {
                if (i + 1 < args.length) {
                    indexDir = Paths.get(args[++i]);
                }
            } else if ("--query".equals(arg) || "-q".equals(arg)) {
                if (i + 1 < args.length) {
                    singleQuery = args[++i];
                }
            } else if ("--limit".equals(arg) || "-n".equals(arg)) {
                if (i + 1 < args.length) {
                    limit = parseIntOrDefault(args[++i], DEFAULT_LIMIT);
                }
            } else if ("--type".equals(arg) || "-t".equals(arg)) {
                if (i + 1 < args.length) {
                    typeFilter = args[++i];
                }
            } else if ("--export".equals(arg) || "-o".equals(arg)) {
                if (i + 1 < args.length) {
                    exportPath = args[++i];
                }
            } else if ("--no-color".equals(arg)) {
                useAnsiColor = false;
            } else if ("--help".equals(arg) || "-h".equals(arg)) {
                printUsage();
                return;
            } else if (!arg.startsWith("-") && singleQuery == null) {
                singleQuery = arg;
            }
        }

        ExcelFastSearcher app = new ExcelFastSearcher(indexDir, limit, typeFilter, useAnsiColor);
        try {
            app.open();
            if (singleQuery != null && !singleQuery.trim().isEmpty()) {
                SearchResult result = app.search(singleQuery);
                app.printSearchResult(result);
                if (exportPath != null && !exportPath.trim().isEmpty()) {
                    app.exportCsv(result, Paths.get(exportPath));
                }
            } else {
                app.runInteractive();
            }
        } catch (IndexNotFoundException e) {
            System.err.println("エラー: インデックスが見つかりません (" + indexDir.toAbsolutePath() + ")");
            System.err.println("先に run_indexer.bat を実行してインデックスを構築してください。");
            System.exit(1);
        } catch (Exception e) {
            System.err.println("エラー: " + e.getMessage());
            System.exit(1);
        } finally {
            app.close();
        }
    }

    /**
     * Luceneインデックスを読み取り専用でオープンする。
     */
    public void open() throws IOException {
        if (!Files.isDirectory(indexDir)) {
            throw new IndexNotFoundException("インデックスフォルダが存在しません: " + indexDir.toAbsolutePath());
        }
        this.directory = FSDirectory.open(indexDir);
        this.reader = DirectoryReader.open(directory);
        this.searcher = new IndexSearcher(reader);
    }

    /**
     * バックグラウンド更新された最新インデックスを再読み込みする。
     */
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

    /**
     * リソースをクローズする。
     */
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
     * 指定キーワードでインデックスを高速検索する。
     * 空白区切りの複数キーワードはAND検索、二重引用符で囲んだ語句は完全連続一致として処理する。
     */
    public SearchResult search(String rawQuery) throws IOException {
        long startNs = System.nanoTime();
        List<String> keywords = splitKeywords(rawQuery);
        if (keywords.isEmpty()) {
            return new SearchResult(rawQuery, keywords, 0L, false, 0L, new ArrayList<SearchHit>());
        }

        BooleanQuery.Builder boolBuilder = new BooleanQuery.Builder();
        int validTermCount = 0;

        for (String keyword : keywords) {
            Query phraseQuery = queryBuilder.createPhraseQuery(ExcelIncrementalIndexer.FIELD_CONTENT, keyword);
            if (phraseQuery != null) {
                boolBuilder.add(phraseQuery, BooleanClause.Occur.MUST);
                validTermCount++;
            }
        }

        if (validTermCount == 0) {
            long elapsedMs = (System.nanoTime() - startNs) / 1_000_000L;
            return new SearchResult(rawQuery, keywords, 0L, false, elapsedMs, new ArrayList<SearchHit>());
        }

        if (!"ALL".equals(typeFilter)) {
            boolBuilder.add(
                    new TermQuery(new Term(ExcelIncrementalIndexer.FIELD_ITEM_TYPE, typeFilter)),
                    BooleanClause.Occur.FILTER);
        }

        Query finalQuery = boolBuilder.build();
        TopDocs topDocs = searcher.search(finalQuery, maxResults);

        List<SearchHit> hits = new ArrayList<SearchHit>(topDocs.scoreDocs.length);
        for (ScoreDoc sd : topDocs.scoreDocs) {
            Document doc = searcher.doc(sd.doc);
            hits.add(new SearchHit(
                    safeValue(doc.get(ExcelIncrementalIndexer.FIELD_FILE_PATH)),
                    safeValue(doc.get(ExcelIncrementalIndexer.FIELD_FILE_NAME)),
                    safeValue(doc.get(ExcelIncrementalIndexer.FIELD_SHEET_NAME)),
                    safeValue(doc.get(ExcelIncrementalIndexer.FIELD_LOCATION)),
                    safeValue(doc.get(ExcelIncrementalIndexer.FIELD_ITEM_TYPE)),
                    safeValue(doc.get(ExcelIncrementalIndexer.FIELD_CONTENT)),
                    sd.score));
        }

        long elapsedMs = (System.nanoTime() - startNs) / 1_000_000L;
        boolean approx = topDocs.totalHits.relation == TotalHits.Relation.GREATER_THAN_OR_EQUAL_TO;
        return new SearchResult(rawQuery, keywords, topDocs.totalHits.value, approx, elapsedMs, hits);
    }

    /**
     * 対話型検索コンソールを起動する。
     */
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
                boolean reloaded = reloadIfChanged();
                if (reloaded) {
                    System.out.println("最新のインデックスを再読み込みしました。");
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
                    System.out.println("最大表示件数を " + this.maxResults + " 件に変更しました。");
                } else {
                    System.out.println("指定例: :limit 200");
                }
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":type")) {
                String arg = trimmed.substring(":type".length()).trim();
                this.typeFilter = normalizeTypeFilter(arg);
                System.out.println("検索対象フィルタを変更しました: " + this.typeFilter);
                continue;
            }
            if (trimmed.toLowerCase(Locale.ROOT).startsWith(":export")) {
                if (lastResult == null || lastResult.hits.isEmpty()) {
                    System.out.println("出力可能な直前の検索結果がありません。");
                    continue;
                }
                String fileArg = trimmed.substring(":export".length()).trim();
                Path outPath;
                if (fileArg.isEmpty()) {
                    String ts = new SimpleDateFormat("yyyyMMdd_HHmmss").format(new Date());
                    outPath = Paths.get("search_result_" + ts + ".csv");
                } else {
                    outPath = Paths.get(fileArg);
                }
                exportCsv(lastResult, outPath);
                continue;
            }

            // インデックスがバックグラウンドで更新されていれば自動的に最新状態へ追従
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
     * 検索結果をコンソールへ整形・ハイライト出力する。
     */
    private void printSearchResult(SearchResult result) {
        String hitSuffix = result.totalHitsApproximate ? "+ 件" : " 件";
        System.out.println("------------------------------------------------------------------------");
        System.out.println("検索語: \"" + result.rawQuery + "\"  |  対象: " + typeFilter
                + "  |  ヒット数: " + result.totalHits + hitSuffix
                + " (表示: " + result.hits.size() + " 件)"
                + "  |  処理時間: " + result.elapsedMs + " ms");
        System.out.println("------------------------------------------------------------------------");

        if (result.hits.isEmpty()) {
            System.out.println("該当するデータが見つかりませんでした。");
            return;
        }

        int index = 1;
        for (SearchHit hit : result.hits) {
            System.out.println("[" + index + "] " + hit.filePath);
            System.out.println("    シート: " + hit.sheetName + "  |  位置: " + hit.location);
            String snippet = buildHighlightedSnippet(hit.content, result.keywords, useAnsiColor);
            System.out.println("    内容  : " + snippet);
            index++;
        }

        if (result.totalHits > result.hits.size()) {
            System.out.println("------------------------------------------------------------------------");
            System.out.println("※ 上位 " + result.hits.size() + " 件のみ表示しています。"
                    + "件数を増やす場合は ':limit 500' 等を実行してください。");
        }
    }

    /**
     * 検索結果をUTF-8（BOM付き）CSVとして出力する（Excelで文字化けせず直接開封可能）。
     */
    private void exportCsv(SearchResult result, Path outputPath) {
        try {
            Path parent = outputPath.toAbsolutePath().getParent();
            if (parent != null) {
                Files.createDirectories(parent);
            }
            try (FileOutputStream fos = new FileOutputStream(outputPath.toFile());
                 BufferedWriter bw = new BufferedWriter(new OutputStreamWriter(fos, StandardCharsets.UTF_8))) {
                // Excelでの日本語文字化け防止のためUTF-8 BOMを先頭に付与
                bw.write('\uFEFF');
                bw.write("No,ファイル名,ファイルパス,シート名,位置,種別,内容");
                bw.newLine();

                int no = 1;
                for (SearchHit hit : result.hits) {
                    bw.write(Integer.toString(no++));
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
            System.out.println("CSV出力完了: " + outputPath.toAbsolutePath()
                    + " (" + result.hits.size() + " 件)");
        } catch (IOException e) {
            System.err.println("CSV出力エラー: " + e.getMessage());
        }
    }

    /**
     * NFKC正規化および大小文字差異を吸収して、元テキスト内の該当箇所を正確にハイライト・抜粋する。
     */
    private static String buildHighlightedSnippet(String original, List<String> keywords, boolean ansi) {
        if (original == null || original.isEmpty()) {
            return "";
        }

        // 元文字列を結合クラスタ単位でNFKC小文字化し、元インデックスとの対応表を作成
        StringBuilder normBuilder = new StringBuilder(original.length());
        List<Integer> startMap = new ArrayList<Integer>(original.length());
        List<Integer> endMap = new ArrayList<Integer>(original.length());

        int i = 0;
        while (i < original.length()) {
            int clusterStart = i;
            i++;
            while (i < original.length() && isClusterContinuation(original.charAt(i))) {
                i++;
            }
            int clusterEnd = i;
            String cluster = original.substring(clusterStart, clusterEnd);
            String normCluster = Normalizer.normalize(cluster, Normalizer.Form.NFKC).toLowerCase(Locale.ROOT);
            for (int k = 0; k < normCluster.length(); k++) {
                normBuilder.append(normCluster.charAt(k));
                startMap.add(clusterStart);
                endMap.add(clusterEnd);
            }
        }

        String normText = normBuilder.toString();
        boolean[] highlightMask = new boolean[original.length()];
        int firstMatchOrigPos = -1;

        for (String kw : keywords) {
            String normKw = JapaneseExcelAnalyzer.normalizeText(kw).toLowerCase(Locale.ROOT);
            if (normKw.isEmpty()) {
                continue;
            }
            int searchFrom = 0;
            while (true) {
                int found = normText.indexOf(normKw, searchFrom);
                if (found < 0) {
                    break;
                }
                int origStart = startMap.get(found);
                int origEnd = endMap.get(found + normKw.length() - 1);
                if (firstMatchOrigPos < 0 || origStart < firstMatchOrigPos) {
                    firstMatchOrigPos = origStart;
                }
                for (int p = origStart; p < origEnd && p < highlightMask.length; p++) {
                    highlightMask[p] = true;
                }
                searchFrom = found + normKw.length();
            }
        }

        // 長文の場合は最初のヒット位置周辺を抜粋表示
        int windowStart = 0;
        int windowEnd = original.length();
        if (original.length() > MAX_SNIPPET_LENGTH) {
            int center = firstMatchOrigPos >= 0 ? firstMatchOrigPos : 0;
            windowStart = Math.max(0, center - 40);
            windowEnd = Math.min(original.length(), windowStart + MAX_SNIPPET_LENGTH);
            if (windowEnd - windowStart < MAX_SNIPPET_LENGTH) {
                windowStart = Math.max(0, windowEnd - MAX_SNIPPET_LENGTH);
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
            if (highlightMask[p] && !inHighlight) {
                out.append(openMark);
                inHighlight = true;
            } else if (!highlightMask[p] && inHighlight) {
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

    /**
     * 入力クエリを空白（半角・全角スペース）区切りで分割する。
     * 二重引用符 "..." 内はスペースを含めて1フレーズとして保持する。
     */
    private static List<String> splitKeywords(String rawQuery) {
        List<String> terms = new ArrayList<String>();
        if (rawQuery == null) {
            return terms;
        }
        StringBuilder current = new StringBuilder();
        boolean inQuote = false;
        for (int i = 0; i < rawQuery.length(); i++) {
            char c = rawQuery.charAt(i);
            if (c == '"') {
                inQuote = !inQuote;
            } else if (!inQuote && (c == ' ' || c == '\u3000' || c == '\t')) {
                if (current.length() > 0) {
                    terms.add(current.toString());
                    current.setLength(0);
                }
            } else {
                current.append(c);
            }
        }
        if (current.length() > 0) {
            terms.add(current.toString());
        }
        return terms;
    }

    private void printBanner() {
        System.out.println("========================================================================");
        System.out.println("  Excel 高速全文検索クライアント (セル・吹き出し・図形・コメント対応)");
        System.out.println("========================================================================");
        System.out.println("  ※ 半角/全角カナ・英数字を自動正規化して検索します (例: ﾃｽﾄ -> テスト)");
        System.out.println("  ※ スペース区切りでAND検索、\":help\" でコマンド一覧を表示します");
    }

    private void printStats() {
        int numDocs = reader != null ? reader.numDocs() : 0;
        File manifestFile = indexDir.resolve(ExcelIncrementalIndexer.MANIFEST_FILE_NAME).toFile();
        String updatedAt = manifestFile.isFile()
                ? new SimpleDateFormat("yyyy-MM-dd HH:mm:ss").format(new Date(manifestFile.lastModified()))
                : "未作成";
        System.out.println("  [インデックス情報] 登録レコード数: " + numDocs
                + " 件 | 最終更新: " + updatedAt
                + " | 表示上限: " + maxResults + " 件 | 対象: " + typeFilter);
    }

    private static void printInteractiveHelp() {
        System.out.println("--- 操作コマンド一覧 ---");
        System.out.println("  <キーワード>           部分一致検索（半角・全角スペース区切りでAND検索）");
        System.out.println("  \"<語句 語句>\"          スペースを含む完全連続一致検索");
        System.out.println("  :type <all|cell|shape|comment>  検索対象種別の絞り込み");
        System.out.println("  :limit <件数>          最大表示件数の変更（既定: 100）");
        System.out.println("  :export [ファイル名]   直前の検索結果をUTF-8(BOM付) CSVへ出力");
        System.out.println("  :reload                バックグラウンド更新後の最新インデックスを再読込");
        System.out.println("  :stats                 インデックス統計情報を表示");
        System.out.println("  :quit / :exit          終了");
    }

    private static void printUsage() {
        System.out.println("使用方法: java -cp \"classes;lib/*\" ExcelFastSearcher [オプション]");
        System.out.println("  --index, -i <dir>          インデックスフォルダ（既定: index_data）");
        System.out.println("  --query, -q <keyword>      単発検索キーワード（未指定時は対話モード）");
        System.out.println("  --type,  -t <all|cell|shape|comment>  検索対象種別（既定: all）");
        System.out.println("  --limit, -n <num>          最大表示件数（既定: 100）");
        System.out.println("  --export,-o <csv_file>     検索結果CSV出力先（単発検索時）");
        System.out.println("  --no-color                 ANSIカラー強調を無効化し【】強調を使用");
    }

    private static String normalizeTypeFilter(String raw) {
        if (raw == null || raw.trim().isEmpty()) {
            return "ALL";
        }
        String upper = raw.trim().toUpperCase(Locale.ROOT);
        if ("CELL".equals(upper) || "SHAPE".equals(upper) || "COMMENT".equals(upper)) {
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
