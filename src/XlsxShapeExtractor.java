import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.text.SimpleDateFormat;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Date;
import java.util.Deque;
import java.util.Enumeration;
import java.util.GregorianCalendar;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.function.Consumer;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

/**
 * .xlsx / .xlsm ファイルのセル本文（列座標マップ・日付フォーマット変換付き）・
 * 吹き出し・オートシェイプ・グループ化図形・グラフタイトル・SmartArt・セルコメントを、
 * 外部ライブラリを使わず JDK 標準の ZipFile および StAX（XMLStreamReader）のみで
 * 単一オープン・ストリーミング抽出するクラス。
 * <p>
 * XML破損や途中切断が発生した場合は例外を隠蔽せず上位へ通知し、
 * 不完全なデータでインデックス成功扱いにならないよう保証する。
 * </p>
 */
public class XlsxShapeExtractor {

    /** セル種別コード */
    public static final String TYPE_CELL = "CELL";

    /** 図形・吹き出し・グラフ・SmartArt種別コード */
    public static final String TYPE_SHAPE = "SHAPE";

    /** コメント種別コード */
    public static final String TYPE_COMMENT = "COMMENT";

    /** ファイル名種別コード */
    public static final String TYPE_FILE = "FILE";

    /** 抽出位置表示ラベル */
    public static final String LOCATION_SHAPE = "[吹き出し/図形]";
    public static final String LOCATION_CHART = "[グラフ]";
    public static final String LOCATION_SMARTART = "[SmartArt]";
    public static final String LOCATION_FILE_NAME = "[ファイル名]";

    /** シート名不明時の代替ラベル */
    private static final String UNKNOWN_SHEET_NAME = "[不明シート]";

    /** セル間境界を示す制御セパレータ（圧縮検索時の隣セル誤結合防止用） */
    public static final char CELL_BOUNDARY_SEP = '\u001F';

    /** 1行/1オブジェクトあたりの最大格納文字数 */
    public static final int MAX_CONTENT_LENGTH = 65536;

    /** 日付ゆらぎ展開用の正規表現（YYYY/M/D, YYYY-M-D, YYYY年M月D日） */
    private static final Pattern DATE_TEXT_PATTERN = Pattern.compile(
            "(?<!\\d)((?:19|20)\\d{2})[/\\-年](0?[1-9]|1[0-2])[/\\-月](0?[1-9]|[12]\\d|3[01])日?(?!\\d)");

    /**
     * 抽出された1件（セル行・図形・グラフ・SmartArt・セルコメント）を表す不変データクラス。
     */
    public static final class ExtractedItem {
        private final String sheetName;
        private final String location;
        private final String itemType;
        private final String content;
        private final String compactContent;
        private final int rowNumber;
        private final String colMap;

        public ExtractedItem(String sheetName, String location, String itemType, String content) {
            this(sheetName, location, itemType, content,
                    buildCompactTextWithDateVariants(content), 0, "");
        }

        public ExtractedItem(
                String sheetName,
                String location,
                String itemType,
                String content,
                String compactContent,
                int rowNumber,
                String colMap) {
            this.sheetName = sheetName;
            this.location = location;
            this.itemType = itemType;
            this.content = content;
            this.compactContent = compactContent == null ? "" : compactContent;
            this.rowNumber = rowNumber;
            this.colMap = colMap == null ? "" : colMap;
        }

        public String getSheetName() {
            return sheetName;
        }

        public String getLocation() {
            return location;
        }

        public String getItemType() {
            return itemType;
        }

        public String getContent() {
            return content;
        }

        public String getCompactContent() {
            return compactContent;
        }

        public int getRowNumber() {
            return rowNumber;
        }

        public String getColMap() {
            return colMap;
        }
    }

    /**
     * 行内の1セル（列記号＋整形済みテキスト）を保持する構造。
     */
    public static final class CellEntry {
        public final String colLetters;
        public final String text;

        public CellEntry(String colLetters, String text) {
            this.colLetters = colLetters;
            this.text = text;
        }
    }

    /**
     * 行文字列・セル内空白圧縮文字列・列位置マップの組み立て結果。
     */
    public static final class RowBuildResult {
        public final String content;
        public final String compactContent;
        public final String colMap;
        public final String defaultLocation;

        public RowBuildResult(String content, String compactContent, String colMap, String defaultLocation) {
            this.content = content;
            this.compactContent = compactContent;
            this.colMap = colMap;
            this.defaultLocation = defaultLocation;
        }
    }

    /**
     * セル書式種別（通常数値・日付/時刻・累計時間 [h]:mm / [h]:mm:ss）。
     */
    public enum NumberFormatKind {
        NORMAL,
        DATE,
        ELAPSED_HM,
        ELAPSED_HMS
    }

    /**
     * workbook.xml の解析結果（シート順マップおよび1904日付系フラグ）。
     */
    private static final class WorkbookMeta {
        final LinkedHashMap<String, String> rIdToSheetName = new LinkedHashMap<String, String>();
        boolean date1904 = false;
    }

    /**
     * 指定した .xlsx / .xlsm ファイルからセル・図形・グラフ・SmartArt・コメントを
     * 単一のZipFileオープンで一括ストリーミング抽出する。
     *
     * @param xlsxFile 対象のExcelファイル
     * @param consumer 抽出結果の受け取り先
     * @throws IOException コアXML読込・解析エラー
     */
    public static void extractWorkbook(File xlsxFile, Consumer<ExtractedItem> consumer) throws IOException {
        extractWorkbook(xlsxFile, consumer, null);
    }

    /**
     * 指定した .xlsx / .xlsm ファイルから単一オープンで一括ストリーミング抽出する。
     * コアXML（workbook / styles / sharedStrings / worksheets）の破損は IOException を送出し、
     * 附属XML（図形・グラフ・SmartArt・コメント・関連rels）の破損は auxErrorConsumer へ通知して
     * セル本文の抽出結果を保持したまま継続する。
     *
     * @param xlsxFile         対象のExcelファイル
     * @param consumer         抽出結果の受け取り先
     * @param auxErrorConsumer 附属XML破損時のエラー通知先（null時は例外を送出）
     * @throws IOException コアXML読込・解析エラー
     */
    public static void extractWorkbook(
            File xlsxFile,
            Consumer<ExtractedItem> consumer,
            Consumer<String> auxErrorConsumer) throws IOException {
        extractInternal(xlsxFile, true, consumer, auxErrorConsumer);
    }

    /**
     * 図形・コメントのみをリストで抽出する（後方互換API）。
     */
    public static List<ExtractedItem> extract(File xlsxFile) throws IOException {
        final List<ExtractedItem> results = new ArrayList<ExtractedItem>();
        extractInternal(xlsxFile, false, new Consumer<ExtractedItem>() {
            @Override
            public void accept(ExtractedItem item) {
                results.add(item);
            }
        }, null);
        return results;
    }

    /**
     * 図形・コメントのみをストリーミング抽出する。
     */
    public static void extract(File xlsxFile, Consumer<ExtractedItem> consumer) throws IOException {
        extractInternal(xlsxFile, false, consumer, null);
    }

    private static void extractInternal(
            File xlsxFile,
            boolean includeCells,
            Consumer<ExtractedItem> consumer,
            Consumer<String> auxErrorConsumer) throws IOException {
        XMLInputFactory xmlFactory = createSecureXmlInputFactory();

        try (ZipFile zipFile = new ZipFile(xlsxFile)) {
            // 1. ZIPエントリの小文字名→実エントリマップを構築
            Map<String, ZipEntry> entryMap = new HashMap<String, ZipEntry>();
            List<String> allDrawingPaths = new ArrayList<String>();
            List<String> allCommentPaths = new ArrayList<String>();
            List<String> allThreadedCommentPaths = new ArrayList<String>();
            List<String> allChartPaths = new ArrayList<String>();
            List<String> allDiagramPaths = new ArrayList<String>();

            Enumeration<? extends ZipEntry> entries = zipFile.entries();
            while (entries.hasMoreElements()) {
                ZipEntry entry = entries.nextElement();
                if (entry.isDirectory()) {
                    continue;
                }
                String normalized = normalizeZipPath(entry.getName());
                String lower = normalized.toLowerCase(Locale.ROOT);
                entryMap.put(lower, entry);

                if (lower.startsWith("xl/drawings/drawing") && lower.endsWith(".xml")) {
                    allDrawingPaths.add(lower);
                } else if (lower.startsWith("xl/comments") && lower.endsWith(".xml")) {
                    allCommentPaths.add(lower);
                } else if (lower.startsWith("xl/threadedcomments/threadedcomment") && lower.endsWith(".xml")) {
                    allThreadedCommentPaths.add(lower);
                } else if (lower.startsWith("xl/charts/chart") && lower.endsWith(".xml")) {
                    allChartPaths.add(lower);
                } else if (lower.startsWith("xl/diagrams/data") && lower.endsWith(".xml")) {
                    allDiagramPaths.add(lower);
                }
            }

            // 2. workbook.xml からシート一覧および1904日付系フラグを取得
            WorkbookMeta wbMeta = parseWorkbookMeta(zipFile, entryMap, xmlFactory);

            // 3. xl/_rels/workbook.xml.rels からシートXMLパスを解決
            Map<String, String> rIdToSheetPath = parseWorkbookRelsToPathMap(zipFile, entryMap, xmlFactory);
            LinkedHashMap<String, String> orderedSheetPathToName = new LinkedHashMap<String, String>();
            for (Map.Entry<String, String> wbEntry : wbMeta.rIdToSheetName.entrySet()) {
                String sheetPath = rIdToSheetPath.get(wbEntry.getKey());
                if (sheetPath != null) {
                    orderedSheetPathToName.put(sheetPath, wbEntry.getValue());
                }
            }

            // 4. セルデータのストリーミング抽出（styles.xml の日付・累計時間書式対応含む）
            if (includeCells && !orderedSheetPathToName.isEmpty()) {
                List<String> sharedStrings = parseSharedStrings(zipFile, entryMap, xmlFactory);
                List<NumberFormatKind> xfFormatKinds = parseStylesFormatKinds(zipFile, entryMap, xmlFactory);
                for (Map.Entry<String, String> sheetEntry : orderedSheetPathToName.entrySet()) {
                    ZipEntry sheetZipEntry = entryMap.get(sheetEntry.getKey());
                    if (sheetZipEntry == null) {
                        continue;
                    }
                    extractWorksheetXml(
                            zipFile,
                            sheetZipEntry,
                            sheetEntry.getValue(),
                            sharedStrings,
                            xfFormatKinds,
                            wbMeta.date1904,
                            xmlFactory,
                            consumer);
                }
            }

            if (allDrawingPaths.isEmpty()
                    && allCommentPaths.isEmpty()
                    && allThreadedCommentPaths.isEmpty()
                    && allChartPaths.isEmpty()
                    && allDiagramPaths.isEmpty()) {
                return;
            }

            // 5. 各シートの _rels から drawing / comments / chart / diagram とシート名を対応付け
            Map<String, String> targetPathToSheetName = new HashMap<String, String>();
            for (Map.Entry<String, String> sheetEntry : orderedSheetPathToName.entrySet()) {
                try {
                    parseRelsForSheet(
                            zipFile,
                            entryMap,
                            sheetEntry.getKey(),
                            sheetEntry.getValue(),
                            targetPathToSheetName,
                            xmlFactory);
                } catch (IOException auxEx) {
                    handleAuxiliaryError(auxErrorConsumer, auxEx);
                }
            }
            for (String drawingPath : allDrawingPaths) {
                String sheetName = targetPathToSheetName.get(drawingPath);
                if (sheetName != null && !sheetName.isEmpty()) {
                    try {
                        parseRelsForSheet(
                                zipFile,
                                entryMap,
                                drawingPath,
                                sheetName,
                                targetPathToSheetName,
                                xmlFactory);
                    } catch (IOException auxEx) {
                        handleAuxiliaryError(auxErrorConsumer, auxEx);
                    }
                }
            }

            Set<String> processedPaths = new HashSet<String>();

            // 6. drawing*.xml（吹き出し・オートシェイプ・グループ化図形）
            for (String drawingPath : allDrawingPaths) {
                if (!processedPaths.add(drawingPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(drawingPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = resolveSheetNameOrUnknown(targetPathToSheetName, drawingPath);
                try {
                    extractDrawingXml(zipFile, entry, sheetName, xmlFactory, consumer);
                } catch (IOException auxEx) {
                    handleAuxiliaryError(auxErrorConsumer, auxEx);
                }
            }

            // 7. comments*.xml（従来セルコメント）
            for (String commentPath : allCommentPaths) {
                if (!processedPaths.add(commentPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(commentPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = resolveSheetNameOrUnknown(targetPathToSheetName, commentPath);
                try {
                    extractCommentsXml(zipFile, entry, sheetName, xmlFactory, consumer);
                } catch (IOException auxEx) {
                    handleAuxiliaryError(auxErrorConsumer, auxEx);
                }
            }

            // 8. threadedComment*.xml（スレッドコメント）
            for (String threadedPath : allThreadedCommentPaths) {
                if (!processedPaths.add(threadedPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(threadedPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = resolveSheetNameOrUnknown(targetPathToSheetName, threadedPath);
                try {
                    extractThreadedCommentsXml(zipFile, entry, sheetName, xmlFactory, consumer);
                } catch (IOException auxEx) {
                    handleAuxiliaryError(auxErrorConsumer, auxEx);
                }
            }

            // 9. charts/chart*.xml（グラフタイトル・テキスト）
            for (String chartPath : allChartPaths) {
                if (!processedPaths.add(chartPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(chartPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = resolveSheetNameOrUnknown(targetPathToSheetName, chartPath);
                try {
                    extractChartXml(zipFile, entry, sheetName, xmlFactory, consumer);
                } catch (IOException auxEx) {
                    handleAuxiliaryError(auxErrorConsumer, auxEx);
                }
            }

            // 10. diagrams/data*.xml（SmartArt内テキスト）
            for (String diagramPath : allDiagramPaths) {
                if (!processedPaths.add(diagramPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(diagramPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = resolveSheetNameOrUnknown(targetPathToSheetName, diagramPath);
                try {
                    extractDiagramXml(zipFile, entry, sheetName, xmlFactory, consumer);
                } catch (IOException auxEx) {
                    handleAuxiliaryError(auxErrorConsumer, auxEx);
                }
            }
        }
    }

    private static void handleAuxiliaryError(Consumer<String> auxErrorConsumer, IOException auxEx)
            throws IOException {
        if (auxErrorConsumer != null) {
            auxErrorConsumer.accept(auxEx.getMessage());
        } else {
            throw auxEx;
        }
    }

    private static String resolveSheetNameOrUnknown(Map<String, String> map, String path) {
        String name = map.get(path);
        return (name == null || name.isEmpty()) ? UNKNOWN_SHEET_NAME : name;
    }

    /**
     * xl/styles.xml を解析し、セル書式インデックス（s属性）ごとの書式種別リストを構築する。
     */
    private static List<NumberFormatKind> parseStylesFormatKinds(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            XMLInputFactory xmlFactory) throws IOException {
        List<NumberFormatKind> xfFormatKinds = new ArrayList<NumberFormatKind>();
        ZipEntry entry = entryMap.get("xl/styles.xml");
        if (entry == null) {
            return xfFormatKinds;
        }

        Map<Integer, String> customNumFmts = new HashMap<Integer, String>();
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);
            boolean inCellXfs = false;

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("numFmt".equals(localName)) {
                        String idStr = reader.getAttributeValue(null, "numFmtId");
                        String code = reader.getAttributeValue(null, "formatCode");
                        int id = parseNonNegativeInt(idStr, -1);
                        if (id >= 0 && code != null) {
                            customNumFmts.put(Integer.valueOf(id), code);
                        }
                    } else if ("cellXfs".equals(localName)) {
                        inCellXfs = true;
                    } else if (inCellXfs && "xf".equals(localName)) {
                        String numFmtIdStr = reader.getAttributeValue(null, "numFmtId");
                        int numFmtId = parseNonNegativeInt(numFmtIdStr, 0);
                        String customCode = customNumFmts.get(Integer.valueOf(numFmtId));
                        xfFormatKinds.add(classifyExcelFormat(numFmtId, customCode));
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    if ("cellXfs".equals(reader.getLocalName())) {
                        inCellXfs = false;
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (xl/styles.xml): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
        return xfFormatKinds;
    }

    /**
     * ExcelのnumFmtIdおよびカスタム書式文字列を通常・日付/時刻・累計時間（[h]:mm / [h]:mm:ss）へ分類する。
     */
    public static NumberFormatKind classifyExcelFormat(int numFmtId, String formatCode) {
        if (numFmtId == 0 || numFmtId == 49) {
            return NumberFormatKind.NORMAL;
        }
        // 内蔵書式46は [h]:mm:ss
        if (numFmtId == 46) {
            return NumberFormatKind.ELAPSED_HMS;
        }

        if (formatCode != null && !formatCode.isEmpty()) {
            String section = stripQuotedAndEscaped(firstFormatSection(formatCode));
            if (section.indexOf("[h]") >= 0 || section.indexOf("[hh]") >= 0) {
                return section.indexOf('s') >= 0 ? NumberFormatKind.ELAPSED_HMS : NumberFormatKind.ELAPSED_HM;
            }
        }

        // 標準内蔵日付・時刻書式ID（27..36, 50..58 は日本語和暦・CJK日付書式）
        if ((numFmtId >= 14 && numFmtId <= 22)
                || (numFmtId >= 27 && numFmtId <= 36)
                || numFmtId == 45
                || numFmtId == 47
                || (numFmtId >= 50 && numFmtId <= 58)) {
            return NumberFormatKind.DATE;
        }
        if (formatCode == null || formatCode.isEmpty()) {
            return NumberFormatKind.NORMAL;
        }
        String lower = firstFormatSection(formatCode);
        StringBuilder cleaned = new StringBuilder(lower.length());
        boolean inQuotes = false;
        boolean inBrackets = false;
        for (int i = 0; i < lower.length(); i++) {
            char c = lower.charAt(i);
            if (c == '\\') {
                i++;
                continue;
            }
            if (c == '"') {
                inQuotes = !inQuotes;
                continue;
            }
            if (inQuotes) {
                continue;
            }
            if (c == '[') {
                inBrackets = true;
                continue;
            }
            if (c == ']') {
                inBrackets = false;
                continue;
            }
            if (inBrackets) {
                continue;
            }
            if (c == '@' || c == '#' || c == '0' || c == '?' || c == '%') {
                continue;
            }
            cleaned.append(c);
        }
        // "General"（標準書式や General"件"）の "g" を和暦記号と誤認しないよう先に除去
        String tokens = cleaned.toString().replace("general", "");
        boolean hasDateToken = tokens.indexOf('y') >= 0
                || tokens.indexOf('d') >= 0
                || tokens.indexOf('g') >= 0
                || tokens.indexOf('年') >= 0
                || tokens.indexOf('月') >= 0
                || tokens.indexOf('日') >= 0;
        if (hasDateToken) {
            return NumberFormatKind.DATE;
        }
        if (tokens.indexOf('h') >= 0 && tokens.indexOf('m') >= 0) {
            return NumberFormatKind.DATE;
        }
        return NumberFormatKind.NORMAL;
    }

    private static String firstFormatSection(String formatCode) {
        String lower = formatCode.toLowerCase(Locale.ROOT);
        int semi = lower.indexOf(';');
        return semi >= 0 ? lower.substring(0, semi) : lower;
    }

    private static String stripQuotedAndEscaped(String s) {
        StringBuilder sb = new StringBuilder(s.length());
        boolean inQuotes = false;
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c == '\\') {
                i++;
                continue;
            }
            if (c == '"') {
                inQuotes = !inQuotes;
                continue;
            }
            if (!inQuotes) {
                sb.append(c);
            }
        }
        return sb.toString();
    }

    /**
     * ExcelのnumFmtIdまたはカスタム書式文字列が日付・時刻・累計時間書式かどうかを判定する。
     */
    public static boolean isExcelDateFormat(int numFmtId, String formatCode) {
        return classifyExcelFormat(numFmtId, formatCode) != NumberFormatKind.NORMAL;
    }

    /**
     * 累計時間シリアル値（例: 1.0625 → "25:30" / "25:30:00"）を総時間形式でフォーマットする。
     */
    public static String formatExcelElapsedHours(double serial, boolean includeSeconds) {
        if (Double.isNaN(serial) || Double.isInfinite(serial) || serial < 0.0 || serial >= 100000.0) {
            return null;
        }
        if (includeSeconds) {
            long totalSeconds = Math.round(serial * 86400.0);
            long hours = totalSeconds / 3600L;
            long mins = (totalSeconds % 3600L) / 60L;
            long secs = totalSeconds % 60L;
            return String.format(Locale.ROOT, "%d:%02d:%02d",
                    Long.valueOf(hours), Long.valueOf(mins), Long.valueOf(secs));
        }
        long totalMinutes = Math.round(serial * 1440.0);
        long hours = totalMinutes / 60L;
        long mins = totalMinutes % 60L;
        return String.format(Locale.ROOT, "%d:%02d", Long.valueOf(hours), Long.valueOf(mins));
    }

    /**
     * 1未満の時刻シリアル値（例: 0.375 → "09:00"）を統一書式 "HH:mm" へ変換する。
     */
    public static String formatExcelTimeOnly(double serial) {
        if (Double.isNaN(serial) || Double.isInfinite(serial) || serial < 0.0 || serial >= 1.0) {
            return null;
        }
        int totalMinutes = (int) Math.round(serial * 1440.0);
        int hours = (totalMinutes / 60) % 24;
        int mins = totalMinutes % 60;
        return String.format(Locale.ROOT, "%02d:%02d", Integer.valueOf(hours), Integer.valueOf(mins));
    }

    /**
     * Excelの日付／時刻シリアル値を統一書式へ変換する。
     * <ul>
     *   <li>0.0 ≦ serial ＜ 1.0: 時刻のみとして "HH:mm"</li>
     *   <li>1.0 ≦ serial: 日付として "yyyy/MM/dd"（時刻成分ありの場合は "yyyy/MM/dd HH:mm:ss"）</li>
     * </ul>
     */
    public static String formatExcelSerialDate(double serial, boolean use1904) {
        if (Double.isNaN(serial) || Double.isInfinite(serial) || serial < 0.0 || serial >= 2958466.0) {
            return null;
        }
        if (serial < 1.0) {
            return formatExcelTimeOnly(serial);
        }
        int wholeDays = (int) Math.floor(serial);
        double fractionalDay = serial - wholeDays;
        int totalSeconds = (int) Math.round(fractionalDay * 86400.0);
        if (totalSeconds >= 86400) {
            wholeDays++;
            totalSeconds = 0;
        }

        Calendar cal = new GregorianCalendar();
        cal.clear();
        if (use1904) {
            cal.set(1904, Calendar.JANUARY, 1, 0, 0, 0);
            cal.add(Calendar.DATE, wholeDays);
        } else {
            int dayAdjust = wholeDays < 61 ? 0 : -1;
            cal.set(1899, Calendar.DECEMBER, 31, 0, 0, 0);
            cal.add(Calendar.DATE, wholeDays + dayAdjust);
        }
        if (totalSeconds > 0) {
            int hours = totalSeconds / 3600;
            int mins = (totalSeconds % 3600) / 60;
            int secs = totalSeconds % 60;
            cal.set(Calendar.HOUR_OF_DAY, hours);
            cal.set(Calendar.MINUTE, mins);
            cal.set(Calendar.SECOND, secs);
            return new SimpleDateFormat("yyyy/MM/dd HH:mm:ss", Locale.ROOT).format(cal.getTime());
        }
        return new SimpleDateFormat("yyyy/MM/dd", Locale.ROOT).format(cal.getTime());
    }

    /**
     * java.util.Date を .xlsx と同一書式へ変換する（rawSerial &lt; 1.0 の場合は "HH:mm"）。
     */
    public static String formatJavaDate(Date date, double rawSerial) {
        if (rawSerial >= 0.0 && rawSerial < 1.0) {
            String timeStr = formatExcelTimeOnly(rawSerial);
            return timeStr != null ? timeStr : "";
        }
        if (date == null) {
            return "";
        }
        double frac = rawSerial - Math.floor(rawSerial);
        int totalSeconds = (int) Math.round(frac * 86400.0);
        if (totalSeconds > 0 && totalSeconds < 86400) {
            return new SimpleDateFormat("yyyy/MM/dd HH:mm:ss", Locale.ROOT).format(date);
        }
        return new SimpleDateFormat("yyyy/MM/dd", Locale.ROOT).format(date);
    }

    /**
     * セル・図形内テキストに対して空白圧縮と正規化日付（ゼロ埋め YYYY/MM/DD）を付与した
     * 圧縮検索文字列を構築する。
     * <p>
     * 先に元テキストへ NFKC 正規化を行い【空白除去の前】に日付を抽出することで、
     * "2025/4/1 9:00" の粘着誤認（4/19化）、"2025/4/1 10:00" の漏検、
     * および全角日付 "２０２５／４／１" の漏検をすべて防止する。
     * </p>
     */
    public static String buildCompactTextWithDateVariants(String rawText) {
        if (rawText == null || rawText.isEmpty()) {
            return "";
        }
        String normalized = JapaneseExcelAnalyzer.normalizeText(rawText);
        String compact = JapaneseExcelAnalyzer.stripIntraCellWhitespace(normalized);
        if (compact.isEmpty()) {
            return "";
        }
        Matcher m = DATE_TEXT_PATTERN.matcher(normalized);
        StringBuilder sb = null;
        while (m.find()) {
            String year = m.group(1);
            int month = Integer.parseInt(m.group(2));
            int day = Integer.parseInt(m.group(3));
            String padSlash = String.format(Locale.ROOT, "%s/%02d/%02d", year, Integer.valueOf(month), Integer.valueOf(day));
            if (sb == null) {
                sb = new StringBuilder(compact);
            }
            appendVariantIfMissing(sb, compact, padSlash);
        }
        return sb != null ? sb.toString() : compact;
    }

    private static void appendVariantIfMissing(StringBuilder sb, String base, String variant) {
        if (base.indexOf(variant) < 0 && sb.indexOf(variant) < 0) {
            sb.append(CELL_BOUNDARY_SEP).append(variant);
        }
    }

    /**
     * xl/sharedStrings.xml をストリーミング解析し、共有文字列テーブルを構築する。
     * 日本語Excel特有のふりがな要素（&lt;rPh&gt;）は本文重複を防ぐため除外する。
     */
    private static List<String> parseSharedStrings(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            XMLInputFactory xmlFactory) throws IOException {
        List<String> sharedStrings = new ArrayList<String>();
        ZipEntry entry = entryMap.get("xl/sharedstrings.xml");
        if (entry == null) {
            return sharedStrings;
        }

        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);
            boolean inSi = false;
            boolean inRPh = false;
            boolean inT = false;
            StringBuilder siBuffer = new StringBuilder();

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("si".equals(localName)) {
                        inSi = true;
                        inRPh = false;
                        inT = false;
                        siBuffer.setLength(0);
                    } else if (inSi && "rPh".equals(localName)) {
                        inRPh = true;
                    } else if (inSi && !inRPh && "t".equals(localName)) {
                        inT = true;
                    }
                } else if (event == XMLStreamConstants.CHARACTERS || event == XMLStreamConstants.CDATA) {
                    if (inSi && !inRPh && inT) {
                        siBuffer.append(reader.getText());
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("t".equals(localName)) {
                        inT = false;
                    } else if ("rPh".equals(localName)) {
                        inRPh = false;
                    } else if ("si".equals(localName)) {
                        if (inSi) {
                            sharedStrings.add(siBuffer.toString());
                            siBuffer.setLength(0);
                            inSi = false;
                        }
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (xl/sharedStrings.xml): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
        return sharedStrings;
    }

    /**
     * ワークシートXML（xl/worksheets/sheet*.xml）をStAXでストリーミング解析し、
     * 行単位のテキスト・セル内圧縮テキスト・列位置マップを抽出する。
     */
    private static void extractWorksheetXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            List<String> sharedStrings,
            List<NumberFormatKind> xfFormatKinds,
            boolean date1904,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) throws IOException {
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);

            boolean inRow = false;
            int currentRowNum = 0;
            int lastColIdx = -1;
            List<CellEntry> rowCells = new ArrayList<CellEntry>();

            boolean inCell = false;
            String cellColLetters = null;
            String cellType = null;
            int cellStyleIdx = -1;
            boolean inValue = false;
            boolean inInlineStr = false;
            boolean inRPh = false;
            boolean inInlineText = false;
            StringBuilder cellBuffer = new StringBuilder();

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("row".equals(localName)) {
                        inRow = true;
                        rowCells.clear();
                        lastColIdx = -1;
                        String rAttr = reader.getAttributeValue(null, "r");
                        if (rAttr != null && !rAttr.isEmpty()) {
                            currentRowNum = parsePositiveInt(rAttr, currentRowNum + 1);
                        } else {
                            currentRowNum++;
                        }
                    } else if (inRow && "c".equals(localName)) {
                        inCell = true;
                        cellType = reader.getAttributeValue(null, "t");
                        cellStyleIdx = parseNonNegativeInt(reader.getAttributeValue(null, "s"), -1);
                        String refAttr = reader.getAttributeValue(null, "r");
                        String parsedCol = extractColumnLettersFromRef(refAttr);
                        if (parsedCol != null) {
                            cellColLetters = parsedCol;
                            lastColIdx = lettersToColIndex(parsedCol);
                        } else {
                            lastColIdx++;
                            cellColLetters = colIndexToLetters(lastColIdx);
                        }
                        inValue = false;
                        inInlineStr = false;
                        inRPh = false;
                        inInlineText = false;
                        cellBuffer.setLength(0);
                    } else if (inCell) {
                        if ("v".equals(localName)) {
                            inValue = true;
                        } else if ("is".equals(localName)) {
                            inInlineStr = true;
                        } else if (inInlineStr && "rPh".equals(localName)) {
                            inRPh = true;
                        } else if (inInlineStr && !inRPh && "t".equals(localName)) {
                            inInlineText = true;
                        }
                    }
                } else if (event == XMLStreamConstants.CHARACTERS || event == XMLStreamConstants.CDATA) {
                    if (inCell && (inValue || (inInlineStr && !inRPh && inInlineText))) {
                        cellBuffer.append(reader.getText());
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("v".equals(localName)) {
                        inValue = false;
                    } else if ("t".equals(localName)) {
                        inInlineText = false;
                    } else if ("rPh".equals(localName)) {
                        inRPh = false;
                    } else if ("is".equals(localName)) {
                        inInlineStr = false;
                    } else if ("c".equals(localName)) {
                        if (inCell) {
                            NumberFormatKind fmtKind = (cellStyleIdx >= 0 && cellStyleIdx < xfFormatKinds.size())
                                    ? xfFormatKinds.get(cellStyleIdx)
                                    : NumberFormatKind.NORMAL;
                            String cellText = resolveCellValue(
                                    cellType, cellBuffer.toString(), sharedStrings, fmtKind, date1904);
                            String cleaned = cleanControlWhitespace(cellText);
                            if (!cleaned.isEmpty()) {
                                rowCells.add(new CellEntry(cellColLetters, cleaned));
                            }
                            cellBuffer.setLength(0);
                            inCell = false;
                        }
                    } else if ("row".equals(localName)) {
                        if (inRow && !rowCells.isEmpty()) {
                            RowBuildResult built = buildRowWithColMap(currentRowNum, rowCells);
                            if (!built.content.isEmpty()) {
                                consumer.accept(new ExtractedItem(
                                        sheetName,
                                        built.defaultLocation,
                                        TYPE_CELL,
                                        built.content,
                                        built.compactContent,
                                        currentRowNum,
                                        built.colMap));
                            }
                        }
                        rowCells.clear();
                        inRow = false;
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (" + entry.getName() + "): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * セル型・日付書式・生文字列から表示・検索用テキストを解決する。
     */
    private static String resolveCellValue(
            String cellType,
            String rawValue,
            List<String> sharedStrings,
            NumberFormatKind fmtKind,
            boolean date1904) {
        if (rawValue == null || rawValue.isEmpty()) {
            return "";
        }
        if ("s".equals(cellType)) {
            int idx = parseNonNegativeInt(rawValue.trim(), -1);
            if (idx >= 0 && idx < sharedStrings.size()) {
                return sharedStrings.get(idx);
            }
            return "";
        }
        if ("b".equals(cellType)) {
            return "1".equals(rawValue.trim()) ? "TRUE" : "FALSE";
        }
        if ("str".equals(cellType) || "inlineStr".equals(cellType) || "e".equals(cellType)) {
            return rawValue;
        }
        String trimmed = rawValue.trim();
        if (fmtKind != NumberFormatKind.NORMAL) {
            try {
                double serial = Double.parseDouble(trimmed);
                String formatted;
                if (fmtKind == NumberFormatKind.ELAPSED_HM) {
                    formatted = formatExcelElapsedHours(serial, false);
                } else if (fmtKind == NumberFormatKind.ELAPSED_HMS) {
                    formatted = formatExcelElapsedHours(serial, true);
                } else {
                    formatted = formatExcelSerialDate(serial, date1904);
                }
                if (formatted != null) {
                    return formatted;
                }
            } catch (NumberFormatException ignored) {
                // 数値変換不可時は生文字列をそのまま返す
            }
        }
        if (trimmed.indexOf('.') >= 0 || trimmed.indexOf('E') >= 0 || trimmed.indexOf('e') >= 0) {
            try {
                return new BigDecimal(trimmed).stripTrailingZeros().toPlainString();
            } catch (NumberFormatException ignored) {
                return trimmed;
            }
        }
        return trimmed;
    }

    /**
     * 1行分のセル一覧から連結テキスト・セル内空白圧縮テキスト・列オフセットマップを構築する。
     * 圧縮テキストでは隣セル間を U+001F で区切り、セル内改行・全角スペースのみを吸収する。
     */
    public static RowBuildResult buildRowWithColMap(int rowNum, List<CellEntry> cells) {
        StringBuilder textBuf = new StringBuilder();
        StringBuilder compactBuf = new StringBuilder();
        StringBuilder mapBuf = new StringBuilder();
        String singleCol = null;
        int cellCount = 0;

        for (CellEntry cell : cells) {
            if (cell == null || cell.text == null || cell.text.isEmpty()) {
                continue;
            }
            int sepLen = textBuf.length() > 0 ? 1 : 0;
            if (textBuf.length() + sepLen >= MAX_CONTENT_LENGTH) {
                break;
            }
            if (sepLen == 1) {
                textBuf.append(' ');
            }
            int start = textBuf.length();
            String val = cell.text;
            if (start + val.length() > MAX_CONTENT_LENGTH) {
                val = val.substring(0, MAX_CONTENT_LENGTH - start);
            }
            textBuf.append(val);
            int end = textBuf.length();

            // セル内空白のみ除去＋日付表記ゆらぎ展開、セル境界は制御文字 U+001F で分離して誤マッチを防止
            String compactCell = buildCompactTextWithDateVariants(val);
            if (!compactCell.isEmpty() && compactBuf.length() < MAX_CONTENT_LENGTH) {
                if (compactBuf.length() > 0) {
                    compactBuf.append(CELL_BOUNDARY_SEP);
                }
                int remain = MAX_CONTENT_LENGTH - compactBuf.length();
                if (compactCell.length() > remain) {
                    compactBuf.append(compactCell, 0, remain);
                } else {
                    compactBuf.append(compactCell);
                }
            }

            if (cell.colLetters != null && !cell.colLetters.isEmpty()) {
                if (mapBuf.length() > 0) {
                    mapBuf.append(';');
                }
                mapBuf.append(cell.colLetters).append(':').append(start).append(':').append(end);
                singleCol = cell.colLetters;
            }
            cellCount++;
        }

        String defaultLocation = (cellCount == 1 && singleCol != null)
                ? (singleCol + rowNum)
                : ("行 " + rowNum);
        return new RowBuildResult(textBuf.toString(), compactBuf.toString(), mapBuf.toString(), defaultLocation);
    }

    public static String colIndexToLetters(int colIndex) {
        if (colIndex < 0) {
            return "A";
        }
        StringBuilder sb = new StringBuilder(3);
        int n = colIndex;
        while (n >= 0) {
            sb.append((char) ('A' + (n % 26)));
            n = (n / 26) - 1;
        }
        return sb.reverse().toString();
    }

    public static int lettersToColIndex(String letters) {
        if (letters == null || letters.isEmpty()) {
            return 0;
        }
        int result = 0;
        for (int i = 0; i < letters.length(); i++) {
            char c = Character.toUpperCase(letters.charAt(i));
            if (c >= 'A' && c <= 'Z') {
                result = result * 26 + (c - 'A' + 1);
            }
        }
        return Math.max(0, result - 1);
    }

    private static String extractColumnLettersFromRef(String ref) {
        if (ref == null || ref.isEmpty()) {
            return null;
        }
        int i = 0;
        while (i < ref.length()) {
            char c = ref.charAt(i);
            if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) {
                i++;
            } else {
                break;
            }
        }
        return i == 0 ? null : ref.substring(0, i).toUpperCase(Locale.ROOT);
    }

    private static XMLInputFactory createSecureXmlInputFactory() {
        XMLInputFactory factory = XMLInputFactory.newInstance();
        try {
            factory.setProperty(XMLInputFactory.SUPPORT_DTD, Boolean.FALSE);
        } catch (IllegalArgumentException ignored) {
            // 未対応実装時は無視
        }
        try {
            factory.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, Boolean.FALSE);
        } catch (IllegalArgumentException ignored) {
            // 未対応実装時は無視
        }
        return factory;
    }

    /**
     * xl/workbook.xml を解析し、シート定義順マップと date1904 フラグを取得する。
     */
    private static WorkbookMeta parseWorkbookMeta(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            XMLInputFactory xmlFactory) throws IOException {
        WorkbookMeta meta = new WorkbookMeta();
        ZipEntry entry = entryMap.get("xl/workbook.xml");
        if (entry == null) {
            throw new IOException("xl/workbook.xml が見つかりません");
        }

        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);
            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("sheet".equals(localName)) {
                        String name = reader.getAttributeValue(null, "name");
                        String rId = findAttributeByLocalName(reader, "id");
                        if (rId != null && name != null) {
                            meta.rIdToSheetName.put(rId, name);
                        }
                    } else if ("workbookPr".equals(localName)) {
                        String d1904 = reader.getAttributeValue(null, "date1904");
                        if ("1".equals(d1904) || "true".equalsIgnoreCase(d1904)) {
                            meta.date1904 = true;
                        }
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (xl/workbook.xml): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
        return meta;
    }

    /**
     * xl/_rels/workbook.xml.rels を解析し、rId → シートXMLパス（小文字）マップを構築する。
     */
    private static Map<String, String> parseWorkbookRelsToPathMap(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            XMLInputFactory xmlFactory) throws IOException {
        Map<String, String> rIdToPath = new HashMap<String, String>();
        ZipEntry entry = entryMap.get("xl/_rels/workbook.xml.rels");
        if (entry == null) {
            throw new IOException("xl/_rels/workbook.xml.rels が見つかりません");
        }

        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);
            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT && "Relationship".equals(reader.getLocalName())) {
                    String id = reader.getAttributeValue(null, "Id");
                    String target = reader.getAttributeValue(null, "Target");
                    if (id != null && target != null) {
                        String resolved = resolveZipPath("xl/", target).toLowerCase(Locale.ROOT);
                        rIdToPath.put(id, resolved);
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (xl/_rels/workbook.xml.rels): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
        return rIdToPath;
    }

    /**
     * シートまたはdrawingの .rels ファイルを解析し、関連XML（drawing/comments/chart/diagram）とシート名を対応付ける。
     */
    private static void parseRelsForSheet(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            String ownerPath,
            String sheetName,
            Map<String, String> targetPathToSheetName,
            XMLInputFactory xmlFactory) throws IOException {
        int lastSlash = ownerPath.lastIndexOf('/');
        String dir = lastSlash >= 0 ? ownerPath.substring(0, lastSlash + 1) : "";
        String fileName = lastSlash >= 0 ? ownerPath.substring(lastSlash + 1) : ownerPath;
        String relsPath = (dir + "_rels/" + fileName + ".rels").toLowerCase(Locale.ROOT);

        ZipEntry relsEntry = entryMap.get(relsPath);
        if (relsEntry == null) {
            return;
        }

        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(relsEntry)) {
            reader = xmlFactory.createXMLStreamReader(is);
            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT && "Relationship".equals(reader.getLocalName())) {
                    String type = reader.getAttributeValue(null, "Type");
                    String target = reader.getAttributeValue(null, "Target");
                    if (target == null) {
                        continue;
                    }
                    String typeLower = type == null ? "" : type.toLowerCase(Locale.ROOT);
                    if (typeLower.endsWith("/drawing")
                            || typeLower.endsWith("/comments")
                            || typeLower.endsWith("/threadedcomments")
                            || typeLower.endsWith("/chart")
                            || typeLower.endsWith("/diagramdata")) {
                        String resolved = resolveZipPath(dir, target).toLowerCase(Locale.ROOT);
                        targetPathToSheetName.put(resolved, sheetName);
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (" + relsPath + "): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * drawing*.xml をStAXでストリーミング解析し、各図形（xdr:sp / xdr:grpSp内ネスト含む）のテキストを抽出する。
     */
    private static void extractDrawingXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) throws IOException {
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);

            int fallbackDepth = 0;
            int spDepth = 0;
            int graphicFrameDepth = 0;
            boolean inTextElement = false;

            StringBuilder shapeBuffer = new StringBuilder();
            StringBuilder paragraphBuffer = new StringBuilder();

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("Fallback".equals(localName)) {
                        fallbackDepth++;
                        continue;
                    }
                    if (fallbackDepth > 0) {
                        continue;
                    }

                    if ("sp".equals(localName)) {
                        spDepth++;
                        if (spDepth == 1) {
                            shapeBuffer.setLength(0);
                            paragraphBuffer.setLength(0);
                        }
                    } else if ("graphicFrame".equals(localName)) {
                        graphicFrameDepth++;
                        if (graphicFrameDepth == 1 && spDepth == 0) {
                            shapeBuffer.setLength(0);
                            paragraphBuffer.setLength(0);
                        }
                    } else if ("p".equals(localName) && (spDepth > 0 || graphicFrameDepth > 0)) {
                        paragraphBuffer.setLength(0);
                    } else if ("br".equals(localName) && (spDepth > 0 || graphicFrameDepth > 0)) {
                        appendParagraphToShape(shapeBuffer, paragraphBuffer);
                    } else if ("t".equals(localName) && (spDepth > 0 || graphicFrameDepth > 0)) {
                        inTextElement = true;
                    }
                } else if (event == XMLStreamConstants.CHARACTERS || event == XMLStreamConstants.CDATA) {
                    if (fallbackDepth == 0 && inTextElement) {
                        paragraphBuffer.append(reader.getText());
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("Fallback".equals(localName)) {
                        if (fallbackDepth > 0) {
                            fallbackDepth--;
                        }
                        continue;
                    }
                    if (fallbackDepth > 0) {
                        continue;
                    }

                    if ("t".equals(localName)) {
                        inTextElement = false;
                    } else if ("p".equals(localName) && (spDepth > 0 || graphicFrameDepth > 0)) {
                        appendParagraphToShape(shapeBuffer, paragraphBuffer);
                    } else if ("sp".equals(localName)) {
                        if (spDepth > 0) {
                            spDepth--;
                            if (spDepth == 0) {
                                appendParagraphToShape(shapeBuffer, paragraphBuffer);
                                emitIfNotBlank(sheetName, LOCATION_SHAPE, TYPE_SHAPE, shapeBuffer, consumer);
                                shapeBuffer.setLength(0);
                            }
                        }
                    } else if ("graphicFrame".equals(localName)) {
                        if (graphicFrameDepth > 0) {
                            graphicFrameDepth--;
                            if (graphicFrameDepth == 0 && spDepth == 0) {
                                appendParagraphToShape(shapeBuffer, paragraphBuffer);
                                emitIfNotBlank(sheetName, LOCATION_SHAPE, TYPE_SHAPE, shapeBuffer, consumer);
                                shapeBuffer.setLength(0);
                            }
                        }
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (" + entry.getName() + "): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * charts/chart*.xml からグラフタイトルおよびテキスト要素（&lt;a:t&gt; / &lt;c:title&gt;内&lt;c:v&gt;）を抽出する。
     */
    private static void extractChartXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) throws IOException {
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);

            int titleDepth = 0;
            boolean inP = false;
            boolean inAT = false;
            boolean inTitleV = false;
            StringBuilder chartBuffer = new StringBuilder();
            StringBuilder paraBuffer = new StringBuilder();

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("title".equals(localName)) {
                        titleDepth++;
                    } else if ("p".equals(localName)) {
                        inP = true;
                        paraBuffer.setLength(0);
                    } else if ("t".equals(localName) && inP) {
                        inAT = true;
                    } else if ("v".equals(localName) && titleDepth > 0) {
                        inTitleV = true;
                        paraBuffer.setLength(0);
                    }
                } else if (event == XMLStreamConstants.CHARACTERS || event == XMLStreamConstants.CDATA) {
                    if (inAT || inTitleV) {
                        paraBuffer.append(reader.getText());
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("t".equals(localName)) {
                        inAT = false;
                    } else if ("p".equals(localName)) {
                        inP = false;
                        appendParagraphToShape(chartBuffer, paraBuffer);
                    } else if ("v".equals(localName) && inTitleV) {
                        inTitleV = false;
                        appendParagraphToShape(chartBuffer, paraBuffer);
                    } else if ("title".equals(localName)) {
                        if (titleDepth > 0) {
                            titleDepth--;
                        }
                    }
                }
            }
            emitIfNotBlank(sheetName, LOCATION_CHART, TYPE_SHAPE, chartBuffer, consumer);
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (" + entry.getName() + "): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * diagrams/data*.xml（SmartArt）から各ノード（&lt;dgm:pt&gt;）内のテキスト（&lt;a:t&gt;）を抽出する。
     */
    private static void extractDiagramXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) throws IOException {
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);

            boolean inPt = false;
            boolean inT = false;
            StringBuilder ptBuffer = new StringBuilder();
            StringBuilder paraBuffer = new StringBuilder();

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("pt".equals(localName)) {
                        inPt = true;
                        ptBuffer.setLength(0);
                        paraBuffer.setLength(0);
                    } else if (inPt && "p".equals(localName)) {
                        paraBuffer.setLength(0);
                    } else if (inPt && "t".equals(localName)) {
                        inT = true;
                    }
                } else if (event == XMLStreamConstants.CHARACTERS || event == XMLStreamConstants.CDATA) {
                    if (inPt && inT) {
                        paraBuffer.append(reader.getText());
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("t".equals(localName)) {
                        inT = false;
                    } else if (inPt && "p".equals(localName)) {
                        appendParagraphToShape(ptBuffer, paraBuffer);
                    } else if ("pt".equals(localName)) {
                        if (inPt) {
                            appendParagraphToShape(ptBuffer, paraBuffer);
                            emitIfNotBlank(sheetName, LOCATION_SMARTART, TYPE_SHAPE, ptBuffer, consumer);
                            ptBuffer.setLength(0);
                            inPt = false;
                        }
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (" + entry.getName() + "): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * comments*.xml をStAXでストリーミング解析し、各セルコメントを抽出する。
     */
    private static void extractCommentsXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) throws IOException {
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);

            boolean inComment = false;
            boolean inText = false;
            String currentRef = null;
            StringBuilder commentBuffer = new StringBuilder();

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("comment".equals(localName)) {
                        inComment = true;
                        currentRef = reader.getAttributeValue(null, "ref");
                        commentBuffer.setLength(0);
                    } else if (inComment && "t".equals(localName)) {
                        inText = true;
                    }
                } else if (event == XMLStreamConstants.CHARACTERS || event == XMLStreamConstants.CDATA) {
                    if (inComment && inText) {
                        commentBuffer.append(reader.getText());
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("t".equals(localName)) {
                        inText = false;
                    } else if ("comment".equals(localName)) {
                        if (inComment) {
                            String location = (currentRef != null && !currentRef.isEmpty())
                                    ? "[コメント:" + currentRef + "]"
                                    : "[コメント]";
                            emitIfNotBlank(sheetName, location, TYPE_COMMENT, commentBuffer, consumer);
                            commentBuffer.setLength(0);
                            inComment = false;
                            currentRef = null;
                        }
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (" + entry.getName() + "): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * threadedComment*.xml（スレッドコメント）をStAXでストリーミング抽出する。
     */
    private static void extractThreadedCommentsXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) throws IOException {
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);

            boolean inComment = false;
            boolean inText = false;
            String currentRef = null;
            StringBuilder commentBuffer = new StringBuilder();

            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("threadedComment".equals(localName)) {
                        inComment = true;
                        currentRef = reader.getAttributeValue(null, "ref");
                        commentBuffer.setLength(0);
                    } else if (inComment && "text".equals(localName)) {
                        inText = true;
                    }
                } else if (event == XMLStreamConstants.CHARACTERS || event == XMLStreamConstants.CDATA) {
                    if (inComment && inText) {
                        commentBuffer.append(reader.getText());
                    }
                } else if (event == XMLStreamConstants.END_ELEMENT) {
                    String localName = reader.getLocalName();
                    if ("text".equals(localName)) {
                        inText = false;
                    } else if ("threadedComment".equals(localName)) {
                        if (inComment) {
                            String location = (currentRef != null && !currentRef.isEmpty())
                                    ? "[コメント:" + currentRef + "]"
                                    : "[コメント]";
                            emitIfNotBlank(sheetName, location, TYPE_COMMENT, commentBuffer, consumer);
                            commentBuffer.setLength(0);
                            inComment = false;
                            currentRef = null;
                        }
                    }
                }
            }
        } catch (XMLStreamException e) {
            throw new IOException("XML解析エラー (" + entry.getName() + "): " + e.getMessage(), e);
        } finally {
            closeQuietly(reader);
        }
    }

    private static void appendParagraphToShape(StringBuilder shapeBuffer, StringBuilder paragraphBuffer) {
        if (paragraphBuffer.length() == 0) {
            return;
        }
        String cleaned = cleanControlWhitespace(paragraphBuffer.toString());
        if (!cleaned.isEmpty()) {
            if (shapeBuffer.length() > 0) {
                shapeBuffer.append(' ');
            }
            shapeBuffer.append(cleaned);
        }
        paragraphBuffer.setLength(0);
    }

    private static void emitIfNotBlank(
            String sheetName,
            String location,
            String itemType,
            StringBuilder buffer,
            Consumer<ExtractedItem> consumer) {
        String text = cleanControlWhitespace(buffer.toString());
        if (!text.isEmpty()) {
            consumer.accept(new ExtractedItem(sheetName, location, itemType, text));
        }
    }

    /**
     * 改行・タブなどの制御空白文字を単一スペースへ整形し、前後空白を除去する。
     */
    public static String cleanControlWhitespace(String raw) {
        if (raw == null || raw.isEmpty()) {
            return "";
        }
        StringBuilder sb = new StringBuilder(raw.length());
        boolean prevSpace = false;
        for (int i = 0; i < raw.length(); i++) {
            char c = raw.charAt(i);
            if (c == '\r' || c == '\n' || c == '\t' || c == ' ') {
                if (!prevSpace && sb.length() > 0) {
                    sb.append(' ');
                    prevSpace = true;
                }
            } else {
                sb.append(c);
                prevSpace = false;
            }
        }
        int end = sb.length();
        while (end > 0 && sb.charAt(end - 1) == ' ') {
            end--;
        }
        return sb.substring(0, end);
    }

    private static String findAttributeByLocalName(XMLStreamReader reader, String localName) {
        int count = reader.getAttributeCount();
        for (int i = 0; i < count; i++) {
            if (localName.equals(reader.getAttributeLocalName(i))) {
                return reader.getAttributeValue(i);
            }
        }
        return null;
    }

    private static String resolveZipPath(String baseDir, String target) {
        String unified = target.replace('\\', '/');
        String combined = unified.startsWith("/") ? unified.substring(1) : (baseDir + unified);
        return normalizeZipPath(combined);
    }

    private static String normalizeZipPath(String path) {
        String unified = path.replace('\\', '/');
        String[] parts = unified.split("/");
        Deque<String> stack = new ArrayDeque<String>();
        for (String part : parts) {
            if (part.isEmpty() || ".".equals(part)) {
                continue;
            }
            if ("..".equals(part)) {
                if (!stack.isEmpty()) {
                    stack.removeLast();
                }
            } else {
                stack.addLast(part);
            }
        }
        StringBuilder sb = new StringBuilder();
        for (String part : stack) {
            if (sb.length() > 0) {
                sb.append('/');
            }
            sb.append(part);
        }
        return sb.toString();
    }

    private static int parsePositiveInt(String s, int fallback) {
        if (s == null || s.isEmpty()) {
            return fallback;
        }
        try {
            int v = Integer.parseInt(s.trim());
            return v > 0 ? v : fallback;
        } catch (NumberFormatException e) {
            return fallback;
        }
    }

    private static int parseNonNegativeInt(String s, int fallback) {
        if (s == null || s.isEmpty()) {
            return fallback;
        }
        try {
            int v = Integer.parseInt(s.trim());
            return v >= 0 ? v : fallback;
        } catch (NumberFormatException e) {
            return fallback;
        }
    }

    private static void closeQuietly(XMLStreamReader reader) {
        if (reader != null) {
            try {
                reader.close();
            } catch (XMLStreamException ignored) {
                // クローズ時の例外は無視
            }
        }
    }
}
