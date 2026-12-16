import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.Enumeration;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.function.Consumer;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

/**
 * .xlsx / .xlsm ファイル内の吹き出し・オートシェイプ・グループ化図形・
 * セルコメントをJDK標準のZipFileおよびStAX（XMLStreamReader）のみで
 * ストリーミング抽出するクラス。
 * <p>
 * workbook.xml → workbook.xml.rels → sheetN.xml.rels の関連を辿り、
 * 各drawing XMLおよびcomments XMLを実際の日本語シート名へ正確にマッピングする。
 * </p>
 */
public class XlsxShapeExtractor {

    /** 図形・吹き出し種別コード */
    public static final String TYPE_SHAPE = "SHAPE";

    /** コメント種別コード */
    public static final String TYPE_COMMENT = "COMMENT";

    /** 抽出位置表示ラベル（図形・吹き出し） */
    public static final String LOCATION_SHAPE = "[吹き出し/図形]";

    /** 抽出位置表示ラベル（シート名不明時の代替値） */
    private static final String UNKNOWN_SHEET_NAME = "[不明シート]";

    /**
     * 抽出された図形テキストまたはセルコメントを表す不変データクラス。
     */
    public static final class ExtractedItem {
        private final String sheetName;
        private final String location;
        private final String itemType;
        private final String content;

        public ExtractedItem(String sheetName, String location, String itemType, String content) {
            this.sheetName = sheetName;
            this.location = location;
            this.itemType = itemType;
            this.content = content;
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
    }

    /**
     * 指定した .xlsx / .xlsm ファイルからすべての図形テキスト・吹き出し・コメントを抽出し、
     * リストとして返却する。
     *
     * @param xlsxFile 対象のExcelファイル
     * @return 抽出アイテム一覧
     * @throws IOException ファイル読み込みエラー
     */
    public static List<ExtractedItem> extract(File xlsxFile) throws IOException {
        final List<ExtractedItem> results = new ArrayList<ExtractedItem>();
        extract(xlsxFile, new Consumer<ExtractedItem>() {
            @Override
            public void accept(ExtractedItem item) {
                results.add(item);
            }
        });
        return results;
    }

    /**
     * 指定した .xlsx / .xlsm ファイルから図形テキスト・吹き出し・コメントをストリーミング抽出し、
     * コールバックへ逐次引き渡す。
     *
     * @param xlsxFile 対象のExcelファイル
     * @param consumer 抽出アイテムの受け取り先
     * @throws IOException ファイル読み込みエラー
     */
    public static void extract(File xlsxFile, Consumer<ExtractedItem> consumer) throws IOException {
        XMLInputFactory xmlFactory = createSecureXmlInputFactory();

        try (ZipFile zipFile = new ZipFile(xlsxFile)) {
            // 1. ZIPエントリの小文字名→実エントリマップを構築（大文字小文字差異に対応）
            Map<String, ZipEntry> entryMap = new HashMap<String, ZipEntry>();
            List<String> allDrawingPaths = new ArrayList<String>();
            List<String> allCommentPaths = new ArrayList<String>();
            List<String> allThreadedCommentPaths = new ArrayList<String>();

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
                }
            }

            // 対象XMLが1件も存在しない場合は早期終了
            if (allDrawingPaths.isEmpty() && allCommentPaths.isEmpty() && allThreadedCommentPaths.isEmpty()) {
                return;
            }

            // 2. workbook.xml から rId → シート名 を取得
            Map<String, String> rIdToSheetName = parseWorkbookSheetMap(zipFile, entryMap, xmlFactory);

            // 3. xl/_rels/workbook.xml.rels から sheetXMLパス → シート名 を解決
            Map<String, String> sheetPathToName = parseWorkbookRels(zipFile, entryMap, rIdToSheetName, xmlFactory);

            // 4. 各シートの _rels から drawingXML / commentsXML → シート名 の対応表を作成
            Map<String, String> targetPathToSheetName = new HashMap<String, String>();
            for (Map.Entry<String, String> sheetEntry : sheetPathToName.entrySet()) {
                String sheetPath = sheetEntry.getKey();
                String sheetName = sheetEntry.getValue();
                parseSheetRels(zipFile, entryMap, sheetPath, sheetName, targetPathToSheetName, xmlFactory);
            }

            // 5. すべての drawing*.xml から図形・吹き出し・グループ化図形内テキストを抽出
            Set<String> processedPaths = new HashSet<String>();
            for (String drawingPath : allDrawingPaths) {
                if (!processedPaths.add(drawingPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(drawingPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = targetPathToSheetName.get(drawingPath);
                if (sheetName == null || sheetName.isEmpty()) {
                    sheetName = UNKNOWN_SHEET_NAME;
                }
                extractDrawingXml(zipFile, entry, sheetName, xmlFactory, consumer);
            }

            // 6. すべての comments*.xml からセルコメントを抽出
            for (String commentPath : allCommentPaths) {
                if (!processedPaths.add(commentPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(commentPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = targetPathToSheetName.get(commentPath);
                if (sheetName == null || sheetName.isEmpty()) {
                    sheetName = UNKNOWN_SHEET_NAME;
                }
                extractCommentsXml(zipFile, entry, sheetName, xmlFactory, consumer);
            }

            // 7. スレッド形式コメント（Excel 365以降）が存在する場合も抽出
            for (String threadedPath : allThreadedCommentPaths) {
                if (!processedPaths.add(threadedPath)) {
                    continue;
                }
                ZipEntry entry = entryMap.get(threadedPath);
                if (entry == null) {
                    continue;
                }
                String sheetName = targetPathToSheetName.get(threadedPath);
                if (sheetName == null || sheetName.isEmpty()) {
                    sheetName = UNKNOWN_SHEET_NAME;
                }
                extractThreadedCommentsXml(zipFile, entry, sheetName, xmlFactory, consumer);
            }
        }
    }

    /**
     * XXE対策を施したStAXのXMLInputFactoryを生成する。
     */
    private static XMLInputFactory createSecureXmlInputFactory() {
        XMLInputFactory factory = XMLInputFactory.newInstance();
        try {
            factory.setProperty(XMLInputFactory.SUPPORT_DTD, Boolean.FALSE);
        } catch (IllegalArgumentException ignored) {
            // 実装によって未対応の場合は無視
        }
        try {
            factory.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, Boolean.FALSE);
        } catch (IllegalArgumentException ignored) {
            // 実装によって未対応の場合は無視
        }
        return factory;
    }

    /**
     * xl/workbook.xml を解析し、rId → シート名 のマップを構築する。
     */
    private static Map<String, String> parseWorkbookSheetMap(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            XMLInputFactory xmlFactory) {
        Map<String, String> map = new HashMap<String, String>();
        ZipEntry entry = entryMap.get("xl/workbook.xml");
        if (entry == null) {
            return map;
        }

        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);
            while (reader.hasNext()) {
                int event = reader.next();
                if (event == XMLStreamConstants.START_ELEMENT && "sheet".equals(reader.getLocalName())) {
                    String name = reader.getAttributeValue(null, "name");
                    String rId = findAttributeByLocalName(reader, "id");
                    if (rId != null && name != null) {
                        map.put(rId, name);
                    }
                }
            }
        } catch (Exception ignored) {
            // 個別XMLの不整合時は可能な範囲のマップを返す
        } finally {
            closeQuietly(reader);
        }
        return map;
    }

    /**
     * xl/_rels/workbook.xml.rels を解析し、シートXMLパス（小文字）→ シート名 のマップを構築する。
     */
    private static Map<String, String> parseWorkbookRels(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            Map<String, String> rIdToSheetName,
            XMLInputFactory xmlFactory) {
        Map<String, String> sheetPathToName = new HashMap<String, String>();
        ZipEntry entry = entryMap.get("xl/_rels/workbook.xml.rels");
        if (entry == null) {
            return sheetPathToName;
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
                        String sheetName = rIdToSheetName.get(id);
                        if (sheetName != null) {
                            String resolved = resolveZipPath("xl/", target).toLowerCase(Locale.ROOT);
                            sheetPathToName.put(resolved, sheetName);
                        }
                    }
                }
            }
        } catch (Exception ignored) {
            // 不整合時は取得済みマップを返す
        } finally {
            closeQuietly(reader);
        }
        return sheetPathToName;
    }

    /**
     * シートの .rels ファイルを解析し、紐づく drawing / comments XML とシート名を対応付ける。
     */
    private static void parseSheetRels(
            ZipFile zipFile,
            Map<String, ZipEntry> entryMap,
            String sheetPath,
            String sheetName,
            Map<String, String> targetPathToSheetName,
            XMLInputFactory xmlFactory) {
        int lastSlash = sheetPath.lastIndexOf('/');
        String dir = lastSlash >= 0 ? sheetPath.substring(0, lastSlash + 1) : "";
        String fileName = lastSlash >= 0 ? sheetPath.substring(lastSlash + 1) : sheetPath;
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
                            || typeLower.endsWith("/threadedcomments")) {
                        String resolved = resolveZipPath(dir, target).toLowerCase(Locale.ROOT);
                        targetPathToSheetName.put(resolved, sheetName);
                    }
                }
            }
        } catch (Exception ignored) {
            // 個別シートのrels読み込み失敗は無視して継続
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * drawing*.xml をStAXでストリーミング解析し、各図形（xdr:sp / xdr:grpSp内ネスト含む）の
     * テキストを抽出する。mc:Fallback内の重複定義は除外する。
     */
    private static void extractDrawingXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) {
        XMLStreamReader reader = null;
        try (InputStream is = zipFile.getInputStream(entry)) {
            reader = xmlFactory.createXMLStreamReader(is);

            // mc:Fallback 内の重複図形をスキップするためのネスト深度
            int fallbackDepth = 0;
            // xdr:sp のネスト深度（通常1だがグループ内ネストにも対応）
            int spDepth = 0;
            // xdr:graphicFrame のネスト深度（SmartArt・図形内テーブル等）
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
        } catch (Exception ignored) {
            // 一部図形XMLが破損していてもファイル全体の処理を継続する
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * comments*.xml をStAXでストリーミング解析し、各セルコメント（</comment>境界）を抽出する。
     */
    private static void extractCommentsXml(
            ZipFile zipFile,
            ZipEntry entry,
            String sheetName,
            XMLInputFactory xmlFactory,
            Consumer<ExtractedItem> consumer) {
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
        } catch (Exception ignored) {
            // 個別コメントXMLの破損時は無視して継続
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
            Consumer<ExtractedItem> consumer) {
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
        } catch (Exception ignored) {
            // 個別スレッドコメントXMLの破損時は無視して継続
        } finally {
            closeQuietly(reader);
        }
    }

    /**
     * 段落バッファの内容を図形バッファへ連結する（段落間は半角スペース区切り）。
     */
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

    /**
     * 空でないテキストを抽出結果としてコールバックへ通知する。
     */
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
            if (c == '\r' || c == '\n' || c == '\t') {
                if (!prevSpace && sb.length() > 0) {
                    sb.append(' ');
                    prevSpace = true;
                }
            } else if (c == ' ') {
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

    /**
     * 名前空間に依存せずローカル属性名で属性値を取得する。
     */
    private static String findAttributeByLocalName(XMLStreamReader reader, String localName) {
        int count = reader.getAttributeCount();
        for (int i = 0; i < count; i++) {
            if (localName.equals(reader.getAttributeLocalName(i))) {
                return reader.getAttributeValue(i);
            }
        }
        return null;
    }

    /**
     * ZIP内の相対パス（../ や先頭スラッシュ含む）を正規化する。
     */
    private static String resolveZipPath(String baseDir, String target) {
        String unified = target.replace('\\', '/');
        String combined;
        if (unified.startsWith("/")) {
            combined = unified.substring(1);
        } else {
            combined = baseDir + unified;
        }
        return normalizeZipPath(combined);
    }

    /**
     * ZIPパス内の "." / ".." / 重複スラッシュを解決する。
     */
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

    /**
     * XMLStreamReaderを安全にクローズする。
     */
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
