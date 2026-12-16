import java.io.IOException;
import java.io.Reader;
import java.text.Normalizer;

import org.apache.lucene.analysis.Analyzer;
import org.apache.lucene.analysis.LowerCaseFilter;
import org.apache.lucene.analysis.TokenStream;
import org.apache.lucene.analysis.Tokenizer;
import org.apache.lucene.analysis.tokenattributes.CharTermAttribute;
import org.apache.lucene.analysis.tokenattributes.OffsetAttribute;
import org.apache.lucene.analysis.tokenattributes.PositionIncrementAttribute;

/**
 * 日本語Excel文書向けカスタムアナライザー（lucene-core 単体動作版）。
 * <p>
 * lucene-analyzers-common に依存せず、lucene-core 標準の Tokenizer および
 * LowerCaseFilter のみで 1〜2文字 N-Gram（サロゲートペア対応）を実現する。
 * トークン化前にNFKC正規化（半角カタカナ→全角カタカナ、濁点・半濁点結合、
 * 全角英数字→半角英数字）を行うため、半角濁音（例: ﾃﾞｽﾄ → デスト）も正確に一致する。
 * </p>
 */
public class JapaneseExcelAnalyzer extends Analyzer {

    /**
     * 入力ストリームに対してトークン化前のNFKC正規化リーダーを適用する。
     *
     * @param fieldName フィールド名
     * @param reader    元の文字入力ストリーム
     * @return NFKC正規化済みストリーム
     */
    @Override
    protected Reader initReader(String fieldName, Reader reader) {
        return new NfkcNormalizingReader(reader);
    }

    /**
     * 内蔵 1〜2文字 N-Gram トークナイザーと小文字化フィルターを構築する。
     *
     * @param fieldName フィールド名
     * @return トークンストリーム構成
     */
    @Override
    protected TokenStreamComponents createComponents(String fieldName) {
        Tokenizer tokenizer = new NGram12Tokenizer();
        TokenStream stream = new LowerCaseFilter(tokenizer);
        return new TokenStreamComponents(tokenizer, stream);
    }

    /**
     * 文字列にNFKC正規化および日本語記号ゆらぎ正規化（波ダッシュ 〜 / 全角チルダ ～ → ~）を適用する。
     *
     * @param text 対象文字列
     * @return 正規化後の文字列（nullの場合は空文字）
     */
    public static String normalizeText(String text) {
        if (text == null || text.isEmpty()) {
            return "";
        }
        String nfkc = Normalizer.normalize(text, Normalizer.Form.NFKC);
        return normalizeJapaneseSymbols(nfkc);
    }

    /**
     * NFKCでは吸収されない日本語記号ゆらぎ（U+301C 波ダッシュ等）を統一する。
     */
    public static String normalizeJapaneseSymbols(String text) {
        if (text == null || text.isEmpty()) {
            return "";
        }
        // 波ダッシュ（〜: U+301C）および全角チルダ（～: U+FF5E）を半角チルダ（~）へ統一
        if (text.indexOf('\u301C') < 0 && text.indexOf('\uFF5E') < 0) {
            return text;
        }
        StringBuilder sb = new StringBuilder(text.length());
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            if (c == '\u301C' || c == '\uFF5E') {
                sb.append('~');
            } else {
                sb.append(c);
            }
        }
        return sb.toString();
    }

    /**
     * セル内の改行・半角スペース・全角スペース等を除去し、空白無視の圧縮文字列を生成する。
     * <p>
     * ただし空白の前後がいずれも数字（全角数字含む）の場合は、日付や数値の粘着誤結合
     * （例: "2025/4/1 9:00" → "2025/4/19:00"）を防ぐため U+001F 区切りを挿入する。
     * </p>
     */
    public static String stripIntraCellWhitespace(String text) {
        if (text == null || text.isEmpty()) {
            return "";
        }
        StringBuilder sb = new StringBuilder(text.length());
        boolean pendingSpace = false;
        char lastNonSpace = 0;
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            if (c == ' ' || c == '\t' || c == '\r' || c == '\n' || c == '\u3000' || c == '\u00A0') {
                if (sb.length() > 0) {
                    pendingSpace = true;
                }
                continue;
            }
            if (pendingSpace) {
                if (isDecimalDigitChar(lastNonSpace) && isDecimalDigitChar(c)) {
                    sb.append('\u001F');
                }
                pendingSpace = false;
            }
            sb.append(c);
            lastNonSpace = c;
        }
        return sb.toString();
    }

    private static boolean isDecimalDigitChar(char c) {
        return (c >= '0' && c <= '9') || (c >= '\uFF10' && c <= '\uFF19');
    }

    /**
     * 最小1文字・最大2文字のN-GramをO(1)メモリで逐次生成する軽量トークナイザー。
     * <p>
     * 入力 "ABC" に対し、位置増分1で "A", "AB", "B", "BC", "C" を生成する。
     * Lucene標準の QueryBuilder.createPhraseQuery と組み合わせることで、
     * 1文字・2文字・長文いずれの任意部分一致も語順厳密に高速検索できる。
     * </p>
     */
    private static final class NGram12Tokenizer extends Tokenizer {

        private final CharTermAttribute termAttr = addAttribute(CharTermAttribute.class);
        private final OffsetAttribute offsetAttr = addAttribute(OffsetAttribute.class);
        private final PositionIncrementAttribute posIncAttr = addAttribute(PositionIncrementAttribute.class);

        private boolean initialized = false;
        private int currCp = -1;
        private int nextCp = -1;
        private int currStartOff = 0;
        private int currEndOff = 0;
        private int nextStartOff = 0;
        private int nextEndOff = 0;
        private boolean emitBigramNext = false;

        private int charOffset = 0;
        private int pushbackChar = -1;

        @Override
        public boolean incrementToken() throws IOException {
            clearAttributes();

            if (!initialized) {
                initialized = true;
                readIntoCurrent();
                if (currCp != -1) {
                    readIntoNext();
                }
            }

            if (currCp == -1) {
                return false;
            }

            posIncAttr.setPositionIncrement(1);

            if (!emitBigramNext) {
                // 1-gram を出力
                char[] buf = termAttr.resizeBuffer(2);
                int len = Character.toChars(currCp, buf, 0);
                termAttr.setLength(len);
                offsetAttr.setOffset(correctOffset(currStartOff), correctOffset(currEndOff));

                if (nextCp != -1) {
                    emitBigramNext = true;
                } else {
                    currCp = -1;
                }
                return true;
            } else {
                // 2-gram を出力し、先読み文字を現在位置へ進める
                char[] buf = termAttr.resizeBuffer(4);
                int len1 = Character.toChars(currCp, buf, 0);
                int len2 = Character.toChars(nextCp, buf, len1);
                termAttr.setLength(len1 + len2);
                offsetAttr.setOffset(correctOffset(currStartOff), correctOffset(nextEndOff));

                emitBigramNext = false;
                currCp = nextCp;
                currStartOff = nextStartOff;
                currEndOff = nextEndOff;
                readIntoNext();
                return true;
            }
        }

        private void readIntoCurrent() throws IOException {
            currStartOff = charOffset;
            currCp = readNextCodePoint();
            currEndOff = charOffset;
        }

        private void readIntoNext() throws IOException {
            nextStartOff = charOffset;
            nextCp = readNextCodePoint();
            nextEndOff = charOffset;
        }

        /**
         * サロゲートペアを正しく考慮して次のUnicodeコードポイントを1つ読み込む。
         */
        private int readNextCodePoint() throws IOException {
            int c1;
            if (pushbackChar != -1) {
                c1 = pushbackChar;
                pushbackChar = -1;
            } else {
                c1 = input.read();
            }
            if (c1 == -1) {
                return -1;
            }
            charOffset++;
            char ch1 = (char) c1;
            if (Character.isHighSurrogate(ch1)) {
                int c2 = input.read();
                if (c2 != -1) {
                    char ch2 = (char) c2;
                    if (Character.isLowSurrogate(ch2)) {
                        charOffset++;
                        return Character.toCodePoint(ch1, ch2);
                    }
                    pushbackChar = c2;
                }
            }
            return c1;
        }

        @Override
        public void end() throws IOException {
            super.end();
            int finalOffset = correctOffset(charOffset);
            offsetAttr.setOffset(finalOffset, finalOffset);
        }

        @Override
        public void reset() throws IOException {
            super.reset();
            initialized = false;
            currCp = -1;
            nextCp = -1;
            currStartOff = 0;
            currEndOff = 0;
            nextStartOff = 0;
            nextEndOff = 0;
            emitBigramNext = false;
            charOffset = 0;
            pushbackChar = -1;
        }
    }

    /**
     * ストリームをチャンク単位で読み込みつつ、合成文字・半角濁点・サロゲートペアの
     * 境界を壊さないようにNFKC正規化を行うリーダー。
     */
    private static final class NfkcNormalizingReader extends Reader {

        private static final int CHUNK_SIZE = 4096;

        private final Reader source;
        private final char[] rawBuffer = new char[CHUNK_SIZE];
        private String normalizedChunk = null;
        private int chunkPos = 0;
        private int pendingChar = -1;
        private boolean eofReached = false;

        NfkcNormalizingReader(Reader source) {
            this.source = source;
        }

        @Override
        public int read(char[] cbuf, int off, int len) throws IOException {
            if (len == 0) {
                return 0;
            }
            int totalCopied = 0;
            while (totalCopied < len) {
                if (normalizedChunk == null || chunkPos >= normalizedChunk.length()) {
                    if (!fillNextChunk()) {
                        return totalCopied == 0 ? -1 : totalCopied;
                    }
                }
                int available = normalizedChunk.length() - chunkPos;
                int toCopy = Math.min(available, len - totalCopied);
                normalizedChunk.getChars(chunkPos, chunkPos + toCopy, cbuf, off + totalCopied);
                chunkPos += toCopy;
                totalCopied += toCopy;
            }
            return totalCopied;
        }

        private boolean fillNextChunk() throws IOException {
            if (eofReached && pendingChar == -1) {
                return false;
            }

            StringBuilder sb = new StringBuilder(CHUNK_SIZE + 16);
            if (pendingChar != -1) {
                sb.append((char) pendingChar);
                pendingChar = -1;
            }

            if (!eofReached) {
                int readCount = source.read(rawBuffer, 0, CHUNK_SIZE);
                if (readCount == -1) {
                    eofReached = true;
                } else {
                    sb.append(rawBuffer, 0, readCount);
                    // チャンク末尾が基底文字や上位サロゲートの場合、後続の濁点・結合文字と分断しないよう先読みする
                    while (true) {
                        int next = source.read();
                        if (next == -1) {
                            eofReached = true;
                            break;
                        }
                        char nextChar = (char) next;
                        if (isContinuationChar(nextChar)) {
                            sb.append(nextChar);
                        } else {
                            pendingChar = next;
                            break;
                        }
                    }
                }
            }

            if (sb.length() == 0) {
                return false;
            }

            normalizedChunk = normalizeJapaneseSymbols(Normalizer.normalize(sb.toString(), Normalizer.Form.NFKC));
            chunkPos = 0;
            return true;
        }

        private static boolean isContinuationChar(char c) {
            if (c == '\uFF9E' || c == '\uFF9F') {
                // 半角濁点（ﾞ）・半角半濁点（ﾟ）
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

        @Override
        public void close() throws IOException {
            source.close();
        }
    }
}
