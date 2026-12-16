import java.io.IOException;
import java.io.Reader;
import java.text.Normalizer;

import org.apache.lucene.analysis.Analyzer;
import org.apache.lucene.analysis.LowerCaseFilter;
import org.apache.lucene.analysis.TokenStream;
import org.apache.lucene.analysis.ngram.NGramTokenizer;

/**
 * 日本語Excel文書向けカスタムアナライザー。
 * <p>
 * トークン化前にNFKC正規化（半角カタカナ→全角カタカナ、濁点・半濁点結合、
 * 全角英数字→半角英数字）を実行し、1〜2文字のN-Gramと小文字化を組み合わせることで、
 * 単漢字・複合語・半角全角混在の部分一致検索を実現する。
 * </p>
 */
public class JapaneseExcelAnalyzer extends Analyzer {

    /** 最小N-Gram文字数 */
    public static final int MIN_GRAM = 1;

    /** 最大N-Gram文字数 */
    public static final int MAX_GRAM = 2;

    /**
     * 入力ストリームに対してトークン化前のNFKC正規化リーダーを適用する。
     * 濁点（ﾞ）・半濁点（ﾟ）を含む半角カタカナ（例: ﾃﾞｽﾄ → デスト）が
     * N-Gram分割前に1文字へ結合されるため、正確な部分一致が可能となる。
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
     * N-Gramトークナイザーと小文字化フィルターのチェーンを構築する。
     *
     * @param fieldName フィールド名
     * @return トークンストリーム構成
     */
    @Override
    protected TokenStreamComponents createComponents(String fieldName) {
        NGramTokenizer tokenizer = new NGramTokenizer(MIN_GRAM, MAX_GRAM);
        TokenStream stream = new LowerCaseFilter(tokenizer);
        return new TokenStreamComponents(tokenizer, stream);
    }

    /**
     * 文字列にNFKC正規化を適用するユーティリティメソッド。
     *
     * @param text 対象文字列
     * @return NFKC正規化後の文字列（nullの場合は空文字）
     */
    public static String normalizeText(String text) {
        if (text == null || text.isEmpty()) {
            return "";
        }
        return Normalizer.normalize(text, Normalizer.Form.NFKC);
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

        /**
         * 次のチャンクを読み込み、結合文字境界を考慮してNFKC正規化する。
         *
         * @return 読み込みデータが存在する場合 true、終端に達した場合 false
         * @throws IOException 読み込みエラー
         */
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
                            // 安全な分割境界に到達したため、次のチャンク先頭用に保持する
                            pendingChar = next;
                            break;
                        }
                    }
                }
            }

            if (sb.length() == 0) {
                return false;
            }

            normalizedChunk = Normalizer.normalize(sb.toString(), Normalizer.Form.NFKC);
            chunkPos = 0;
            return true;
        }

        /**
         * 直前文字と結合・結合ペアを形成し得る文字かどうかを判定する。
         *
         * @param c 判定対象文字
         * @return 直前文字と同一チャンクに含めるべき場合 true
         */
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
