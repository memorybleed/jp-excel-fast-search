import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;

/**
 * BIFF8 形式の Workbook ストリームから共有文字列テーブル（SST）のみを独自に読み取るフィルタストリーム。
 * <p>
 * Apache POI 5.2.5 はふりがな（ExtRst）ブロック内部に記載された長さを信用して読み進めるため、
 * 外側の cbExtRst と食い違いがあるファイルでは後続文字列の読取位置がずれ、
 * 「Invalid compressFlag」例外や無警告の文字化けを引き起こす。
 * 本クラスは [MS-XLS] 仕様に従って外側の cbExtRst を基準に SST を独自解析し、
 * POI 側には空の SST レコードを渡すことで誤読を回避する。SST 以外のレコードはそのまま透過させる。
 * </p>
 */
public final class XlsWorkbookStream extends InputStream {
    /** 共有文字列テーブル（SST）のレコード SID */
    private static final int SID_SST = 0xFC;
    /** 長大レコードを分割継続する CONTINUE のレコード SID */
    private static final int SID_CONTINUE = 0x3C;
    /** 暗号化ブックを示す FILEPASS のレコード SID */
    private static final int SID_FILEPASS = 0x2F;

    /** 元の Workbook ストリーム */
    private final InputStream in;
    /** SST から抽出した共有文字列リスト（シート本文の解析開始前までに確定する） */
    private final List<String> strings = new ArrayList<String>();
    /** 下流（POI）へ返却する現在のレコード送出バッファ */
    private byte[] buf = new byte[0];
    /** 送出バッファ内の現在読込位置 */
    private int pos = 0;
    /** SST 終端検出のために先読みした次レコードのヘッダ（最大4バイト） */
    private byte[] pendingHeader = null;
    /** 暗号化検出後または終端付近でレコード解釈を止め、無加工透過するフラグ */
    private boolean passThrough = false;
    /** SST 解析中に破損等を検知した場合のエラー理由（完全成功時は null） */
    private String sstError = null;

    /**
     * 指定した Workbook ストリームをラップする。
     *
     * @param in POIFS から取得した Workbook ドキュメントストリーム
     */
    public XlsWorkbookStream(InputStream in) {
        this.in = in;
    }

    /**
     * これまで読み取った共有文字列の変更不可ビューを返す。
     * リスト自体は SST 通過時に随時追記され、最初のシート開始前には全件が揃う。
     */
    public List<String> getStrings() {
        return Collections.unmodifiableList(strings);
    }

    /**
     * SST が完全に読み取れた場合は null、途中で異常終了した場合は理由文字列を返す。
     */
    public String getSstError() {
        return sstError;
    }

    @Override
    public int available() throws IOException {
        return (buf.length - pos) + (pendingHeader == null ? 0 : pendingHeader.length) + in.available();
    }

    @Override
    public int read() throws IOException {
        if (pos >= buf.length && !fill()) {
            return -1;
        }
        return buf[pos++] & 0xFF;
    }

    @Override
    public int read(byte[] b, int off, int len) throws IOException {
        if (len == 0) {
            return 0;
        }
        if (pos >= buf.length && !fill()) {
            return -1;
        }
        int n = Math.min(len, buf.length - pos);
        System.arraycopy(buf, pos, b, off, n);
        pos += n;
        return n;
    }

    @Override
    public void close() throws IOException {
        in.close();
    }

    /**
     * 次の1レコード（ヘッダ＋ペイロード）を内部バッファへ読み込む。
     * SST レコードのみ後続 CONTINUE をまとめて独自解析し、POI 向けには空の SST へ差し替える。
     *
     * @return 返却可能なバイトが読み込めた場合 true、ストリーム終端なら false
     */
    private boolean fill() throws IOException {
        pos = 0;

        // 透過モード時はレコード境界を見ず、チャンク単位でそのまま転送する
        if (passThrough) {
            buf = readUpTo(8192);
            return buf.length > 0;
        }

        // 先読み済みヘッダがあればそれを使い、なければ入力から4バイト（SID 2B + 長さ 2B）を読む
        byte[] header = pendingHeader != null ? pendingHeader : readUpTo(4);
        pendingHeader = null;
        if (header.length < 4) {
            // 4バイト未満しか残っていない場合は終端断片としてそのまま返し、以降透過モードにする
            buf = header;
            passThrough = true;
            return buf.length > 0;
        }

        // ヘッダからレコード種別とデータ長を取得し、本体ペイロードを読み込む
        int sid = u16(header, 0);
        byte[] data = readUpTo(u16(header, 2));

        if (sid == SID_FILEPASS) {
            // 暗号化ファイルは以降のレコード本体が暗号化されているため、POI 側の暗号検知処理へ委ねる
            passThrough = true;
        } else if (sid == SID_SST) {
            // SST 本体と直後に連続する全 CONTINUE レコードをすべて収集する
            List<byte[]> segments = new ArrayList<byte[]>();
            segments.add(data);
            byte[] next = readUpTo(4);
            while (next.length == 4 && u16(next, 0) == SID_CONTINUE) {
                segments.add(readUpTo(u16(next, 2)));
                next = readUpTo(4);
            }
            // CONTINUE ではない先読みヘッダは次回の fill() で処理するため保持しておく
            if (next.length > 0) {
                pendingHeader = next;
            }

            // 収集した全セグメントから共有文字列を独自抽出する
            parseSst(segments);

            // POI には空の SST（総数0・ユニーク数0の8バイト本体）を渡し、POI 内の誤読を完全に回避する
            header = new byte[] { (byte) SID_SST, 0, 8, 0 };
            data = new byte[8];
        }

        // ヘッダとペイロードを連結して送出バッファに格納する
        buf = new byte[header.length + data.length];
        System.arraycopy(header, 0, buf, 0, header.length);
        System.arraycopy(data, 0, buf, header.length, data.length);
        return true;
    }

    /**
     * 元ストリームから最大 len バイトまで確実に読み込む（分割 read に対応）。
     * EOF に達した場合はその時点までのバイト配列を返す。
     */
    private byte[] readUpTo(int len) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream(Math.max(len, 16));
        byte[] tmp = new byte[Math.min(Math.max(len, 1), 8192)];
        int rest = len;
        while (rest > 0) {
            int n = in.read(tmp, 0, Math.min(tmp.length, rest));
            if (n <= 0) {
                break;
            }
            out.write(tmp, 0, n);
            rest -= n;
        }
        return out.toByteArray();
    }

    /**
     * SST 本体および後続 CONTINUE セグメント群を [MS-XLS] 仕様通りに解析し、
     * {@link #strings} へ格納する。
     * 途中でデータ欠損や不正フラグを検知した場合は、それまでに読めた文字列を保持したまま
     * {@link #sstError} に理由を記録する。
     */
    private void parseSst(List<byte[]> segments) {
        SegmentCursor c = new SegmentCursor(segments);
        long unique = -1L;
        try {
            // SST 先頭8バイト: cstTotal（参照総数・未使用）と cstUnique（ユニーク文字列数）
            c.readInt();
            unique = c.readInt() & 0xFFFFFFFFL;

            // 各 XLUnicodeRichExtendedString エントリを順次読み取る
            for (long i = 0; i < unique; i++) {
                // 文字数（2B）とオプションフラグ（1B: bit0=UTF-16LE, bit2=ふりがな有り, bit3=書式ラン有り）
                int charCount = c.readUShort();
                int flags = c.readUByte();
                // 書式ラン数（cRun: 2B）および拡張ふりがなデータ長（cbExtRst: 4B）
                int runCount = (flags & 0x08) != 0 ? c.readUShort() : 0;
                long extSize = (flags & 0x04) != 0 ? c.readInt() & 0xFFFFFFFFL : 0L;

                // 本文文字列を読み取る（CONTINUE 境界を跨ぐ場合は圧縮フラグを再判定）
                String text = c.readChars(charCount, (flags & 0x01) != 0);

                // 書式ラン（1件4バイト）とふりがな領域は内部構造を見ず、外側のバイト長だけで一括スキップする
                c.skip(runCount * 4L + extSize);
                strings.add(text);
            }
        } catch (IllegalStateException e) {
            // 破損 SST でも読取済みの文字列は残し、呼び出し元で部分失敗扱いとする
            sstError = "SST: " + e.getMessage() + " (" + strings.size() + "/" + unique + " strings read)";
        }
    }

    /** バイト配列の指定位置からリトルエンディアンの符号なし16ビット整数を読み取る。 */
    private static int u16(byte[] b, int p) {
        return (b[p] & 0xFF) | ((b[p + 1] & 0xFF) << 8);
    }

    /**
     * SST 本体および複数 CONTINUE セグメントを連結した仮想ストリームとして読み進めるカーソル。
     */
    private static final class SegmentCursor {
        private final List<byte[]> segments;
        /** 現在参照中のセグメント番号（0=SST本体、1以降=CONTINUE） */
        private int index = 0;
        /** 現在セグメント内のバイトオフセット */
        private int offset = 0;

        SegmentCursor(List<byte[]> segments) {
            this.segments = segments;
        }

        /** 1バイトを符号なし整数で読み取る（セグメント末尾到達時は次セグメントへ自動遷移）。 */
        int readUByte() {
            while (offset >= segments.get(index).length) {
                if (index + 1 >= segments.size()) {
                    throw new IllegalStateException("unexpected end of data");
                }
                index++;
                offset = 0;
            }
            return segments.get(index)[offset++] & 0xFF;
        }

        /** リトルエンディアンの符号なし16ビット整数を読み取る。 */
        int readUShort() {
            int low = readUByte();
            return low | (readUByte() << 8);
        }

        /** リトルエンディアンの32ビット整数を読み取る。 */
        int readInt() {
            int low = readUShort();
            return low | (readUShort() << 16);
        }

        /** 指定バイト数だけセグメントを跨いでスキップする（書式ランおよびふりがな領域の読み飛ばし用）。 */
        void skip(long count) {
            long rest = count;
            while (rest > 0) {
                int left = segments.get(index).length - offset;
                if (left >= rest) {
                    offset += (int) rest;
                    return;
                }
                rest -= left;
                if (index + 1 >= segments.size()) {
                    throw new IllegalStateException("unexpected end of data");
                }
                index++;
                offset = 0;
            }
        }

        /**
         * 指定文字数分のテキストを読み取る。
         * [MS-XLS] 仕様では文字データの途中で CONTINUE 境界を跨ぐ場合に限り、
         * 次セグメント先頭の1バイトに圧縮フラグ（0=1バイト圧縮、1=UTF-16LE）が再掲されるため、
         * 境界ごとにフラグを検証して文字幅を切り替える。
         */
        String readChars(int count, boolean wideAtStart) {
            boolean wide = wideAtStart;
            StringBuilder sb = new StringBuilder(count);
            while (sb.length() < count) {
                if (offset >= segments.get(index).length) {
                    int flag = readUByte();
                    if (flag > 1) {
                        throw new IllegalStateException("bad flag 0x" + Integer.toHexString(flag)
                                + " at CONTINUE #" + index);
                    }
                    wide = flag == 1;
                }
                sb.append((char) (wide ? readUShort() : readUByte()));
            }
            return sb.toString();
        }
    }
}
