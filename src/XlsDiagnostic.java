import java.io.ByteArrayInputStream;
import java.io.DataInputStream;
import java.io.File;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;

import org.apache.poi.hssf.record.RecordFactory;
import org.apache.poi.hssf.record.RecordFactoryInputStream;
import org.apache.poi.hssf.record.RecordInputStream;
import org.apache.poi.poifs.filesystem.DirectoryNode;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;

/**
 * Apache POI で解析エラーとなる .xls ファイルの原因レコードを特定するための読み取り専用診断ツール。
 * <p>
 * レコード種別・オフセット・サイズ・先頭フラグバイト・例外箇所のみを出力し、
 * セル本文やファイル内容の文字列は一切表示しない（機密資料でも安全に診断可能）。
 * 実行方法: {@code run_diag.bat "file.xls"}
 * </p>
 */
public final class XlsDiagnostic {
    /** 詳細ログを出力する失敗レコードの上限件数 */
    private static final int MAX_PRINT = 20;
    /** 診断で使用する主要 BIFF8 レコード SID 定数群 */
    private static final int CONTINUE = 0x3C, SST = 0xFC, BOF = 0x809, EOF = 0x0A, FILEPASS = 0x2F;

    private XlsDiagnostic() {
    }

    public static void main(String[] args) throws Exception {
        if (args.length != 1) {
            System.out.println("Usage: run_diag.bat <file.xls>");
            return;
        }

        // --- フェーズ1: OLE2 コンテナから Workbook ストリーム全体をバイト配列へ読み込む ---
        byte[] data;
        try (POIFSFileSystem fs = new POIFSFileSystem(new File(args[0]), true)) {
            DirectoryNode root = fs.getRoot();
            String stream = null;
            for (String n : new String[] { "Workbook", "WORKBOOK", "BOOK", "Book" }) {
                if (root.hasEntry(n)) { stream = n; break; }
            }
            // ストリーム名および BIFF5(Book) / VBA マクロ / ActiveX(Ctls) の有無を表示
            System.out.println("stream      : " + stream + " (has Book=" + root.hasEntry("Book")
                    + ", VBA=" + root.hasEntry("_VBA_PROJECT_CUR") + ", Ctls=" + root.hasEntry("Ctls") + ")");
            if (stream == null) { return; }
            int size = ((org.apache.poi.poifs.filesystem.DocumentEntry) root.getEntry(stream)).getSize();
            data = new byte[size];
            try (InputStream in = root.createDocumentInputStream(stream)) {
                new DataInputStream(in).readFully(data);
            }
        }

        String firstFail = "none";
        String sstResult = "none";

        // --- フェーズ2: 「主レコード + 後続 CONTINUE」単位で切り出し、1レコードずつ独立して POI 解析 ---
        int pos = 0, total = 0, failed = 0, sheetNo = -1, depth = 0;
        boolean first = true;
        while (pos + 4 <= data.length) {
            int sid = u16(data, pos), len = u16(data, pos + 2);
            if (sid == 0 && len == 0) { break; }
            if (pos + 4 + len > data.length) {
                System.out.println("TRUNCATED   : sid=0x" + Integer.toHexString(sid) + " offset=" + pos);
                break;
            }

            // 主レコード本体と直後に続くすべての CONTINUE レコードの区間（開始・終了オフセット）を収集
            int end = pos + 4 + len;
            List<int[]> segs = new ArrayList<int[]>();
            segs.add(new int[] { pos + 4, end });
            while (end + 4 <= data.length && u16(data, end) == CONTINUE && end + 4 + u16(data, end + 2) <= data.length) {
                int l = u16(data, end + 2);
                segs.add(new int[] { end + 4, end + 4 + l });
                end += 4 + l;
            }
            total++;

            // BOF / EOF でワークブック本体か何番目のシートかを追跡し、FILEPASS 検出時は暗号化として中断
            if (sid == BOF) {
                if (depth == 0) { sheetNo++; }
                depth++;
                if (first) {
                    System.out.println("BOF version : 0x" + Integer.toHexString(u16(data, pos + 4)) + " (0x600 = BIFF8)");
                    first = false;
                }
            } else if (sid == EOF) {
                depth--;
            } else if (sid == FILEPASS) {
                System.out.println("ENCRYPTED   : FilePass found, stop.");
                return;
            }

            // 切り出した1レコード分のバイト列だけで独立した RecordInputStream を作り、POI のパース成否を検証
            try {
                RecordInputStream in = new RecordInputStream(new ByteArrayInputStream(data, pos, end - pos));
                in.nextRecord();
                RecordFactory.createSingleRecord(in);
            } catch (Throwable t) {
                failed++;
                if (failed == 1) {
                    firstFail = "0x" + Integer.toHexString(sid) + "@" + pos + "/cont" + (segs.size() - 1);
                }
                if (failed <= MAX_PRINT) {
                    // 根本例外（cause）を辿り、レコード種別・位置・CONTINUE先頭バイト・POIスタックトレースを出力
                    Throwable c = t;
                    while (c.getCause() != null && c.getCause() != c) { c = c.getCause(); }
                    Class<?> cls = RecordFactory.getRecordClass(sid);
                    System.out.println("FAILED      : " + (cls == null ? "Unknown" : cls.getSimpleName())
                            + " sid=0x" + Integer.toHexString(sid) + " offset=" + pos + " len=" + len
                            + " continues=" + (segs.size() - 1) + " part=" + (sheetNo == 0 ? "workbook" : "sheet#" + sheetNo)
                            + " depth=" + depth);
                    System.out.println("   error    : " + c.getClass().getSimpleName() + ": " + c.getMessage());
                    StringBuilder sb = new StringBuilder();
                    for (int i = 1; i < segs.size() && i <= 12; i++) {
                        int[] s = segs.get(i);
                        sb.append(s[1] > s[0] ? String.format("%02X ", data[s[0]] & 0xFF) : "-- ");
                    }
                    System.out.println("   CONTINUE first bytes: " + sb);
                    int shown = 0;
                    for (StackTraceElement e : c.getStackTrace()) {
                        if (e.getClassName().startsWith("org.apache.poi") && shown++ < 7) {
                            System.out.println("   at " + e);
                        }
                    }
                }
            }

            // SST レコードについては POI とは独立に [MS-XLS] 仕様通りの整合性検証も実施する
            if (sid == SST) { sstResult = checkSst(data, segs); }
            pos = end;
        }
        System.out.println("records     : total=" + total + " failed=" + failed);

        // --- フェーズ3: 本番インデクサと同じ連続ストリーム読込で再現性を確認し、1行サマリを出力 ---
        String streamResult = checkWholeStream(data);
        System.out.println("SUMMARY     : fail=" + failed + " first=" + firstFail
                + " sst=" + sstResult + " stream=" + streamResult);
    }

    /**
     * HSSFEventFactory と同じ RecordFactoryInputStream を用いてストリーム全体を通し読み込みし、
     * 連続読込時のみ発生するエラーがないか確認する。
     */
    private static String checkWholeStream(byte[] data) {
        int n = 0;
        String last = "none";
        try {
            RecordFactoryInputStream in = new RecordFactoryInputStream(new ByteArrayInputStream(data), false);
            org.apache.poi.hssf.record.Record r;
            while ((r = in.nextRecord()) != null) {
                n++;
                last = r.getClass().getSimpleName();
            }
            System.out.println("stream check: OK records=" + n);
            return "OK";
        } catch (Throwable t) {
            System.out.println("stream check: NG after record#" + n + " (" + last + ") "
                    + t.getClass().getSimpleName() + ": " + t.getMessage());
            return "NG#" + n + "/" + last;
        }
    }

    /**
     * [MS-XLS] 仕様に従って SST を独立走査し、ファイル自体の破損か POI の誤読かを切り分ける。
     * 文字列自体は一切出力せず、件数・ふりがな数・余剰バイト数のみを表示する。
     */
    private static String checkSst(byte[] d, List<int[]> segs) {
        Cur c = new Cur(d, segs);
        int i = 0, rich = 0, ext = 0, mismatch = 0, firstMismatch = -1;
        long unique = -1;
        try {
            // 先頭8バイト: 参照総数（読み飛ばし）とユニーク文字列数
            c.i32();
            unique = c.i32();
            for (; i < unique; i++) {
                // 文字数・フラグ・書式ラン数・ふりがなデータ長を読み取る
                int cch = c.u16();
                int flags = c.u8();
                int runs = (flags & 8) != 0 ? c.u16() : 0;
                int cb = (flags & 4) != 0 ? c.i32() : 0;
                if (cb < 0) { throw new IllegalStateException("negative cbExtRst"); }

                // 文字データ本体と書式ラン（1件4バイト）をスキップ
                c.chars(cch, (flags & 1) != 0);
                if (runs > 0) { rich++; }
                c.skip(runs * 4);

                // ふりがな（ExtRst）がある場合は外側長 cb 分を読み、内部ヘッダとのサイズ矛盾有無も集計
                if (cb > 0) {
                    ext++;
                    byte[] x = c.bytes(cb);
                    if (cb >= 14 && u16(x, 0) == 1) {
                        int need = 14 + u16(x, 10) * 2 + u16(x, 8) * 6;
                        if (need > cb || (u16(x, 10) != u16(x, 12) && !(u16(x, 10) == 0))) {
                            mismatch++;
                            if (firstMismatch < 0) { firstMismatch = i; }
                        }
                    }
                }
            }
            System.out.println("SST check   : OK strings=" + unique + " rich=" + rich + " phonetic=" + ext
                    + " phoneticSizeMismatch=" + mismatch + " firstMismatch=" + firstMismatch
                    + " leftoverBytes=" + c.left());
            return "OK" + unique;
        } catch (RuntimeException e) {
            System.out.println("SST check   : NG at string#" + i + " of " + unique + " rich=" + rich + " phonetic=" + ext
                    + " phoneticSizeMismatch=" + mismatch + " firstMismatch=" + firstMismatch
                    + " reason=" + e.getMessage());
            return "NG#" + i + "/" + unique;
        }
    }

    /** バイト配列の指定位置からリトルエンディアンの符号なし16ビット整数を読み取る。 */
    private static int u16(byte[] b, int p) {
        return (b[p] & 0xFF) | ((b[p + 1] & 0xFF) << 8);
    }

    /**
     * SST 本体および複数 CONTINUE 区間をまたいでバイト列を読み進める診断用カーソル。
     */
    private static final class Cur {
        final byte[] d; final List<int[]> s; int seg = 0, p;
        Cur(byte[] d, List<int[]> s) { this.d = d; this.s = s; this.p = s.get(0)[0]; }

        /** 1バイトを符号なし整数で読み取る（区間末尾に達したら次の CONTINUE 区間へ移動）。 */
        int u8() {
            while (p >= s.get(seg)[1]) {
                if (++seg >= s.size()) { throw new IllegalStateException("ran past end of SST"); }
                p = s.get(seg)[0];
            }
            return d[p++] & 0xFF;
        }

        /** リトルエンディアンの符号なし16ビット整数を読み取る。 */
        int u16() { int a = u8(); return a | (u8() << 8); }

        /** リトルエンディアンの32ビット整数を読み取る。 */
        int i32() { int a = u16(); return a | (u16() << 16); }

        /** 指定バイト数を読み飛ばす。 */
        void skip(int n) { while (n-- > 0) { u8(); } }

        /** 指定バイト数を配列として読み出す（残量不足時は例外を送出）。 */
        byte[] bytes(int n) {
            if (n > left()) { throw new IllegalStateException("cbExtRst larger than remaining data"); }
            byte[] r = new byte[n];
            for (int i = 0; i < n; i++) { r[i] = (byte) u8(); }
            return r;
        }

        /** 現在位置から最終セグメント末尾までの未読残バイト数を返す。 */
        int left() {
            int r = s.get(seg)[1] - p;
            for (int i = seg + 1; i < s.size(); i++) { r += s.get(i)[1] - s.get(i)[0]; }
            return r;
        }

        /**
         * 指定文字数分の文字データを読み飛ばす。
         * CONTINUE 境界を跨ぐ場合は先頭1バイトの圧縮フラグ（0/1）を検証して文字幅を更新する。
         */
        void chars(int n, boolean wide) {
            while (n > 0) {
                if (p >= s.get(seg)[1]) {
                    int f = u8();
                    if (f != 0 && f != 1) {
                        throw new IllegalStateException(String.format("bad flag 0x%02X at CONTINUE #%d", f, seg));
                    }
                    wide = f == 1;
                }
                u8();
                if (wide) { u8(); }
                n--;
            }
        }
    }
}
