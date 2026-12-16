import java.io.BufferedReader;
import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.InputStreamReader;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.regex.Pattern;

/**
 * UTF-8設定ファイル（search4excel.conf / search_query.conf）の読み込みおよび
 * パス・ワイルドカード判定ユーティリティクラス。
 * <p>
 * java.util.Properties と異なり、Windowsパスの単一バックスラッシュ（\）を
 * エスケープ不要でそのまま記述でき、同一キーを複数行に並べてリスト指定できる。
 * </p>
 */
public class AppConfig {

    /** 既定の全体設定ファイル名 */
    public static final String DEFAULT_MAIN_CONFIG = "search4excel.conf";

    /** 既定の検索条件設定ファイル名 */
    public static final String DEFAULT_QUERY_CONFIG = "search_query.conf";

    private final Map<String, List<String>> values = new LinkedHashMap<String, List<String>>();
    private final Path sourcePath;

    private AppConfig(Path sourcePath) {
        this.sourcePath = sourcePath;
    }

    /**
     * 指定パスの設定ファイルを読み込む。ファイルが存在しない場合は空の設定を返す。
     *
     * @param configPath 設定ファイルパス
     * @return 読み込み結果
     * @throws IOException 読み込みエラー
     */
    public static AppConfig loadIfExists(Path configPath) throws IOException {
        AppConfig config = new AppConfig(configPath);
        if (configPath == null || !Files.isRegularFile(configPath)) {
            return config;
        }
        try (BufferedReader reader = new BufferedReader(
                new InputStreamReader(new FileInputStream(configPath.toFile()), StandardCharsets.UTF_8))) {
            String line;
            boolean firstLine = true;
            while ((line = reader.readLine()) != null) {
                if (firstLine) {
                    // UTF-8 BOMが付与されている場合は除去する
                    if (!line.isEmpty() && line.charAt(0) == '\uFEFF') {
                        line = line.substring(1);
                    }
                    firstLine = false;
                }
                String trimmed = line.trim();
                if (trimmed.isEmpty() || trimmed.startsWith("#") || trimmed.startsWith(";")) {
                    continue;
                }
                int eqIdx = trimmed.indexOf('=');
                if (eqIdx <= 0) {
                    continue;
                }
                String key = trimmed.substring(0, eqIdx).trim().toLowerCase(Locale.ROOT);
                String val = trimmed.substring(eqIdx + 1).trim();
                // 検索キーワード内の二重引用符（完全連続一致指定）は保持し、それ以外の設定値のみ外側引用符を除去
                if (!"query.keyword".equals(key)
                        && val.length() >= 2 && val.startsWith("\"") && val.endsWith("\"")) {
                    val = val.substring(1, val.length() - 1);
                }
                if (val.isEmpty()) {
                    continue;
                }
                List<String> list = config.values.get(key);
                if (list == null) {
                    list = new ArrayList<String>();
                    config.values.put(key, list);
                }
                list.add(val);
            }
        }
        return config;
    }

    public Path getSourcePath() {
        return sourcePath;
    }

    public boolean exists() {
        return sourcePath != null && Files.isRegularFile(sourcePath);
    }

    /**
     * 設定ファイル内の相対パスを設定ファイル配置フォルダ基準で解決する。
     */
    public Path resolvePath(String rawPath) {
        Path p = Paths.get(rawPath);
        if (!p.isAbsolute() && sourcePath != null && sourcePath.getParent() != null) {
            return sourcePath.getParent().resolve(p).normalize();
        }
        return p;
    }

    /**
     * 指定キーに定義されたすべての値を記述順で取得する。
     */
    public List<String> getList(String key) {
        List<String> list = values.get(key.toLowerCase(Locale.ROOT));
        if (list == null) {
            return Collections.emptyList();
        }
        return Collections.unmodifiableList(list);
    }

    /**
     * 指定キーの最後の定義値を取得する（未定義時は既定値）。
     */
    public String getString(String key, String defaultValue) {
        List<String> list = values.get(key.toLowerCase(Locale.ROOT));
        if (list == null || list.isEmpty()) {
            return defaultValue;
        }
        return list.get(list.size() - 1);
    }

    /**
     * 指定キーの整数値を取得する（未定義・不正時は既定値）。
     */
    public int getInt(String key, int defaultValue) {
        String raw = getString(key, null);
        if (raw == null) {
            return defaultValue;
        }
        try {
            return Integer.parseInt(raw.trim());
        } catch (NumberFormatException e) {
            return defaultValue;
        }
    }

    /**
     * 指定キーの長整数値を取得する（未定義・不正時は既定値）。
     */
    public long getLong(String key, long defaultValue) {
        String raw = getString(key, null);
        if (raw == null) {
            return defaultValue;
        }
        try {
            return Long.parseLong(raw.trim());
        } catch (NumberFormatException e) {
            return defaultValue;
        }
    }

    /**
     * 指定キーの真偽値を取得する（true / yes / 1 / on を真とみなす）。
     */
    public boolean getBoolean(String key, boolean defaultValue) {
        String raw = getString(key, null);
        if (raw == null) {
            return defaultValue;
        }
        String lower = raw.trim().toLowerCase(Locale.ROOT);
        if ("true".equals(lower) || "yes".equals(lower) || "1".equals(lower) || "on".equals(lower)) {
            return true;
        }
        if ("false".equals(lower) || "no".equals(lower) || "0".equals(lower) || "off".equals(lower)) {
            return false;
        }
        return defaultValue;
    }

    /**
     * パス文字列を比較用キー（小文字・スラッシュ区切り・末尾スラッシュなし）へ正規化する。
     */
    public static String normalizePathKey(String rawPath) {
        if (rawPath == null || rawPath.trim().isEmpty()) {
            return "";
        }
        String p = rawPath.trim();
        try {
            if (p.contains(":") || p.startsWith("\\\\") || p.startsWith("/")) {
                p = Paths.get(p).toAbsolutePath().normalize().toString();
            }
        } catch (Exception ignored) {
            // ワイルドカードを含むパスなどはそのまま正規化
        }
        p = p.replace('\\', '/').toLowerCase(Locale.ROOT);
        while (p.length() > 1 && p.endsWith("/")) {
            p = p.substring(0, p.length() - 1);
        }
        return p;
    }

    /**
     * フォルダ前方一致検索用のキー（小文字・スラッシュ区切り・末尾スラッシュ付与）を生成する。
     */
    public static String toDirPrefixKey(String dirPath) {
        String norm = normalizePathKey(dirPath);
        if (norm.isEmpty()) {
            return "";
        }
        return norm.endsWith("/") ? norm : norm + "/";
    }

    /**
     * ワイルドカード（* および ?）を含むパターンを大文字小文字無視の正規表現へ変換する。
     */
    public static Pattern compileWildcardPattern(String wildcard) {
        StringBuilder regex = new StringBuilder();
        regex.append('^');
        for (int i = 0; i < wildcard.length(); i++) {
            char c = wildcard.charAt(i);
            switch (c) {
                case '*':
                    regex.append(".*");
                    break;
                case '?':
                    regex.append('.');
                    break;
                case '.':
                case '\\':
                case '[':
                case ']':
                case '(':
                case ')':
                case '+':
                case '^':
                case '$':
                case '{':
                case '}':
                case '|':
                    regex.append('\\').append(c);
                    break;
                default:
                    regex.append(c);
                    break;
            }
        }
        regex.append('$');
        return Pattern.compile(regex.toString(), Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE);
    }

    /**
     * 除外フォルダ定義リストに対して、指定ディレクトリが除外対象かどうかを判定する。
     * <ul>
     *   <li>パス区切り（\ や /）を含む定義: 絶対パスまたはサブパス一致（配下含む）</li>
     *   <li>パス区切りを含まない定義: フォルダ単体名での完全一致またはワイルドカード一致</li>
     * </ul>
     */
    public static boolean isDirectoryExcluded(File dir, List<String> excludeDirPatterns) {
        if (excludeDirPatterns == null || excludeDirPatterns.isEmpty() || dir == null) {
            return false;
        }
        String dirName = dir.getName();
        String dirKey = normalizePathKey(dir.getAbsolutePath());
        String dirPrefix = dirKey + "/";

        for (String rawPattern : excludeDirPatterns) {
            if (rawPattern == null || rawPattern.trim().isEmpty()) {
                continue;
            }
            String trimmed = rawPattern.trim();
            boolean hasSeparator = trimmed.indexOf('\\') >= 0 || trimmed.indexOf('/') >= 0 || trimmed.indexOf(':') >= 0;
            boolean hasWildcard = trimmed.indexOf('*') >= 0 || trimmed.indexOf('?') >= 0;

            if (!hasSeparator) {
                if (hasWildcard) {
                    if (compileWildcardPattern(trimmed).matcher(dirName).matches()) {
                        return true;
                    }
                } else if (dirName.equalsIgnoreCase(trimmed)) {
                    return true;
                }
            } else {
                String patKey = normalizePathKey(trimmed);
                if (hasWildcard) {
                    if (compileWildcardPattern(patKey).matcher(dirKey).matches()) {
                        return true;
                    }
                } else {
                    if (dirKey.equals(patKey) || dirPrefix.startsWith(patKey + "/") || dirKey.endsWith("/" + patKey)) {
                        return true;
                    }
                }
            }
        }
        return false;
    }

    /**
     * 除外ファイル定義リストに対して、指定ファイルが除外対象かどうかを判定する。
     */
    public static boolean isFileExcluded(File file, List<String> excludeFilePatterns) {
        if (excludeFilePatterns == null || excludeFilePatterns.isEmpty() || file == null) {
            return false;
        }
        String fileName = file.getName();
        String fileKey = normalizePathKey(file.getAbsolutePath());

        for (String rawPattern : excludeFilePatterns) {
            if (rawPattern == null || rawPattern.trim().isEmpty()) {
                continue;
            }
            String trimmed = rawPattern.trim();
            boolean hasSeparator = trimmed.indexOf('\\') >= 0 || trimmed.indexOf('/') >= 0 || trimmed.indexOf(':') >= 0;
            boolean hasWildcard = trimmed.indexOf('*') >= 0 || trimmed.indexOf('?') >= 0;

            if (!hasSeparator) {
                if (hasWildcard) {
                    if (compileWildcardPattern(trimmed).matcher(fileName).matches()) {
                        return true;
                    }
                } else if (fileName.equalsIgnoreCase(trimmed)) {
                    return true;
                }
            } else {
                String patKey = normalizePathKey(trimmed);
                if (hasWildcard) {
                    if (compileWildcardPattern(patKey).matcher(fileKey).matches()) {
                        return true;
                    }
                } else if (fileKey.equals(patKey) || fileKey.endsWith("/" + patKey)) {
                    return true;
                }
            }
        }
        return false;
    }
}
