namespace DocsToPdf.Core.Markdown;

/// <summary>
/// 描くページから見える場所。ページと部品（それだけを置いたフォルダ）と、Markdown のファイルがあるドライブ（画像など）を、
/// WebView2 の中だけで通じる https のアドレスに割り当てて見せる（SetVirtualHostNameToFolderMapping）。
///
/// file: の URL は使わない。ページの Content-Security-Policy でこの 2 つのアドレスだけを許すので、
/// Markdown に <c>file://別のコンピューター/</c> や <c>\\別のコンピューター\</c> の画像が書かれていても読みに行かない
/// （共有フォルダへ探しに行くだけで、そのコンピューターへ Windows のサインイン情報が送られるため）。
///
/// 画像を読める範囲は、人から受け取った Markdown が手元のほかの画像を PDF に入れてしまわないよう、Markdown の置き場所の近くに限る。
/// Obsidian の保管庫の中なら保管庫全体、Git のリポジトリの中ならリポジトリ全体（README の ../images/ のような参照のため）、
/// どちらでもなければ Markdown のフォルダとその下。
/// </summary>
/// <param name="PageFolder">描く HTML と部品だけを置くフォルダ（ページからはこの中が見える）。</param>
/// <param name="FilesRoot">画像を読める範囲の一番上のフォルダ。</param>
internal sealed record LocalUrls(string PageFolder, string FilesRoot)
{
    /// <summary>RFC 2606 で例のために取ってある名前（外で本物のサイトに当たらない）。</summary>
    public const string PageHost = "page.example";
    public const string FilesHost = "files.example";

    public static LocalUrls For(string pageFolder, string markdownPath) =>
        new(Path.GetFullPath(pageFolder), FilesRootOf(markdownPath));

    /// <summary>
    /// 画像を読める範囲の一番上のフォルダ。保管庫やリポジトリへ広げるのは、次のどれにも当たらないときだけ。
    /// インターネットから来たファイル（Windows が付ける印がある）、広げた先がドライブの一番上、利用者のフォルダかその上
    /// （利用者のフォルダ全体をリポジトリにしている環境で、ダウンロードした Markdown から手元の画像を読ませない）。
    /// </summary>
    /// <param name="profile">利用者のフォルダ（テストで差し替える）。null なら実際の利用者のフォルダ。</param>
    internal static string FilesRootOf(string markdownPath, string? profile = null)
    {
        string noteDir = Path.GetDirectoryName(Path.GetFullPath(markdownPath))!;
        if (FromInternet(markdownPath)) return noteDir;
        string? wider = MarkdownDialects.VaultRootOf(markdownPath) ?? RepositoryRootOf(noteDir);
        return wider is not null && !TooWide(wider, profile ?? Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)) ? wider : noteDir;
    }

    private static string? RepositoryRootOf(string noteDir)
    {
        try
        {
            for (var dir = new DirectoryInfo(noteDir); dir is not null; dir = dir.Parent)
                if (Directory.Exists(Path.Combine(dir.FullName, ".git")) || System.IO.File.Exists(Path.Combine(dir.FullName, ".git")))
                    return dir.FullName;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // 上のフォルダを見られないなら、リポジトリの外として扱う
        }
        return null;
    }

    /// <summary>ドライブの一番上か、利用者のフォルダか、その上のフォルダか。</summary>
    private static bool TooWide(string folder, string profile)
    {
        string dir = Path.TrimEndingDirectorySeparator(Path.GetFullPath(folder));
        if (string.Equals(dir + Path.DirectorySeparatorChar, Path.GetPathRoot(dir), StringComparison.OrdinalIgnoreCase)
            || string.Equals(dir, Path.GetPathRoot(dir), StringComparison.OrdinalIgnoreCase))
            return true;
        if (profile.Length == 0) return false;
        string home = Path.TrimEndingDirectorySeparator(Path.GetFullPath(profile));
        return string.Equals(dir, home, StringComparison.OrdinalIgnoreCase)
            || home.StartsWith(dir + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>インターネットから来たファイルか（Windows が付ける Zone.Identifier の印で、インターネットか信頼されていない場所）。</summary>
    internal static bool FromInternet(string path)
    {
        try
        {
            foreach (string line in System.IO.File.ReadLines(path + ":Zone.Identifier"))
                if (line.StartsWith("ZoneId=", StringComparison.OrdinalIgnoreCase) && int.TryParse(line[7..].Trim(), out int zone))
                    return zone >= 3;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException or ArgumentException)
        {
            // 印がない（または読めない）ファイル
        }
        return false;
    }

    public string PageOrigin => $"https://{PageHost}";
    public string FilesOrigin => $"https://{FilesHost}";

    /// <summary>ページのフォルダの中のファイルのアドレス（そのフォルダからの相対パスで指す）。</summary>
    public string Page(string relative) => $"{PageOrigin}/{Escape(relative.Replace('\\', '/'))}";

    /// <summary>Markdown と同じドライブの中のファイル・フォルダのアドレス。外なら null（読ませない）。</summary>
    public string? File(string fullPath, bool folder = false)
    {
        string full = Path.GetFullPath(fullPath);
        string root = Path.TrimEndingDirectorySeparator(FilesRoot) + Path.DirectorySeparatorChar;
        if (!full.StartsWith(root, StringComparison.OrdinalIgnoreCase) && !string.Equals(full + Path.DirectorySeparatorChar, root, StringComparison.OrdinalIgnoreCase))
            return null;
        string relative = full.Length > root.Length ? full[root.Length..].Replace('\\', '/') : "";
        string url = $"{FilesOrigin}/{Escape(relative)}";
        return folder && !url.EndsWith('/') ? url + "/" : url;
    }

    private static readonly Dictionary<string, string> ImageTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        [".png"] = "image/png",
        [".jpg"] = "image/jpeg",
        [".jpeg"] = "image/jpeg",
        [".gif"] = "image/gif",
        [".bmp"] = "image/bmp",
        [".webp"] = "image/webp",
        [".avif"] = "image/avif",
        [".svg"] = "image/svg+xml",
        [".ico"] = "image/x-icon",
    };

    /// <summary>
    /// 画像のアドレス（https://files.example/...）が指すファイルと、その種類。読ませてよくなければ null。
    /// 読ませるのは、読める範囲の中の画像のファイルだけ。途中のフォルダやファイルがリンク（シンボリックリンク・ジャンクション）なら読ませない
    /// （リポジトリや zip にはリンクを入れられるので、範囲の中から外のファイルを指せてしまう）。
    /// OneDrive の「必要なときにダウンロード」のファイルはリンクではないので読める。
    /// </summary>
    public (string Path, string ContentType)? ResolveImage(Uri uri)
    {
        if (uri.Scheme != Uri.UriSchemeHttps || !string.Equals(uri.Host, FilesHost, StringComparison.OrdinalIgnoreCase)) return null;
        string relative = Uri.UnescapeDataString(uri.AbsolutePath).TrimStart('/').Replace('/', Path.DirectorySeparatorChar);
        if (relative.Length == 0 || relative.Contains('\0')) return null;
        string root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(FilesRoot));
        string full;
        try
        {
            full = Path.GetFullPath(Path.Combine(root, relative));
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return null;
        }
        if (!full.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return null;
        if (!ImageTypes.TryGetValue(Path.GetExtension(full), out var type)) return null;
        try
        {
            if (!System.IO.File.Exists(full)) return null;
            for (string? path = full; path is not null && path.Length > root.Length; path = Path.GetDirectoryName(path))
            {
                FileSystemInfo info = path == full ? new FileInfo(path) : new DirectoryInfo(path);
                if (info.LinkTarget is not null) return null;
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return null;
        }
        return (full, type);
    }

    private static string Escape(string path) => string.Join('/', path.Split('/').Select(Uri.EscapeDataString));
}
