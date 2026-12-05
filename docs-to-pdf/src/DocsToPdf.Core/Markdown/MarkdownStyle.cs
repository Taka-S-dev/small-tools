namespace DocsToPdf.Core.Markdown;

/// <summary>Markdown をどの書き方として読むか。利用者が選ぶ値。</summary>
internal enum MarkdownStyle
{
    /// <summary>Obsidian の保管庫の中のファイルなら Obsidian、そうでなければ GitHub。</summary>
    Auto,
    GitHub,
    Obsidian,
}

/// <summary>実際に使う書き方（Auto を決めたあと）。</summary>
internal enum MarkdownDialect { GitHub, Obsidian }

internal static class MarkdownDialects
{
    /// <summary>Obsidian が保管庫の一番上に作るフォルダ。</summary>
    private const string VaultMarker = ".obsidian";

    public static MarkdownDialect Resolve(string path, MarkdownStyle style) => style switch
    {
        MarkdownStyle.GitHub => MarkdownDialect.GitHub,
        MarkdownStyle.Obsidian => MarkdownDialect.Obsidian,
        _ => VaultRootOf(path) is null ? MarkdownDialect.GitHub : MarkdownDialect.Obsidian,
    };

    /// <summary>そのファイルを含む Obsidian の保管庫の一番上のフォルダ。保管庫の中でなければ null。</summary>
    public static string? VaultRootOf(string path)
    {
        try
        {
            for (var dir = new DirectoryInfo(Path.GetDirectoryName(Path.GetFullPath(path))!); dir is not null; dir = dir.Parent)
                if (Directory.Exists(Path.Combine(dir.FullName, VaultMarker))) return dir.FullName;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException)
        {
            // 上のフォルダを見られないなら、保管庫の外として扱う
        }
        return null;
    }

    public static string Label(MarkdownDialect dialect) => dialect == MarkdownDialect.Obsidian ? "Obsidian" : "GitHub";

    public static string Label(MarkdownStyle style) => style switch
    {
        MarkdownStyle.GitHub => "GitHub",
        MarkdownStyle.Obsidian => "Obsidian",
        _ => "自動",
    };
}
