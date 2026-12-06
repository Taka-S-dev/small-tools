using System.Collections.Concurrent;
using System.Reflection;
using System.Text.RegularExpressions;

namespace DocsToPdf.Core.Markdown;

/// <summary>
/// Markdown を描くための見た目と部品（CSS、コードの色分け・数式・図の script、アイコン）。
/// exe に埋め込んであり、ページのフォルダへ書き出して使う（描く部品は、そのフォルダに割り当てたアドレスから読む。LocalUrls）。
/// </summary>
internal sealed partial class MarkdownAssets
{
    private const string Prefix = "md-assets/";
    /// <summary>ページのフォルダの中の、書き出す先のフォルダの名前。</summary>
    public const string FolderName = "md-assets";
    private static readonly ConcurrentDictionary<string, MarkdownAssets> Extracted = new(StringComparer.OrdinalIgnoreCase);
    private readonly ConcurrentDictionary<string, string?> _icons = new();

    private MarkdownAssets(string folder) => Folder = folder;

    public string Folder { get; }

    /// <summary>ページのフォルダの下の md-assets に書き出す（同じフォルダには 1 回だけ）。</summary>
    public static MarkdownAssets ExtractTo(string workDir) => Extracted.GetOrAdd(Path.GetFullPath(workDir), dir =>
    {
        string folder = Path.Combine(dir, FolderName);
        var assembly = typeof(MarkdownAssets).Assembly;
        foreach (string name in assembly.GetManifestResourceNames().Where(n => n.StartsWith(Prefix, StringComparison.Ordinal)))
        {
            string target = Path.Combine(folder, name[Prefix.Length..].Replace('\\', '/').Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            using var source = assembly.GetManifestResourceStream(name)!;
            using var file = File.Create(target);
            source.CopyTo(file);
        }
        return new MarkdownAssets(folder);
    });

    /// <summary>コールアウトのアイコンの SVG（HTML に直接埋め込む）。見つからなければ null。</summary>
    public string? Icon(MarkdownDialect dialect, string name) => _icons.GetOrAdd($"{dialect}/{name}", _ =>
    {
        string path = Path.Combine(Folder, "icons", dialect == MarkdownDialect.Obsidian ? "obsidian" : "github", name + ".svg");
        if (!File.Exists(path)) return null;
        // 先頭のライセンスの注記（<!-- -->）は、埋め込む先では要らない（ライセンスの本文は同じフォルダの LICENSE.txt）
        string svg = Comment().Replace(File.ReadAllText(path), "").Trim();
        return svg.Replace("<svg", "<svg focusable=\"false\"");
    });

    [GeneratedRegex(@"<!--.*?-->", RegexOptions.Singleline)]
    private static partial Regex Comment();
}
