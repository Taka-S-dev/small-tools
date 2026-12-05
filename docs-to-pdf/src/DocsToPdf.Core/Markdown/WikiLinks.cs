using System.Net;
using Markdig;
using Markdig.Helpers;
using Markdig.Parsers;
using Markdig.Parsers.Inlines;
using Markdig.Renderers;
using Markdig.Renderers.Html;
using Markdig.Syntax;
using Markdig.Syntax.Inlines;

namespace DocsToPdf.Core.Markdown;

/// <summary>Obsidian のノートへのリンク <c>[[ノート#見出し|表示名]]</c>。PDF の中では飛べないので、表示名を文字で出す。</summary>
internal sealed class WikiLinkInline(string target, string? alias, bool embed) : LeafInline
{
    public string Target { get; } = target;
    public string? Alias { get; } = alias;
    /// <summary><c>![[...]]</c>（埋め込み）。画像なら画像を出す。</summary>
    public bool Embed { get; } = embed;
    /// <summary>埋め込みの画像のアドレス（読める範囲の中で見つかったとき。LocalUrls）。</summary>
    public string? ImageUrl { get; set; }

    /// <summary>表示する文字。表示名がなければ、ノート名と見出しを「 › 」でつなぐ。</summary>
    public string Text => Alias is { Length: > 0 } a ? a : Target.Replace("#^", " › ").Replace("#", " › ");
}

internal sealed class WikiLinkParser : InlineParser
{
    public WikiLinkParser() => OpeningCharacters = ['[', '!'];

    public override bool Match(InlineProcessor processor, ref StringSlice slice)
    {
        bool embed = slice.CurrentChar == '!';
        int start = slice.Start + (embed ? 1 : 0);
        string text = slice.Text;
        if (start + 1 >= slice.End || text[start] != '[' || text[start + 1] != '[') return false;

        int close = text.IndexOf("]]", start + 2, StringComparison.Ordinal);
        // StringSlice.End は最後の文字の位置（含む）
        if (close < 0 || close + 1 > slice.End) return false;
        string inner = text[(start + 2)..close];
        if (inner.Length == 0 || inner.Contains('\n') || inner.Contains('[')) return false;

        int bar = inner.IndexOf('|');
        string target = (bar < 0 ? inner : inner[..bar]).Trim();
        string? alias = bar < 0 ? null : inner[(bar + 1)..].Trim();
        if (target.Length == 0) return false;

        processor.Inline = new WikiLinkInline(target, alias, embed);
        slice.Start = close + 2;
        return true;
    }
}

internal sealed class WikiLinkRenderer : HtmlObjectRenderer<WikiLinkInline>
{
    protected override void Write(HtmlRenderer renderer, WikiLinkInline link)
    {
        if (link.ImageUrl is { } image)
        {
            renderer.Write("<img class=\"internal-embed\" src=\"").Write(WebUtility.HtmlEncode(image)).Write("\" alt=\"")
                .Write(WebUtility.HtmlEncode(Path.GetFileName(link.Target))).Write('"');
            // ![[図.png|300]] / ![[図.png|300x200]] は幅（と高さ）の指定
            if (link.Alias is { Length: > 0 } size && Size(size) is var (width, height))
            {
                renderer.Write(" width=\"").Write(width.ToString()).Write('"');
                if (height is int h) renderer.Write(" height=\"").Write(h.ToString()).Write('"');
            }
            renderer.Write(" />");
            return;
        }
        if (PluginBlocks.IsBaseEmbed(link))
        {
            renderer.Write(PluginBlocks.Note("Bases", block: false));
            return;
        }
        renderer.Write(link.Embed ? "<span class=\"internal-embed\">" : "<span class=\"internal-link\">")
            .WriteEscape(link.Embed && link.Alias is not { Length: > 0 } ? link.Target : link.Text)
            .Write("</span>");
    }

    private static (int Width, int? Height)? Size(string text)
    {
        var parts = text.Split('x');
        if (parts.Length is 1 or 2 && int.TryParse(parts[0], out int width) && width > 0)
            return parts.Length == 1 ? (width, null) : int.TryParse(parts[1], out int height) && height > 0 ? (width, height) : (width, null);
        return null;
    }
}

internal sealed class WikiLinkExtension : IMarkdownExtension
{
    public void Setup(MarkdownPipelineBuilder pipeline)
    {
        if (!pipeline.InlineParsers.Contains<WikiLinkParser>())
            pipeline.InlineParsers.InsertBefore<LinkInlineParser>(new WikiLinkParser());
    }

    public void Setup(MarkdownPipeline pipeline, IMarkdownRenderer renderer)
    {
        if (renderer is HtmlRenderer html && !html.ObjectRenderers.Contains<WikiLinkRenderer>())
            html.ObjectRenderers.Insert(0, new WikiLinkRenderer());
    }
}

/// <summary>
/// Obsidian のファイルの探し方。ノートと同じフォルダ、保管庫の一番上からのパス、保管庫の中のどこかにある同じ名前のファイル、の順に探す。
/// 保管庫の中を探すのは、Obsidian が既定で「できるだけ短いパス（ファイル名だけ）」でリンクを書くため。
/// </summary>
internal sealed class VaultFiles(string notePath, string? vaultRoot)
{
    private const int SearchLimit = 50_000;
    private Dictionary<string, string>? _byName;

    private static readonly HashSet<string> ImageExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".svg", ".webp", ".avif",
    };

    public static bool IsImage(string target) => ImageExtensions.Contains(Path.GetExtension(target));

    public string? Find(string target)
    {
        target = Uri.UnescapeDataString(target.Split('#')[0]).Replace('/', Path.DirectorySeparatorChar);
        if (target.Length == 0 || Path.IsPathRooted(target)) return null;
        string noteDir = Path.GetDirectoryName(notePath)!;
        foreach (var candidate in new[] { Path.Combine(noteDir, target), vaultRoot is null ? null : Path.Combine(vaultRoot, target) })
        {
            if (candidate is null) continue;
            string full = Path.GetFullPath(candidate);
            // 保管庫（または、ノートのフォルダ）の外は見ない
            if (!IsInside(full, vaultRoot ?? noteDir)) continue;
            if (File.Exists(full)) return full;
        }
        if (vaultRoot is null) return null;
        return ByName().GetValueOrDefault(Path.GetFileName(target));
    }

    private static bool IsInside(string path, string root) =>
        path.StartsWith(Path.TrimEndingDirectorySeparator(root) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);

    private Dictionary<string, string> ByName()
    {
        if (_byName is not null) return _byName;
        _byName = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            var options = new EnumerationOptions { RecurseSubdirectories = true, IgnoreInaccessible = true, AttributesToSkip = FileAttributes.Hidden | FileAttributes.System };
            int seen = 0;
            foreach (var file in Directory.EnumerateFiles(vaultRoot!, "*", options))
            {
                if (++seen > SearchLimit) break;
                // .obsidian などの隠しフォルダの中は見ない
                if (file.Contains(Path.DirectorySeparatorChar + ".", StringComparison.Ordinal)) continue;
                _byName.TryAdd(Path.GetFileName(file), file);
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // 探せないところは探さない
        }
        return _byName;
    }

    /// <summary>
    /// 埋め込みの画像のファイルを決め、ふつうの画像（<c>![](図.png)</c>）でノートのフォルダからの相対パスで見つからないものも、保管庫から探す。
    /// </summary>
    public void Resolve(MarkdownDocument document, LocalUrls urls)
    {
        foreach (var link in document.Descendants<WikiLinkInline>())
            if (link.Embed && IsImage(link.Target) && Find(link.Target) is { } found) link.ImageUrl = urls.File(found);

        string noteDir = Path.GetDirectoryName(notePath)!;
        foreach (var image in document.Descendants<LinkInline>().Where(l => l.IsImage && l.Url is { Length: > 0 }))
        {
            string url = image.Url!;
            if (url.Contains("://", StringComparison.Ordinal) || url.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) continue;
            string decoded = Uri.UnescapeDataString(url);
            if (Path.IsPathRooted(decoded) || File.Exists(Path.Combine(noteDir, decoded))) continue;
            if (Find(decoded) is { } found && urls.File(found) is { } mapped) image.Url = mapped;
        }
    }
}
