using System.Text;
using System.Text.RegularExpressions;
using Markdig.Parsers;
using Markdig.Renderers.Html;
using Markdig.Syntax;
using Markdig.Syntax.Inlines;

namespace DocsToPdf.Core.Markdown;

/// <summary>
/// 引用の 1 行目が <c>[!種類]</c> で始まるものを、囲み（コールアウト）にする。
/// GitHub は 5 種類だけで、題名は付けられない。Obsidian は種類が多く、<c>[!種類]+</c> / <c>[!種類]-</c>（折りたたみ）と、
/// 続けて書いた題名を受け付ける。PDF では折りたたまず、いつも中身を出す。
/// </summary>
internal static partial class Callouts
{
    /// <param name="Color">色の名前（CSS の callout-色 に当たる）。</param>
    /// <param name="Icon">アイコンのファイル名（Assets/icons/書き方/）。</param>
    internal sealed record Kind(string Color, string Icon);

    private static readonly Dictionary<string, Kind> GitHubKinds = new(StringComparer.OrdinalIgnoreCase)
    {
        ["note"] = new("note", "info"),
        ["tip"] = new("tip", "light-bulb"),
        ["important"] = new("important", "report"),
        ["warning"] = new("warning", "alert"),
        ["caution"] = new("caution", "stop"),
    };

    /// <summary>Obsidian の既定の種類と別名。知らない種類は note と同じ見た目にする（Obsidian と同じ）。</summary>
    private static readonly Dictionary<string, Kind> ObsidianKinds = BuildObsidianKinds();

    private static Dictionary<string, Kind> BuildObsidianKinds()
    {
        var kinds = new Dictionary<string, Kind>(StringComparer.OrdinalIgnoreCase);
        void Add(Kind kind, params string[] names)
        {
            foreach (var name in names) kinds[name] = kind;
        }
        Add(new("blue", "pencil"), "note");
        Add(new("cyan", "clipboard-list"), "abstract", "summary", "tldr");
        Add(new("blue", "info"), "info");
        Add(new("blue", "circle-check"), "todo");
        Add(new("cyan", "flame"), "tip", "hint", "important");
        Add(new("green", "check"), "success", "check", "done");
        Add(new("yellow", "circle-help"), "question", "help", "faq");
        Add(new("orange", "triangle-alert"), "warning", "caution", "attention");
        Add(new("red", "x"), "failure", "fail", "missing");
        Add(new("red", "zap"), "danger", "error");
        Add(new("red", "bug"), "bug");
        Add(new("purple", "list"), "example");
        Add(new("gray", "quote"), "quote", "cite");
        return kinds;
    }

    // [!種類] と、Obsidian ならその後ろの + / - と題名
    [GeneratedRegex(@"^\[!(?<kind>[A-Za-z][\w-]*)\](?<fold>[+-]?)(?:[ \t]+|$)")]
    private static partial Regex Marker();

    /// <param name="icons">アイコンの名前 → SVG の中身。</param>
    public static void Apply(MarkdownDocument document, MarkdownDialect dialect, Func<string, string?> icons)
    {
        foreach (var quote in document.Descendants<QuoteBlock>().ToList())
            TryConvert(quote, dialect, icons);
    }

    private static void TryConvert(QuoteBlock quote, MarkdownDialect dialect, Func<string, string?> icons)
    {
        if (quote.Count == 0 || quote[0] is not ParagraphBlock { Inline: { } inline } first) return;

        // 1 行目の先頭に並ぶ文字（[ と !NOTE] のように分かれて読まれる）をつないで、印を探す
        var text = new StringBuilder();
        for (var node = inline.FirstChild; node is LiteralInline literal; node = node.NextSibling)
            text.Append(literal.Content.ToString());
        var match = Marker().Match(text.ToString());
        if (!match.Success) return;

        string name = match.Groups["kind"].Value;
        Kind kind;
        if (dialect == MarkdownDialect.GitHub)
        {
            // GitHub は 5 種類だけで、印の行にほかの文字を書けない
            if (!GitHubKinds.TryGetValue(name, out kind!) || match.Groups["fold"].Length > 0) return;
            if (!RestOfLineIsEmpty(inline, match.Length)) return;
        }
        else
        {
            kind = ObsidianKinds.GetValueOrDefault(name) ?? ObsidianKinds["note"];
        }

        Consume(inline, match.Length);

        // 1 行目の残り（題名）を取り出し、改行を捨てる
        var title = new ContainerInline();
        while (inline.FirstChild is { } node && node is not LineBreakInline)
        {
            node.Remove();
            title.AppendChild(node);
        }
        inline.FirstChild?.Remove();
        if (inline.FirstChild is null) quote.Remove(first);

        if (title.FirstChild is null || IsBlank(title))
        {
            title = new ContainerInline();
            title.AppendChild(new LiteralInline(DefaultTitle(name, dialect)));
        }
        if (icons(kind.Icon) is { } svg)
            title.FirstChild!.InsertBefore(new HtmlInline($"<span class=\"callout-icon\" aria-hidden=\"true\">{svg}</span>"));

        var heading = new ParagraphBlock(new ParagraphBlockParser()) { Inline = title };
        heading.GetAttributes().AddClass("callout-title");
        quote.Insert(0, heading);

        var attributes = quote.GetAttributes();
        attributes.AddClass("callout");
        attributes.AddClass($"callout-{kind.Color}");
        attributes.AddProperty("data-callout", name.ToLowerInvariant());
    }

    private static string DefaultTitle(string name, MarkdownDialect dialect) =>
        dialect == MarkdownDialect.GitHub
            ? char.ToUpperInvariant(name[0]) + name[1..].ToLowerInvariant()
            : char.ToUpperInvariant(name[0]) + name[1..];

    /// <summary>先頭から length 文字ぶんの文字を、並んだ LiteralInline から取り除く。</summary>
    private static void Consume(ContainerInline inline, int length)
    {
        while (length > 0 && inline.FirstChild is LiteralInline literal)
        {
            int available = literal.Content.Length;
            if (available <= length)
            {
                literal.Remove();
                length -= available;
            }
            else
            {
                var content = literal.Content;
                content.Start += length;
                literal.Content = content;
                length = 0;
            }
        }
        // 題名の前の空白
        if (inline.FirstChild is LiteralInline rest)
        {
            var content = rest.Content;
            content.TrimStart();
            rest.Content = content;
            if (content.Length == 0) rest.Remove();
        }
    }

    private static bool RestOfLineIsEmpty(ContainerInline inline, int markerLength)
    {
        int skipped = 0;
        for (var node = inline.FirstChild; node is not null and not LineBreakInline; node = node.NextSibling)
        {
            if (node is not LiteralInline literal) return false;
            string part = literal.Content.ToString();
            int take = Math.Max(0, Math.Min(part.Length, markerLength - skipped));
            if (!string.IsNullOrWhiteSpace(part[take..])) return false;
            skipped += part.Length;
        }
        return true;
    }

    private static bool IsBlank(ContainerInline inline) =>
        inline.All(node => node is LiteralInline literal && literal.Content.IsEmptyOrWhitespace());
}
