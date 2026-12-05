using System.Net;
using Markdig.Helpers;
using Markdig.Parsers;
using Markdig.Syntax;

namespace DocsToPdf.Core.Markdown;

/// <summary>
/// Obsidian のプラグインが開いたときに作る一覧（Dataview・Tasks・Bases・検索の埋め込み）を、注記に置き換える。
/// 結果は Obsidian の中で保管庫中のノートを読んで作るもので、ファイルには問い合わせの文しかない。
/// 問い合わせの文をそのまま出すと読む人には意味が分からず、黙って消すと何があったかも分からなくなるので、何の一覧があったかだけを残す。
/// </summary>
internal static class PluginBlocks
{
    /// <summary>コードの囲みの言語 → 一覧の名前。</summary>
    private static readonly Dictionary<string, string> Fenced = new(StringComparer.OrdinalIgnoreCase)
    {
        ["dataview"] = "Dataview",
        ["dataviewjs"] = "Dataview",
        ["tasks"] = "Tasks",
        ["base"] = "Bases",
        ["query"] = "検索",
    };

    public static void Apply(MarkdownDocument document)
    {
        foreach (var block in document.Descendants<FencedCodeBlock>().ToList())
        {
            string language = block.Info?.Trim() ?? "";
            if (!Fenced.TryGetValue(language, out var name) || block.Parent is not { } parent) continue;
            var note = new HtmlBlock(new HtmlBlockParser());
            note.Lines = new StringLineGroup(1);
            note.Lines.Add(new StringSlice(Note(name, block: true)));
            parent.Insert(parent.IndexOf(block), note);
            parent.Remove(block);
        }
    }

    /// <summary><c>![[〇〇.base]]</c>（Bases の埋め込み）か。</summary>
    public static bool IsBaseEmbed(WikiLinkInline link) =>
        link.Embed && link.Target.Split('#')[0].EndsWith(".base", StringComparison.OrdinalIgnoreCase);

    public static string Note(string name, bool block) =>
        $"<{(block ? "div" : "span")} class=\"plugin-placeholder\">{WebUtility.HtmlEncode(name)} の一覧（Obsidian の中でしか作れないため、ここには出していません）</{(block ? "div" : "span")}>";
}
