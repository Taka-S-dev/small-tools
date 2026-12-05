using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Markdig;
using Markdig.Extensions.AutoIdentifiers;
using Markdig.Extensions.EmphasisExtras;
using Markdig.Extensions.Mathematics;
using Markdig.Renderers;
using Markdig.Syntax;

namespace DocsToPdf.Core.Markdown;

/// <summary>
/// Markdown を、印刷して PDF にするための HTML にする。
///
/// 書き方は GitHub と Obsidian で分ける。どちらも、表・コールアウト・チェックリスト・脚注・数式・図（Mermaid）・コードの色分けに対応する。
/// Obsidian では、ノートへのリンク、画像の埋め込み、蛍光ペン（==...==）、コメント（%%...%%）、1 回の改行をそのまま改行にする扱いも加える。
///
/// Markdown に書かれた HTML の script は動かさない（Content-Security-Policy で、このアプリが入れた script だけを許す）。
/// 読み込めるのは、このアプリの部品と、Markdown の近くの画像（LocalUrls）と data: だけ。
/// インターネット上の画像、file: の URL、ほかのコンピューターの共有フォルダは読まない。
/// </summary>
internal static partial class MarkdownHtml
{
    /// <param name="Headings">見出しの文字（しおりの名前を確かめるのに使う）。</param>
    public sealed record Result(string Html, string Title, IReadOnlyList<string> Headings);

    /// <param name="page">ページ設定。null なら標準（A4 縦）。</param>
    public static Result Build(string markdown, string sourcePath, MarkdownDialect dialect, MarkdownAssets assets, LocalUrls urls,
        MarkdownPage? page = null)
    {
        if (dialect == MarkdownDialect.Obsidian) markdown = StripComments(markdown);

        var pipeline = Pipeline(dialect);
        var document = Markdig.Markdown.Parse(markdown, pipeline);
        Callouts.Apply(document, dialect, name => assets.Icon(dialect, name));
        if (dialect == MarkdownDialect.Obsidian) PluginBlocks.Apply(document);
        if (dialect == MarkdownDialect.Obsidian)
            new VaultFiles(Path.GetFullPath(sourcePath), MarkdownDialects.VaultRootOf(sourcePath)).Resolve(document, urls);

        var body = new StringWriter();
        var renderer = new HtmlRenderer(body);
        pipeline.Setup(renderer);
        renderer.Render(document);

        bool math = document.Descendants<MathInline>().Any() || document.Descendants<MathBlock>().Any();
        bool diagrams = document.Descendants<FencedCodeBlock>().Any(IsMermaid);
        bool code = document.Descendants<FencedCodeBlock>().Any(b => !IsMermaid(b) && !string.IsNullOrEmpty(b.Info));
        string title = Path.GetFileNameWithoutExtension(sourcePath);
        var headings = document.Descendants<HeadingBlock>().Select(h => PlainText(h.Inline)).Where(t => t.Length > 0).ToList();
        return new Result(Page(body.ToString(), title, sourcePath, dialect, urls, page ?? MarkdownPage.Default, math, diagrams, code), title, headings);
    }

    private static string PlainText(Markdig.Syntax.Inlines.ContainerInline? inline)
    {
        if (inline is null) return "";
        var text = new StringBuilder();
        foreach (var node in inline.Descendants())
        {
            if (node is Markdig.Syntax.Inlines.LiteralInline literal) text.Append(literal.Content.ToString());
            else if (node is Markdig.Syntax.Inlines.CodeInline code) text.Append(code.Content);
        }
        return text.ToString().Trim();
    }

    /// <summary>
    /// 見出しから作ったしおりの名前が、見出しの文字を 2 回つないだものになっていたら直す。
    /// 見出しがページの終わりに残らないよう次のページへ送られたとき、Chromium がしおりの名前を 2 回つなげることがある。
    /// 見出しの文字とちょうど一致するときだけ直す（もともと同じ語を繰り返す見出しは、見出しの一覧にそのまま載っているので直さない）。
    /// </summary>
    public static IReadOnlyList<OutlineNode> FixOutline(IReadOnlyList<OutlineNode> outline, IReadOnlyList<string> headings)
    {
        var known = new HashSet<string>(headings, StringComparer.Ordinal);
        OutlineNode Fix(OutlineNode node)
        {
            string title = node.Title;
            if (!known.Contains(title) && title.Length % 2 == 0)
            {
                string half = title[..(title.Length / 2)];
                if (half == title[(title.Length / 2)..] && known.Contains(half)) title = half;
            }
            return node with { Title = title, Children = node.Children.Select(Fix).ToList() };
        }
        return outline.Select(Fix).ToList();
    }

    private static bool IsMermaid(FencedCodeBlock block) => string.Equals(block.Info, "mermaid", StringComparison.OrdinalIgnoreCase);

    private static MarkdownPipeline Pipeline(MarkdownDialect dialect)
    {
        var builder = new MarkdownPipelineBuilder()
            .UseYamlFrontMatter() // 先頭の --- で囲んだ設定（Obsidian のプロパティなど）は本文に出さない
            .UsePipeTables()
            .UseTaskLists()
            .UseFootnotes()
            .UseAutoLinks()
            .UseAutoIdentifiers(AutoIdentifierOptions.GitHub) // 見出しへのリンク（#見出し）が PDF の中で飛べるように
            .UseMathematics()
            .UseDiagrams();
        if (dialect == MarkdownDialect.Obsidian)
        {
            builder.UseEmphasisExtras(EmphasisExtraOptions.Strikethrough | EmphasisExtraOptions.Marked)
                .UseSoftlineBreakAsHardlineBreak() // Obsidian は 1 回の改行をそのまま改行として出す
                .Use<WikiLinkExtension>();
        }
        else
        {
            builder.UseEmphasisExtras(EmphasisExtraOptions.Strikethrough)
                .UseEmojiAndSmiley(enableSmileys: false); // :tada: のような絵文字の書き方
        }
        return builder.Build();
    }

    private static string Page(string body, string title, string sourcePath, MarkdownDialect dialect, LocalUrls urls, MarkdownPage page,
        bool math, bool diagrams, bool code)
    {
        string nonce = Convert.ToBase64String(RandomNumberGenerator.GetBytes(18));
        // Markdown のフォルダは、いつも画像を読める範囲（LocalUrls.FilesRoot）の中にある
        string baseUri = urls.File(Path.GetDirectoryName(Path.GetFullPath(sourcePath))!, folder: true)!;
        string Attr(string value) => WebUtility.HtmlEncode(value);
        string Asset(string path) => urls.Page(MarkdownAssets.FolderName + "/" + path);

        var html = new StringBuilder();
        html.Append("<!DOCTYPE html><html lang=\"ja\"><head><meta charset=\"utf-8\">");
        html.Append("<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; ")
            .Append("script-src 'nonce-").Append(nonce).Append("'; style-src 'unsafe-inline' ").Append(urls.PageOrigin)
            .Append("; img-src ").Append(urls.FilesOrigin).Append(' ').Append(urls.PageOrigin).Append(" data:; font-src ").Append(urls.PageOrigin)
            .Append(" data:\">");
        // 本文の画像やリンクの相対パスは、Markdown のファイルのフォルダから
        html.Append("<base href=\"").Append(Attr(baseUri)).Append("\">");
        html.Append("<title>").Append(WebUtility.HtmlEncode(title)).Append("</title>");
        if (math) html.Append("<link rel=\"stylesheet\" href=\"").Append(Attr(Asset("vendor/katex/katex.min.css"))).Append("\">");
        if (code) html.Append("<link rel=\"stylesheet\" href=\"").Append(Attr(Asset("vendor/highlight/github.min.css"))).Append("\">");
        html.Append("<link rel=\"stylesheet\" href=\"").Append(Attr(Asset("markdown.css"))).Append("\">");
        // 用紙・向き・余白（markdown.css の標準より後に書いて、こちらを使わせる）
        html.Append("<style>").Append(page.Css()).Append("</style>");
        html.Append("</head><body class=\"").Append(dialect == MarkdownDialect.Obsidian ? "obsidian" : "github").Append("\">");
        html.Append(body);
        void Script(string path) =>
            html.Append("<script nonce=\"").Append(nonce).Append("\" src=\"").Append(Attr(Asset(path))).Append("\"></script>");
        if (code) Script("vendor/highlight/highlight.min.js");
        if (math) Script("vendor/katex/katex.min.js");
        if (diagrams) Script("vendor/mermaid/mermaid.min.js");
        Script("render.js");
        html.Append("</body></html>");
        return html.ToString();
    }

    /// <summary>
    /// Obsidian のコメント（%%...%%、行をまたいでもよい）を取り除く。コードの囲み（``` や ~~~）の中はそのまま残す。
    /// </summary>
    internal static string StripComments(string markdown)
    {
        var result = new StringBuilder(markdown.Length);
        string? fence = null;
        bool inComment = false;
        foreach (var line in markdown.Split('\n'))
        {
            if (!inComment && Fence().Match(line) is { Success: true } m)
            {
                string mark = m.Groups["mark"].Value;
                if (fence is null) fence = mark;
                else if (mark[0] == fence[0] && mark.Length >= fence.Length && line.Trim().Length == mark.Length) fence = null;
                result.Append(line).Append('\n');
                continue;
            }
            if (fence is not null)
            {
                result.Append(line).Append('\n');
                continue;
            }

            var kept = new StringBuilder();
            bool startedInComment = inComment;
            int i = 0;
            while (i < line.Length)
            {
                int at = line.IndexOf("%%", i, StringComparison.Ordinal);
                if (at < 0)
                {
                    if (!inComment) kept.Append(line, i, line.Length - i);
                    break;
                }
                if (!inComment) kept.Append(line, i, at - i);
                inComment = !inComment;
                i = at + 2;
            }
            // コメントだけの行は、空行を残さずに消す
            if (kept.Length > 0 || (!line.Contains("%%") && !startedInComment)) result.Append(kept).Append('\n');
        }
        if (result.Length > 0 && !markdown.EndsWith('\n')) result.Length--;
        return result.ToString();
    }

    [GeneratedRegex(@"^ {0,3}(?<mark>`{3,}|~{3,})")]
    private static partial Regex Fence();
}
