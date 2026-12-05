using System.Globalization;

namespace DocsToPdf.Core.Markdown;

internal enum MarkdownPaper { A4, A3, B5, Letter }

internal enum MarkdownMargin { Narrow, Normal, Wide }

/// <summary>
/// Markdown を PDF にするときのページ設定。用紙と余白は CSS の @page として HTML に書き、倍率は印刷の倍率（Page.printToPDF の scale）にする
/// （倍率は文字だけでなく、画像・表・図もまとめて縮める）。Word・Excel・PowerPoint は元のファイルのページ設定のまま。
/// </summary>
/// <param name="Scale">倍率（%）。</param>
internal sealed record MarkdownPage(MarkdownPaper Paper, bool Landscape, MarkdownMargin Margin, int Scale)
{
    public static readonly MarkdownPage Default = new(MarkdownPaper.A4, false, MarkdownMargin.Normal, 100);

    /// <summary>選べる倍率（%）。</summary>
    public static readonly IReadOnlyList<int> Scales = [80, 90, 100, 110, 125];

    public bool IsDefault => this == Default;

    /// <summary>用紙の大きさ（mm、縦向き）。B5 は日本で使う JIS B5。</summary>
    public (double Width, double Height) PaperSize => Paper switch
    {
        MarkdownPaper.A3 => (297, 420),
        MarkdownPaper.B5 => (182, 257),
        MarkdownPaper.Letter => (215.9, 279.4),
        _ => (210, 297),
    };

    /// <summary>余白（mm）。上下と左右。標準は、これまでの見た目と同じ。</summary>
    public (double Vertical, double Horizontal) Margins => Margin switch
    {
        MarkdownMargin.Narrow => (10, 10),
        MarkdownMargin.Wide => (25, 25),
        _ => (18, 16),
    };

    /// <summary>HTML に書く @page の指定。</summary>
    public string Css()
    {
        var (width, height) = PaperSize;
        if (Landscape) (width, height) = (height, width);
        var (vertical, horizontal) = Margins;
        string Mm(double value) => value.ToString("0.##", CultureInfo.InvariantCulture) + "mm";
        return $"@page {{ size: {Mm(width)} {Mm(height)}; margin: {Mm(vertical)} {Mm(horizontal)}; }}";
    }

    /// <summary>印刷の倍率（0.8 など）。</summary>
    public double PrintScale => Math.Clamp(Scale, 10, 200) / 100.0;

    public static string Label(MarkdownPaper paper) => paper == MarkdownPaper.Letter ? "レター" : paper.ToString();

    public static string Label(MarkdownMargin margin) => margin switch
    {
        MarkdownMargin.Narrow => "狭い（10mm）",
        MarkdownMargin.Wide => "広い（25mm）",
        _ => "標準（上下 18mm・左右 16mm）",
    };

    /// <summary>「A4 横・余白 狭い・90%」の形の短い説明（プレビューのボタンに出す）。</summary>
    public string Describe()
    {
        var parts = new List<string> { $"{Label(Paper)} {(Landscape ? "横" : "縦")}" };
        if (Margin != MarkdownMargin.Normal) parts.Add(Margin == MarkdownMargin.Narrow ? "余白 狭い" : "余白 広い");
        if (Scale != 100) parts.Add($"{Scale}%");
        return string.Join("・", parts);
    }

    // ── 文字での受け渡し（一覧の保存とコマンドライン） ──

    public static bool TryParsePaper(string? text, out MarkdownPaper paper) =>
        Enum.TryParse(text?.Trim(), ignoreCase: true, out paper) && Enum.IsDefined(paper);

    public static bool TryParseMargin(string? text, out MarkdownMargin margin) =>
        Enum.TryParse(text?.Trim(), ignoreCase: true, out margin) && Enum.IsDefined(margin);

    public static string Name(MarkdownPaper paper) => paper.ToString().ToLowerInvariant();

    public static string Name(MarkdownMargin margin) => margin.ToString().ToLowerInvariant();
}
