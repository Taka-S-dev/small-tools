using System.Text;
using System.Text.RegularExpressions;
using DocsToPdf.Core;
using DocsToPdf.Core.Markdown;
using Microsoft.Web.WebView2.Core;

namespace DocsToPdf.Tests;

public sealed class MarkdownTests : IDisposable
{
    private readonly TestFolder _folder = new();

    public void Dispose() => _folder.Dispose();

    private static void Png(string path, int width, int height)
    {
        using var bitmap = new System.Drawing.Bitmap(width, height);
        using (var g = System.Drawing.Graphics.FromImage(bitmap)) g.Clear(System.Drawing.Color.SteelBlue);
        bitmap.Save(path, System.Drawing.Imaging.ImageFormat.Png);
    }

    /// <summary>PDF に入っている画像の大きさ（ピクセル）。</summary>
    private static HashSet<(int, int)> ImageSizes(string pdf)
    {
        using var doc = PdfSharp.Pdf.IO.PdfReader.Open(pdf, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import);
        var sizes = new HashSet<(int, int)>();
        foreach (PdfSharp.Pdf.PdfPage page in doc.Pages)
        {
            var objects = page.Elements.GetDictionary("/Resources")?.Elements.GetDictionary("/XObject");
            if (objects is null) continue;
            foreach (var item in objects.Elements.Values)
                if ((item as PdfSharp.Pdf.Advanced.PdfReference)?.Value is PdfSharp.Pdf.PdfDictionary d && d.Elements.GetName("/Subtype") == "/Image")
                    sizes.Add((d.Elements.GetInteger("/Width"), d.Elements.GetInteger("/Height")));
        }
        return sizes;
    }

    private string Html(string markdown, MarkdownDialect dialect, string? notePath = null)
    {
        string note = notePath ?? _folder.File("note.md");
        return MarkdownHtml.Build(markdown, note, dialect, MarkdownAssets.ExtractTo(_folder.Path), LocalUrls.For(_folder.Path, note)).Html;
    }

    /// <summary>本文（body の中）だけ。</summary>
    private string Body(string markdown, MarkdownDialect dialect, string? notePath = null)
    {
        string html = Html(markdown, dialect, notePath);
        int start = html.IndexOf('>', html.IndexOf("<body", StringComparison.Ordinal)) + 1;
        return html[start..html.IndexOf("<script", start, StringComparison.Ordinal)];
    }

    [Fact]
    public void Auto_reads_notes_inside_an_Obsidian_vault_the_Obsidian_way()
    {
        string vault = Directory.CreateDirectory(_folder.File("vault")).FullName;
        Directory.CreateDirectory(Path.Combine(vault, ".obsidian"));
        string inside = Path.Combine(Directory.CreateDirectory(Path.Combine(vault, "日記")).FullName, "a.md");
        string outside = _folder.File("b.md");

        Assert.Equal(MarkdownDialect.Obsidian, MarkdownDialects.Resolve(inside, MarkdownStyle.Auto));
        Assert.Equal(MarkdownDialect.GitHub, MarkdownDialects.Resolve(outside, MarkdownStyle.Auto));
        Assert.Equal(MarkdownDialect.GitHub, MarkdownDialects.Resolve(inside, MarkdownStyle.GitHub));
        Assert.Equal(MarkdownDialect.Obsidian, MarkdownDialects.Resolve(outside, MarkdownStyle.Obsidian));
        Assert.Equal(vault, MarkdownDialects.VaultRootOf(inside));
    }

    [Theory]
    [InlineData("NOTE", "note", "Note")]
    [InlineData("tip", "tip", "Tip")]
    [InlineData("Caution", "caution", "Caution")]
    public void GitHub_turns_the_five_alerts_into_callouts(string marker, string color, string title)
    {
        string body = Body($"> [!{marker}]\n> 中身", MarkdownDialect.GitHub);
        Assert.Contains($"class=\"callout callout-{color}\"", body);
        Assert.Matches(new Regex($"<p class=\"callout-title\"><span class=\"callout-icon\"[^>]*><svg[^>]*>.*</svg></span>{title}</p>", RegexOptions.Singleline), body);
        Assert.Contains("<p>中身</p>", body);
        Assert.DoesNotContain("[!", body);
    }

    [Theory]
    [InlineData("> [!INFO]\n> 中身")]        // GitHub にない種類
    [InlineData("> [!NOTE] 題名\n> 中身")]   // GitHub は題名を付けられない
    [InlineData("> [!NOTE]-\n> 中身")]       // GitHub は折りたたみもない
    public void GitHub_leaves_other_markers_as_a_plain_quote(string markdown)
    {
        string body = Body(markdown, MarkdownDialect.GitHub);
        Assert.DoesNotContain("callout", body);
        Assert.Contains("[!", body);
    }

    [Fact]
    public void Obsidian_callouts_take_a_title_and_a_fold_marker()
    {
        string body = Body("> [!faq]- よくある **質問**\n> 答え", MarkdownDialect.Obsidian);
        Assert.Contains("class=\"callout callout-yellow\"", body);
        Assert.Contains("data-callout=\"faq\"", body);
        // アイコンの SVG は複数行
        Assert.Matches(new Regex("<p class=\"callout-title\">.*</span>よくある <strong>質問</strong></p>", RegexOptions.Singleline), body);
        Assert.Contains("<p>答え</p>", body);
    }

    [Theory]
    [InlineData("important", "callout-cyan", "Important")]   // Obsidian では tip の別名
    [InlineData("caution", "callout-orange", "Caution")]     // Obsidian では warning の別名
    [InlineData("custom", "callout-blue", "Custom")]         // 知らない種類は note と同じ見た目
    public void Obsidian_callout_kinds_follow_Obsidian(string kind, string color, string title)
    {
        string body = Body($"> [!{kind}]\n> 中身", MarkdownDialect.Obsidian);
        Assert.Contains($"callout {color}", body);
        Assert.Contains($"</span>{title}</p>", body);
    }

    [Fact]
    public void Obsidian_wiki_links_show_their_text()
    {
        string body = Body("[[ノート]] と [[ノート#見出し]] と [[ノート#見出し|表示名]]", MarkdownDialect.Obsidian);
        Assert.Contains("<span class=\"internal-link\">ノート</span>", body);
        Assert.Contains("<span class=\"internal-link\">ノート › 見出し</span>", body);
        Assert.Contains("<span class=\"internal-link\">表示名</span>", body);
    }

    [Fact]
    public void Obsidian_finds_embedded_images_anywhere_in_the_vault()
    {
        string vault = Directory.CreateDirectory(_folder.File("vault")).FullName;
        Directory.CreateDirectory(Path.Combine(vault, ".obsidian"));
        string image = Path.Combine(Directory.CreateDirectory(Path.Combine(vault, "添付")).FullName, "図 1.png");
        File.WriteAllBytes(image, [0x89, 0x50, 0x4E, 0x47]);
        string note = Path.Combine(Directory.CreateDirectory(Path.Combine(vault, "メモ")).FullName, "a.md");

        string body = Body("![[図 1.png|300]]\n\n![](図%201.png)", MarkdownDialect.Obsidian, note);

        // 保管庫を割り当てたアドレスから読む（file: の URL にはしない）
        const string url = "https://files.example/%E6%B7%BB%E4%BB%98/%E5%9B%B3%201.png";
        Assert.Contains($"<img class=\"internal-embed\" src=\"{url}\" alt=\"図 1.png\" width=\"300\" />", body);
        Assert.Contains($"src=\"{url}\"", body[body.IndexOf("<img src", StringComparison.Ordinal)..]);
    }

    [Fact]
    public void Obsidian_plugin_lists_become_a_note_instead_of_their_query()
    {
        string markdown = "```dataview\nTASK FROM \"日記\"\n```\n\n```tasks\nnot done\n```\n\n![[料理.base#献立]]\n\n```python\nx = 1\n```";
        string body = Body(markdown, MarkdownDialect.Obsidian);
        Assert.Contains("<div class=\"plugin-placeholder\">Dataview の一覧（Obsidian の中でしか作れないため、ここには出していません）</div>", body);
        Assert.Contains("<div class=\"plugin-placeholder\">Tasks の一覧", body);
        Assert.Contains("<span class=\"plugin-placeholder\">Bases の一覧", body);
        Assert.DoesNotContain("TASK FROM", body);
        Assert.DoesNotContain("not done", body);
        Assert.Contains("language-python", body); // ふつうのコードはそのまま

        // GitHub の書き方では、ただのコード
        string github = Body(markdown, MarkdownDialect.GitHub);
        Assert.Contains("TASK FROM", github);
        Assert.DoesNotContain("plugin-placeholder", github);
    }

    [Fact]
    public void Wiki_links_are_plain_text_on_GitHub()
    {
        string body = Body("[[ノート]]", MarkdownDialect.GitHub);
        Assert.DoesNotContain("internal-link", body);
    }

    [Fact]
    public void Obsidian_highlights_and_keeps_single_line_breaks()
    {
        string obsidian = Body("==蛍光ペン==\n次の行", MarkdownDialect.Obsidian);
        Assert.Contains("<mark>蛍光ペン</mark><br />", obsidian);

        string github = Body("==蛍光ペン==\n次の行", MarkdownDialect.GitHub);
        Assert.DoesNotContain("<mark>", github);
        Assert.DoesNotContain("<br", github);
    }

    [Fact]
    public void StripComments_removes_comments_but_not_inside_code()
    {
        string markdown = "前 %%消す%% 後\n%%\n複数行の\nコメント\n%%\n```\n%%残す%%\n```\n最後";
        string stripped = MarkdownHtml.StripComments(markdown);
        Assert.Equal("前  後\n```\n%%残す%%\n```\n最後", stripped);
    }

    [Fact]
    public void Front_matter_is_not_printed()
    {
        string body = Body("---\ntags: [a]\n---\n# 題", MarkdownDialect.Obsidian);
        Assert.DoesNotContain("tags", body);
        Assert.Contains("<h1", body);
    }

    [Fact]
    public void Only_the_app_scripts_may_run_and_only_when_needed()
    {
        string html = Html("<script>alert(1)</script>\n\n# 題", MarkdownDialect.GitHub);
        var csp = Regex.Match(html, "Content-Security-Policy\" content=\"([^\"]*)\"").Groups[1].Value;
        string nonce = Regex.Match(csp, "'nonce-([^']+)'").Groups[1].Value;
        Assert.Contains("default-src 'none'", csp);
        // 読めるのは割り当てたアドレスと data: だけ。file: の URL（ほかのコンピューターの共有フォルダを含む）とインターネットは読まない
        Assert.DoesNotContain("file:", csp);
        Assert.DoesNotContain("http:", csp);
        Assert.Equal(["https://files.example", "https://page.example"],
            Regex.Matches(csp, "https://[a-z.]+").Select(m => m.Value).Distinct().Order());
        Assert.NotEmpty(nonce);
        // Markdown に書かれた script には nonce が付かないので動かない
        Assert.Contains("<script>alert(1)</script>", html);
        Assert.All(Regex.Matches(html, "<script nonce=\"([^\"]*)\"").Select(m => m.Groups[1].Value), n => Assert.Equal(nonce, n));
        // 数式・図・コードがなければ、その部品は読み込まない
        Assert.DoesNotContain("katex", html);
        Assert.DoesNotContain("mermaid.min.js", html);
        Assert.DoesNotContain("highlight.min.js", html);
        Assert.Contains("render.js", html);
    }

    [Fact]
    public void Math_diagrams_and_code_load_their_parts()
    {
        string html = Html("$x^2$\n\n```mermaid\ngraph TD; A-->B\n```\n\n```python\nx = 1\n```", MarkdownDialect.GitHub);
        Assert.Contains("katex.min.js", html);
        Assert.Contains("mermaid.min.js", html);
        Assert.Contains("highlight.min.js", html);
    }

    [Fact]
    public void Images_are_readable_only_near_the_note()
    {
        // Obsidian の保管庫なら保管庫全体
        string vault = Directory.CreateDirectory(_folder.File("vault")).FullName;
        Directory.CreateDirectory(Path.Combine(vault, ".obsidian"));
        string inVault = Path.Combine(Directory.CreateDirectory(Path.Combine(vault, "a", "b")).FullName, "n.md");
        Assert.Equal(vault, LocalUrls.FilesRootOf(inVault));

        // Git のリポジトリならリポジトリ全体
        string repo = Directory.CreateDirectory(_folder.File("repo")).FullName;
        Directory.CreateDirectory(Path.Combine(repo, ".git"));
        string inRepo = Path.Combine(Directory.CreateDirectory(Path.Combine(repo, "docs")).FullName, "guide.md");
        Assert.Equal(repo, LocalUrls.FilesRootOf(inRepo));

        // どちらでもなければ Markdown のフォルダとその下だけ
        string plain = Path.Combine(Directory.CreateDirectory(_folder.File("plain")).FullName, "n.md");
        var urls = LocalUrls.For(_folder.Path, plain);
        Assert.Equal(Path.GetDirectoryName(plain), urls.FilesRoot);
        Assert.Equal("https://files.example/img/a%20b.png", urls.File(Path.Combine(Path.GetDirectoryName(plain)!, "img", "a b.png")));
        Assert.Null(urls.File(_folder.File("secret.png")));
        Assert.Null(urls.File(@"\\other-pc\share\x.png"));
    }

    [Fact]
    public void Images_stay_in_the_note_folder_for_downloads_and_home_repositories()
    {
        // 利用者のフォルダ全体がリポジトリでも、そこまでは広げない
        string home = Directory.CreateDirectory(_folder.File("home")).FullName;
        Directory.CreateDirectory(Path.Combine(home, ".git"));
        string downloaded = Path.Combine(Directory.CreateDirectory(Path.Combine(home, "Downloads")).FullName, "n.md");
        Assert.Equal(Path.GetDirectoryName(downloaded), LocalUrls.FilesRootOf(downloaded, profile: home));
        string project = Path.Combine(Directory.CreateDirectory(Path.Combine(home, "src", "app", "docs")).FullName, "n.md");
        Assert.Equal(Path.GetDirectoryName(project), LocalUrls.FilesRootOf(project, profile: home));

        // インターネットから来たファイルは、リポジトリの中でも Markdown のフォルダだけ
        string repo = Directory.CreateDirectory(_folder.File("repo")).FullName;
        Directory.CreateDirectory(Path.Combine(repo, ".git"));
        string fromWeb = Path.Combine(Directory.CreateDirectory(Path.Combine(repo, "docs")).FullName, "web.md");
        File.WriteAllText(fromWeb, "# t");
        Assert.Equal(repo, LocalUrls.FilesRootOf(fromWeb, profile: ""));
        File.WriteAllText(fromWeb + ":Zone.Identifier", "[ZoneTransfer]\r\nZoneId=3\r\n");
        Assert.True(LocalUrls.FromInternet(fromWeb));
        Assert.Equal(Path.GetDirectoryName(fromWeb), LocalUrls.FilesRootOf(fromWeb, profile: ""));
    }

    [Fact]
    public void ResolveImage_serves_only_images_inside_without_links()
    {
        string root = Directory.CreateDirectory(_folder.File("root")).FullName;
        string outside = Directory.CreateDirectory(_folder.File("outside")).FullName;
        Png(Path.Combine(root, "a.png"), 4, 4);
        Png(Path.Combine(outside, "b.png"), 4, 4);
        File.WriteAllText(Path.Combine(root, "secret.txt"), "x");
        var urls = new LocalUrls(_folder.Path, root);

        Assert.Equal(Path.Combine(root, "a.png"), urls.ResolveImage(new Uri("https://files.example/a.png"))?.Path);
        Assert.Null(urls.ResolveImage(new Uri("https://files.example/secret.txt")));      // 画像でない
        Assert.Null(urls.ResolveImage(new Uri("https://files.example/../outside/b.png"))); // 範囲の外
        Assert.Null(urls.ResolveImage(new Uri("https://files.example/%2E%2E%2Foutside%2Fb.png")));
        Assert.Null(urls.ResolveImage(new Uri("https://page.example/a.png")));

        // 範囲の中に置いたジャンクション（管理者でなくても作れるリンク）の先は読ませない
        string junction = Path.Combine(root, "link");
        using (var p = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("cmd.exe", $"/c mklink /J \"{junction}\" \"{outside}\"")
            { CreateNoWindow = true, UseShellExecute = false }))
            p!.WaitForExit();
        try
        {
            Assert.True(Directory.Exists(junction), "ジャンクションを作れなかった");
            Assert.Null(urls.ResolveImage(new Uri("https://files.example/link/b.png")));
        }
        finally
        {
            Directory.Delete(junction); // リンクだけを消す（指す先は消さない）
        }
        Assert.True(File.Exists(Path.Combine(outside, "b.png")));
    }

    [Fact]
    public void Page_setup_becomes_the_page_rule()
    {
        Assert.Equal("@page { size: 210mm 297mm; margin: 18mm 16mm; }", MarkdownPage.Default.Css());
        var page = new MarkdownPage(MarkdownPaper.A3, true, MarkdownMargin.Narrow, 90);
        Assert.Equal("@page { size: 420mm 297mm; margin: 10mm 10mm; }", page.Css());
        Assert.Equal(0.9, page.PrintScale);
        Assert.Equal("A3 横・余白 狭い・90%", page.Describe());
        Assert.Equal("A4 縦", MarkdownPage.Default.Describe());
        Assert.Equal("@page { size: 215.9mm 279.4mm; margin: 25mm 25mm; }", new MarkdownPage(MarkdownPaper.Letter, false, MarkdownMargin.Wide, 100).Css());

        string note = _folder.File("note.md");
        string html = MarkdownHtml.Build("# t", note, MarkdownDialect.GitHub, MarkdownAssets.ExtractTo(_folder.Path), LocalUrls.For(_folder.Path, note), page).Html;
        Assert.Contains("<style>@page { size: 420mm 297mm; margin: 10mm 10mm; }</style>", html);
    }

    [Fact]
    public async Task Prints_on_the_chosen_paper_and_orientation()
    {
        try { CoreWebView2Environment.GetAvailableBrowserVersionString(); }
        catch (WebView2RuntimeNotFoundException) { Assert.Skip("WebView2 ランタイムがない環境"); }

        string md = _folder.File("wide.md");
        File.WriteAllText(md, "# 横長\n\n本文");
        string work = Directory.CreateDirectory(_folder.File("work")).FullName;
        using (var service = new ConversionService(work))
        {
            var request = new ConvertRequest(md, FileKind.Markdown, null, false, null,
                MarkdownPage: new MarkdownPage(MarkdownPaper.A3, true, MarkdownMargin.Narrow, 80));
            var outcome = await service.ConvertAsync(request, null, TestContext.Current.CancellationToken);

            Assert.Null(outcome.Error);
            var size = outcome.Pdf!.PageSizes[0];
            Assert.Equal(1190.55, size.Width, 0);  // A3 横 = 420mm
            Assert.Equal(841.89, size.Height, 0);  // 297mm
        }
    }

    [Fact]
    public void FixOutline_undoes_a_doubled_heading_only()
    {
        IReadOnlyList<OutlineNode> outline =
        [
            new("5. 画像5. 画像", 3, [new("ねこねこ", 3, [])]),
            new("ありあり", 4, []),
        ];
        var fixedOutline = MarkdownHtml.FixOutline(outline, ["5. 画像", "ねこねこ", "あり"]);
        Assert.Equal("5. 画像", fixedOutline[0].Title);
        Assert.Equal("ねこねこ", fixedOutline[0].Children[0].Title); // もともと繰り返す見出しはそのまま
        Assert.Equal("あり", fixedOutline[1].Title);
    }

    [Fact]
    public void ReadText_falls_back_to_Shift_JIS()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        string utf8 = _folder.File("utf8.md"), sjis = _folder.File("sjis.md");
        File.WriteAllText(utf8, "# 見出し", new UTF8Encoding(false));
        File.WriteAllBytes(sjis, Encoding.GetEncoding(932).GetBytes("# 見出し"));
        Assert.Equal("# 見出し", ConversionService.ReadText(utf8));
        Assert.Equal("# 見出し", ConversionService.ReadText(sjis));
    }

    [Fact]
    public async Task Converts_markdown_to_a_pdf_with_heading_bookmarks()
    {
        try { CoreWebView2Environment.GetAvailableBrowserVersionString(); }
        catch (WebView2RuntimeNotFoundException) { Assert.Skip("WebView2 ランタイムがない環境"); }

        string noteDir = Directory.CreateDirectory(_folder.File("note")).FullName;
        string md = Path.Combine(noteDir, "doc.md");
        Png(Path.Combine(noteDir, "inside.png"), 40, 30);
        Png(_folder.File("outside.png"), 50, 20); // Markdown のフォルダの外
        File.WriteAllText(md, "# 題\n\n> [!NOTE]\n> 中身\n\n## 一\n\n$x^2$\n\n```python\nx = 1\n```\n\n## 二\n\n本文\n\n"
            + "![](inside.png)\n\n![](../outside.png)\n\n<img src=\"file:///" + _folder.File("outside.png").Replace('\\', '/') + "\">");
        string work = Directory.CreateDirectory(_folder.File("work")).FullName;
        using (var service = new ConversionService(work))
        {
            var outcome = await service.ConvertAsync(new ConvertRequest(md, FileKind.Markdown, null, false, null), null, TestContext.Current.CancellationToken);

            Assert.Null(outcome.Error);
            var pdf = outcome.Pdf!;
            Assert.True(pdf.PageCount >= 1);
            var top = Assert.Single(pdf.Outline);
            Assert.Equal("題", top.Title);
            Assert.Equal(["一", "二"], top.Children.Select(c => c.Title));
            // 読める範囲の中の画像だけが入る（外を指す相対パスと file: の URL は読まない）
            var sizes = ImageSizes(pdf.PdfPath);
            Assert.Contains((40, 30), sizes);
            Assert.DoesNotContain((50, 20), sizes);
        }
        // 終わったら WebView2 の作業フォルダごと消せる（プロセスがつかんだまま残っていない）。
        // プロセスが終わってからファイルを手放すまで少し遅れることがあるので、数秒は消し直す
        for (int attempt = 1; ; attempt++)
        {
            try
            {
                Directory.Delete(work, recursive: true);
                break;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < 20)
            {
                await Task.Delay(250, TestContext.Current.CancellationToken);
            }
        }
    }

    [Fact]
    public async Task Markdown_cannot_read_other_files_in_the_work_folder()
    {
        try { CoreWebView2Environment.GetAvailableBrowserVersionString(); }
        catch (WebView2RuntimeNotFoundException) { Assert.Skip("WebView2 ランタイムがない環境"); }

        // 作業フォルダには、同じ回に変換したほかのファイルの写しが連番の名前で置かれる
        string work = Directory.CreateDirectory(_folder.File("work")).FullName;
        Png(Path.Combine(work, "00001.png"), 70, 10);
        Png(Path.Combine(work, "00002.png"), 71, 10);
        string md = _folder.File("doc.md");
        File.WriteAllText(md, "# 題\n\n![](https://page.example/00001.png)\n\n<img src=\"https://page.example/00002.png\">\n\n<img src=\"https://page.example/../00001.png\">");
        using var service = new ConversionService(work);
        var outcome = await service.ConvertAsync(new ConvertRequest(md, FileKind.Markdown, null, false, null), null, TestContext.Current.CancellationToken);

        Assert.Null(outcome.Error);
        var sizes = ImageSizes(outcome.Pdf!.PdfPath);
        Assert.DoesNotContain((70, 10), sizes);
        Assert.DoesNotContain((71, 10), sizes);
    }

    [Fact]
    public async Task Markdown_cannot_reach_the_network_even_by_address()
    {
        try { CoreWebView2Environment.GetAvailableBrowserVersionString(); }
        catch (WebView2RuntimeNotFoundException) { Assert.Skip("WebView2 ランタイムがない環境"); }

        // 名前を引かずに番地で書いた先へも、つなぎに行かない（つなぎに行くだけで、開いたことが相手に伝わる）
        var listener = new System.Net.Sockets.TcpListener(System.Net.IPAddress.IPv6Any, 0);
        listener.Server.DualMode = true; // 127.0.0.1 と [::1] の両方で待つ
        listener.Start();
        try
        {
            int port = ((System.Net.IPEndPoint)listener.LocalEndpoint).Port;
            string target = $"http://127.0.0.1:{port}";
            string md = _folder.File("doc.md");
            File.WriteAllText(md, $"# 題\n\n<link rel=\"preconnect\" href=\"{target}\">\n<link rel=\"prefetch\" href=\"{target}/a\">\n"
                + $"<link rel=\"preload\" as=\"image\" href=\"{target}/b.png\">\n<link rel=\"stylesheet\" href=\"{target}/c.css\">\n\n"
                + $"<link rel=\"preconnect\" href=\"http://[::1]:{port}\">\n\n"
                + $"![]({target}/d.png)\n\n<img src=\"http://localhost:{port}/e.png\">\n\n本文");
            string work = Directory.CreateDirectory(_folder.File("work")).FullName;
            using (var service = new ConversionService(work))
            {
                var outcome = await service.ConvertAsync(new ConvertRequest(md, FileKind.Markdown, null, false, null), null, TestContext.Current.CancellationToken);
                Assert.Null(outcome.Error);
                await Task.Delay(1000, TestContext.Current.CancellationToken);
            }
            Assert.False(listener.Pending(), "Markdown の中の番地へつなぎに行った");
        }
        finally
        {
            listener.Stop();
        }
    }
}
