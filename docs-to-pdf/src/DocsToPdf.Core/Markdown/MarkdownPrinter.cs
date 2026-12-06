using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

namespace DocsToPdf.Core.Markdown;

/// <summary>
/// HTML を、見えない WebView2（Edge と同じ描画部品）で開いて PDF に印刷する。
/// WebView2 は窓とメッセージの回るスレッドが要るので、専用のスレッドに見えない窓を 1 つ作り、1 件ずつ順に印刷する。
///
/// 印刷は Chrome DevTools Protocol の Page.printToPDF で行い、見出しからしおり（generateDocumentOutline）を、
/// 読み上げ向けの構造（generateTaggedPDF）も付ける。どちらも Chromium では試験的な指定で、
/// 使えない版ではしおりが付かないだけで、PDF は作られる。
///
/// ページと画像は、WebView2 の中だけで通じるアドレス（LocalUrls）から読ませる。
/// 開いてよいのは印刷する HTML だけで、ほかのページへの移動・新しい窓・インターネットや file: の読み込みは止める。
/// </summary>
internal sealed class MarkdownPrinter : IDisposable
{
    private readonly string _userDataFolder;
    private readonly SemaphoreSlim _one = new(1, 1);
    private Thread? _thread;
    private SynchronizationContext? _context;
    private Form? _window;
    private CoreWebView2Environment? _environment;
    private CoreWebView2Controller? _controller;
    private string? _allowed;
    /// <summary>今印刷しているページの、画像を読める範囲。</summary>
    private LocalUrls? _urls;
    /// <summary>1 枚の画像として読む大きさの上限（これより大きいファイルは画像に見せかけた別物とみなす）。</summary>
    private const long MaxImageBytes = 100L * 1024 * 1024;
    /// <summary>WebView2 のプロセスが終わったら完了する（作業フォルダを消せるようになる）。</summary>
    private TaskCompletionSource _browserExited = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private bool _broken;
    private bool _disposed;

    /// <param name="userDataFolder">WebView2 の作業フォルダ（作業フォルダの中に置き、終わったら一緒に消す）。</param>
    public MarkdownPrinter(string userDataFolder) => _userDataFolder = userDataFolder;

    /// <exception cref="MarkdownPrinterException">WebView2 が使えない、または描けなかった。</exception>
    /// <param name="scale">印刷の倍率（1 で等倍）。</param>
    public byte[] Print(string htmlPath, LocalUrls urls, double scale, TimeSpan timeout, CancellationToken ct)
    {
        _one.Wait(ct);
        try
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (_broken) Restart();
            EnsureStarted();
            var done = new TaskCompletionSource<byte[]>(TaskCreationOptions.RunContinuationsAsynchronously);
            _context!.Post(async _ =>
            {
                try { done.TrySetResult(await PrintOnWindowThreadAsync(htmlPath, urls, scale)); }
                catch (Exception ex) { done.TrySetException(ex); }
            }, null);
            try
            {
                return done.Task.WaitAsync(timeout, ct).GetAwaiter().GetResult();
            }
            catch (TimeoutException)
            {
                _broken = true; // 描き終わらないページが残っているので、次は作り直す
                throw new MarkdownPrinterException($"{timeout.TotalMinutes:0} 分たっても描き終わりませんでした。");
            }
            catch (OperationCanceledException)
            {
                _broken = true;
                throw;
            }
        }
        finally
        {
            _one.Release();
        }
    }

    private void EnsureStarted()
    {
        if (_thread is not null) return;
        var ready = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        _thread = new Thread(() =>
        {
            try
            {
                _window = new Form { ShowInTaskbar = false, FormBorderStyle = FormBorderStyle.None, Size = new System.Drawing.Size(800, 1100) };
                _ = _window.Handle; // 窓を作る（画面には出さない）
                _context = new WindowsFormsSynchronizationContext();
                SynchronizationContext.SetSynchronizationContext(_context);
                _context.Post(async _ =>
                {
                    try
                    {
                        await StartWebViewAsync();
                        ready.TrySetResult();
                    }
                    catch (Exception ex)
                    {
                        ready.TrySetException(ex);
                    }
                }, null);
                Application.Run();
            }
            catch (Exception ex)
            {
                ready.TrySetException(ex);
            }
            finally
            {
                _controller?.Close();
                _window?.Dispose();
            }
        })
        { IsBackground = true, Name = "Markdown to PDF" };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
        try
        {
            ready.Task.WaitAsync(TimeSpan.FromMinutes(1)).GetAwaiter().GetResult();
        }
        catch (Exception ex) when (ex is not MarkdownPrinterException)
        {
            Stop();
            throw ex is WebView2RuntimeNotFoundException
                ? new MarkdownPrinterException("Markdown の変換には Microsoft Edge WebView2 ランタイムが必要です（Windows 10/11 には通常入っています）。", ex)
                : new MarkdownPrinterException($"Markdown を描く部品（WebView2）を起動できませんでした。{ex.Message}", ex);
        }
    }

    private async Task StartWebViewAsync()
    {
        // 名前の引き当て（DNS）をすべて失敗させる。Markdown に書かれた <link rel="dns-prefetch"> などは
        // Content-Security-Policy では止まらず、問い合わせだけで「開かれた」ことが相手に伝わってしまうため。
        // このアプリのアドレス（LocalUrls）は WebView2 の中で答えるので、名前を引かない
        var options = new CoreWebView2EnvironmentOptions(
            $"--host-resolver-rules=\"MAP * ~NOTFOUND, EXCLUDE {LocalUrls.PageHost}, EXCLUDE {LocalUrls.FilesHost}\" --dns-prefetch-disable");
        _environment = await CoreWebView2Environment.CreateAsync(null, _userDataFolder, options);
        var exited = _browserExited = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        _environment.BrowserProcessExited += (_, _) => exited.TrySetResult();
        _controller = await _environment.CreateCoreWebView2ControllerAsync(_window!.Handle);
        _controller.Bounds = new System.Drawing.Rectangle(0, 0, 800, 1100);
        var view = _controller.CoreWebView2;
        var settings = view.Settings;
        settings.AreDefaultScriptDialogsEnabled = false;
        settings.AreDefaultContextMenusEnabled = false;
        settings.AreDevToolsEnabled = false;
        settings.AreHostObjectsAllowed = false;
        settings.IsWebMessageEnabled = false;
        settings.IsStatusBarEnabled = false;
        settings.IsPasswordAutosaveEnabled = false;
        settings.IsGeneralAutofillEnabled = false;

        // 印刷する HTML のほかへは移らない。新しい窓も開かない
        view.NavigationStarting += (_, e) =>
        {
            if (!string.Equals(e.Uri, _allowed, StringComparison.OrdinalIgnoreCase)) e.Cancel = true;
        };
        view.NewWindowRequested += (_, e) => e.Handled = true;
        // インターネット上の画像や file: の URL は読まない（ページ側の Content-Security-Policy でも止めている）。
        // ページと部品（page.example）は、それだけを置いたフォルダの割り当てから読ませ、画像（files.example）はここで 1 件ずつ確かめて渡す
        view.AddWebResourceRequestedFilter("http*", CoreWebView2WebResourceContext.All);
        view.AddWebResourceRequestedFilter("ws*", CoreWebView2WebResourceContext.All);
        view.AddWebResourceRequestedFilter("file*", CoreWebView2WebResourceContext.All);
        view.WebResourceRequested += (_, e) =>
        {
            if (!Uri.TryCreate(e.Request.Uri, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps)
            {
                e.Response = _environment.CreateWebResourceResponse(null, 403, "Blocked", "");
                return;
            }
            if (string.Equals(uri.Host, LocalUrls.PageHost, StringComparison.OrdinalIgnoreCase)) return;
            if (string.Equals(uri.Host, LocalUrls.FilesHost, StringComparison.OrdinalIgnoreCase)
                && _urls?.ResolveImage(uri) is var (path, type) && new FileInfo(path).Length <= MaxImageBytes)
            {
                e.Response = _environment.CreateWebResourceResponse(new MemoryStream(File.ReadAllBytes(path)), 200, "OK", $"Content-Type: {type}");
                return;
            }
            e.Response = _environment.CreateWebResourceResponse(null, 404, "Not Found", "");
        };
    }

    private async Task<byte[]> PrintOnWindowThreadAsync(string htmlPath, LocalUrls urls, double scale)
    {
        var view = _controller!.CoreWebView2;
        // ページと部品は、それだけを置いたフォルダ（LocalUrls.PageFolder）の割り当てから読む。画像は WebResourceRequested で確かめてから渡す（LocalUrls.ResolveImage）
        _urls = urls;
        view.ClearVirtualHostNameToFolderMapping(LocalUrls.PageHost);
        view.SetVirtualHostNameToFolderMapping(LocalUrls.PageHost, urls.PageFolder, CoreWebView2HostResourceAccessKind.Deny);
        string uri = urls.Page(Path.GetRelativePath(urls.PageFolder, htmlPath));
        _allowed = uri;
        var loaded = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        void OnCompleted(object? sender, CoreWebView2NavigationCompletedEventArgs e) => loaded.TrySetResult(e.IsSuccess);
        view.NavigationCompleted += OnCompleted;
        try
        {
            view.Navigate(uri);
            if (!await loaded.Task) throw new MarkdownPrinterException("HTML を開けませんでした。");
        }
        finally
        {
            view.NavigationCompleted -= OnCompleted;
        }

        // コードの色分け・数式・図を描き終わるのを待つ（render.js）
        await view.CallDevToolsProtocolMethodAsync("Runtime.evaluate", JsonSerializer.Serialize(new
        {
            expression = "window.__docsToPdfReady || true",
            awaitPromise = true,
        }));

        string json = await view.CallDevToolsProtocolMethodAsync("Page.printToPDF", JsonSerializer.Serialize(new
        {
            printBackground = true,
            preferCSSPageSize = true, // 用紙と余白は HTML の @page（MarkdownPage.Css）に従う
            scale,
            displayHeaderFooter = false,
            generateDocumentOutline = true,
            generateTaggedPDF = true,
        }));
        using var result = JsonDocument.Parse(json);
        return Convert.FromBase64String(result.RootElement.GetProperty("data").GetString()!);
    }

    private void Restart()
    {
        Stop();
        _broken = false;
    }

    /// <summary>窓のスレッドを終わらせる。WebView2 のプロセスが終わるのを少し待つ（作業フォルダを消せるように）。</summary>
    private void Stop()
    {
        if (_thread is null) return;
        try
        {
            // WebView2 を閉じて、そのプロセスが終わった知らせを待ってから、窓のスレッドを終える。
            // 知らせは窓のスレッドのメッセージで届くので、先にスレッドを終えると届かない
            _context?.Post(async _ =>
            {
                try
                {
                    _controller?.Close();
                    if (_environment is not null) await Task.WhenAny(_browserExited.Task, Task.Delay(TimeSpan.FromSeconds(5)));
                }
                finally
                {
                    Application.ExitThread();
                }
            }, null);
            _thread.Join(TimeSpan.FromSeconds(10));
        }
        catch (Exception ex) when (ex is InvalidOperationException or AggregateException)
        {
            // 終わらせられないなら、作業フォルダの片付けを次の起動に任せる
        }
        _thread = null;
        _context = null;
        _window = null;
        _controller = null;
        _environment = null;
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        Stop();
        _one.Dispose();
    }
}

internal sealed class MarkdownPrinterException(string message, Exception? inner = null) : Exception(message, inner);
