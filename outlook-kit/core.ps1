# Outlook を読むための関数の入口。画面と出力の形は知らない。
# COM の入口は Connect-Olkit だけにしてあり、テストでは同じ形の偽物を渡す。
# メール・予定・人の関数は、それぞれのファイルにあり、ここで読み込む。

Set-StrictMode -Version 2.0

$script:OlkitCorePath = $MyInvocation.MyCommand.Path

class OlkitError : System.Exception {
    OlkitError([string]$message) : base($message) {}
}

function Connect-Olkit {
    # 従来の Outlook の名前空間を返す。新しい Outlook には COM がないので、ここで分かりやすく止める。
    if (-not (Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\Outlook.Application')) {
        throw [OlkitError]::new('Outlook（従来版）が見つかりません。新しい Outlook には COM がないため使えません。')
    }
    try {
        $app = New-Object -ComObject Outlook.Application
        return $app.GetNamespace('MAPI')
    } catch {
        throw [OlkitError]::new("Outlook に接続できませんでした: $($_.Exception.Message)")
    }
}

class OlkitTimeout : OlkitError {
    OlkitTimeout([string]$message) : base($message) {}
}

function Start-OlkitIsolated {
    # Outlook を読む処理を別のスレッドで始める。終わりを待つのは呼んだ側（Invoke-OlkitIsolated か画面）。
    # 動かすのはこのプロセスの中の別のスレッドだけで、PC の状態は変えない
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
    param(
        [Parameter(Mandatory)][string]$Action,
        [hashtable]$Arguments = @{},
        # 名前空間を作る式。テストで差し替える
        [string]$Connect = 'Connect-Olkit'
    )
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.ApartmentState = 'STA'
    $runspace.Open()
    $ps = [powershell]::Create()
    $ps.Runspace = $runspace
    $script = {
        param($corePath, $connect, $action, $arguments)
        $ErrorActionPreference = 'Stop'
        . $corePath
        $ns = & ([scriptblock]::Create($connect))
        & $action -Namespace $ns @arguments
    }
    $null = $ps.AddScript($script.ToString()).AddArgument($script:OlkitCorePath).AddArgument($Connect).AddArgument($Action).AddArgument($Arguments)
    return [pscustomobject]@{ PowerShell = $ps; Runspace = $runspace; Async = $ps.BeginInvoke() }
}

function Get-OlkitFriendlyMessage([string]$message) {
    # Outlook の短いエラーに、何をすればよいかを添える
    if ($message -match '接続されていません|not connected|ネットワーク|network problems') {
        return "Outlook に接続できません。Outlook にメールのアカウントが設定されていないか、オフラインです。Outlook を開いて、メールが見られる状態か確かめてください。（Outlook のメッセージ: $message）"
    }
    return $message
}

function Receive-OlkitIsolated($Job) {
    # 終わった処理の結果を受け取る。中で起きたエラーは、いちばん内側の理由を OlkitError にして投げ直す
    try {
        $out = $Job.PowerShell.EndInvoke($Job.Async)
    } catch {
        $e = $_.Exception
        while ($e.InnerException) { $e = $e.InnerException }
        throw [OlkitError]::new((Get-OlkitFriendlyMessage $e.Message))
    } finally {
        $Job.PowerShell.Dispose()
        $Job.Runspace.Close()
    }
    if ($out.Count -eq 0) { return $null }
    return $out[0]
}

function Stop-OlkitIsolated {
    # 止めるよう頼むだけで待たない。COM の呼び出しの途中なら、Outlook が戻るまでスレッドは残る
    # 動かすのはこのプロセスの中の別のスレッドだけで、PC の状態は変えない
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
    param($Job)
    $null = $Job.PowerShell.BeginStop($null, $null)
}

function Invoke-OlkitIsolated {
    # Outlook が初回設定・許可・確認の画面を出すと、COM の呼び出しは画面が閉じるまで戻らない。
    # 呼んだ側（エージェント）が止まらないよう、別のスレッドで動かして時間で打ち切る。
    param(
        [Parameter(Mandatory)][string]$Action,
        [hashtable]$Arguments = @{},
        [ValidateRange(1, 3600)][int]$TimeoutSec = 60,
        [string]$Connect = 'Connect-Olkit'
    )
    $job = Start-OlkitIsolated -Action $Action -Arguments $Arguments -Connect $Connect
    if (-not $job.Async.AsyncWaitHandle.WaitOne($TimeoutSec * 1000)) {
        Stop-OlkitIsolated $job
        throw [OlkitTimeout]::new("Outlook が $TimeoutSec 秒応答しません。Outlook の画面に初回設定・許可・確認が出ていないか見てください。")
    }
    return Receive-OlkitIsolated $job
}

function ConvertFrom-OlkitDateText {
    # 日付の言い方を日時にする。読めなければ $null。
    #   today / 今日、yesterday / 昨日、tomorrow / 明日、thisweek / 今週（月曜）、lastweek / 先週、nextweek / 来週、
    #   thismonth / 今月（1 日）、lastmonth / 先月、7d（7 日前）、+3d（3 日後）、2026-12-01 などの日付。
    #   後ろに「14:00」を付けると時刻。「14:00」だけなら今日のその時刻。
    param([string]$Text, [datetime]$Now = [datetime]::Now)
    $t = ([string]$Text).Trim()
    if (-not $t) { return $null }
    $time = $null
    if ($t -match '^(.*?)\s*(\d{1,2}):(\d{2})$') {
        $t = $Matches[1].Trim()
        $time = New-TimeSpan -Hours ([int]$Matches[2]) -Minutes ([int]$Matches[3])
        if (-not $t) { $t = 'today' }
    }
    $today = $Now.Date
    $monday = $today.AddDays( - (([int]$today.DayOfWeek + 6) % 7))
    $month = New-Object DateTime($today.Year, $today.Month, 1)
    $key = $t.ToLowerInvariant()
    $day = $null
    if ($key -match '^(today|今日|きょう)$') { $day = $today }
    elseif ($key -match '^(yesterday|昨日|きのう)$') { $day = $today.AddDays(-1) }
    elseif ($key -match '^(tomorrow|明日|あした|あす)$') { $day = $today.AddDays(1) }
    elseif ($key -match '^(thisweek|今週)$') { $day = $monday }
    elseif ($key -match '^(lastweek|先週)$') { $day = $monday.AddDays(-7) }
    elseif ($key -match '^(nextweek|来週)$') { $day = $monday.AddDays(7) }
    elseif ($key -match '^(thismonth|今月)$') { $day = $month }
    elseif ($key -match '^(lastmonth|先月)$') { $day = $month.AddMonths(-1) }
    elseif ($key -match '^(\d{1,4})d$') { $day = $today.AddDays( - [int]$Matches[1]) }
    elseif ($key -match '^\+(\d{1,4})d$') { $day = $today.AddDays([int]$Matches[1]) }
    else {
        $parsed = [datetime]::MinValue
        if (-not [datetime]::TryParse($t, [Globalization.CultureInfo]::CurrentCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) { return $null }
        $day = if ($null -ne $time) { $parsed.Date } else { $parsed }
    }
    if ($null -ne $time) { return $day.Date.Add($time) }
    return $day
}

. (Join-Path $PSScriptRoot 'mail.ps1')
. (Join-Path $PSScriptRoot 'calendar.ps1')
. (Join-Path $PSScriptRoot 'people.ps1')
