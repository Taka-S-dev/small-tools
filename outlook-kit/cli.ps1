# olkit: Outlook のメール・予定・空き時間を読むだけのコマンド。人もエージェントも使う。
# 使い方は olkit help。
# 終わり方: 結果あり・0 件は 0、使えない・見つからない・引数の誤り・時間切れは 1（理由を標準エラーに出す）。

# TimeoutSec・Namespace・Now は、下の関数の中から読む
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '')]
param(
    [Parameter(Position = 0)][string]$Command,
    [Parameter(Position = 1, ValueFromRemainingArguments = $true)][string[]]$Rest = @(),
    [string]$From,
    [string]$Since,
    [string]$Until,
    [int]$Days = 0,
    [string]$Folder = 'inbox',
    [switch]$Body,
    [switch]$Flagged,
    [switch]$Unread,
    [string]$Attachment,
    [int]$MinDays = 0,
    [int]$Limit = 0,
    [int]$MaxChars = 15000,
    [string]$Who,
    [int]$Minutes = 60,
    [string]$Between = '09:00-18:00',
    [switch]$SkipLunch,
    [switch]$Weekends,
    [switch]$NoMe,
    [switch]$AllowTentative,
    [int]$Interval = 30,
    [string]$At,
    [string]$SaveTo,
    [string]$Name,
    [switch]$DayPlanner,
    [switch]$Canceled,
    [switch]$Json,
    [ValidateRange(1, 3600)][int]$TimeoutSec = 60,
    # テストで偽物の Outlook と今の時刻を渡すための口
    [object]$Namespace,
    [string]$Now
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$OutputEncoding = [Text.Encoding]::UTF8
. (Join-Path $PSScriptRoot 'core.ps1')

$usage = @'
使い方（読むだけ。送信・削除・移動はしない）:
 メール
  olkit mail [語] [-Body] [-From 名前] [-Since 日付] [-Until 日付] [-Folder inbox|sent|drafts|deleted|all|<受信トレイ/…>]
             [-Unread] [-Flagged] [-Attachment 添付の名前] [-Limit 20]
      件名（-Body なら本文も）に語を含むメールを新しい順に。本文は出さない。-Folder all はメールのフォルダすべて
  olkit unread [-Folder inbox]       未読のメール
  olkit flagged [-Limit 20]          フラグ付きのメール
  olkit waiting [-Days 14] [-MinDays 0] [-Folder inbox|all]
      送ったのに返事が来ていないメール（同じ話題で、最後に送ったあと受け取ったメールがないもの）
  olkit show <id> [-MaxChars 15000]  1 件の全文と添付の名前。予定の id なら、日時・場所・主催・出席者・自分の返事と本文
  olkit thread <id>                  同じ会話のメールを古い順に
  olkit attach <id> -SaveTo <フォルダ> [-Name *.xlsx]   添付を保存（同じ名前があれば上書きせず番号を付ける）
  olkit open <id>                    Outlook の画面で開く
 予定
  olkit today                        今日の予定・フラグ付きのメール・未読の数
  olkit next [語] [-Who 名前] [-Limit 1]
      今からあとに始まる次の予定を 90 日先まで探す（終日・中止・辞退したものは除く）。語を渡すと、その語を含む次の予定
  olkit calendars [語]                Outlook の予定表に追加してある人・会議室・部署の予定表の一覧。語で絞る（途中の文字でも当たる）
  olkit cal [語] [-Since 日付] [-Until 日付 | -Days 1] [-Who 名前] [-Canceled] [-DayPlanner]
      予定。語を渡すと件名か場所に語を含む予定を、既定で 90 日先まで探す。-Who は見る予定表（calendars に出る名前か「グループ / 名前」、またはアドレス帳の名前）。-DayPlanner は「- [ ] 09:00 - 10:00 件名」の形で出す
      中止された会議は出さない（-Canceled で出す）。会議には自分の返事（主催・承諾・仮承諾・未返信）、時間が重なる予定には「重なり」と付ける
 人と空き時間
  olkit who <名前>                   アドレス帳の名前・メール・部署・電話
  olkit busy <名前...> [-Since 日付] [-Days 1] [-Interval 30]     空き具合（予定表が共有されていなくても見える）
  olkit free <名前...> [-Minutes 60] [-Since 日付] [-Days 5] [-Between 09:00-18:00] [-SkipLunch] [-Weekends] [-NoMe] [-AllowTentative]
      自分と全員が空いている時間。名前は空白か「,」で区切る
  olkit rooms <会議室...> [-At 日時] [-Minutes 60]
      その時間に空いている部屋。-At を省くと次の 30 分の区切りから
日付の書き方（-Since・-Until・-At）:
  2026-12-01、today / 今日、yesterday / 昨日、tomorrow / 明日、thisweek / 今週（月曜）、lastweek、nextweek、
  thismonth / 今月、lastmonth、7d（7 日前）、+3d（3 日後）。後ろに 14:00 を付けると時刻（「明日 14:00」）
共通:
  -Json で JSON を出す。-TimeoutSec（既定 60）秒 Outlook が応答しなければ打ち切って 1 で終わる
'@

$ja = [Globalization.CultureInfo]::GetCultureInfo('ja-JP')

function Get-OlkitNow {
    if ($Now) {
        $parsed = [datetime]::MinValue
        if ([datetime]::TryParse($Now, [ref]$parsed)) { return $parsed }
        throw [OlkitError]::new("-Now の日時が読めません: $Now")
    }
    return [datetime]::Now
}

function ConvertTo-OlkitDate([string]$text, [string]$name) {
    if (-not $text) { return $null }
    $parsed = ConvertFrom-OlkitDateText -Text $text -Now (Get-OlkitNow)
    if ($null -ne $parsed) { return $parsed }
    throw [OlkitError]::new("-$name の日付が読めません: $text（例: 2026-12-01、today、yesterday、7d、thisweek、明日 14:00）")
}

function Get-OlkitLimit([int]$default, [int]$max) {
    if ($Limit -eq 0) { return $default }
    if ($Limit -lt 1 -or $Limit -gt $max) { throw [OlkitError]::new("-Limit は 1〜$max で指定してください。") }
    return $Limit
}

function Get-OlkitNameList {
    $names = @($Rest | ForEach-Object { $_ -split '[,、]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    return , $names
}

function Get-OlkitId([string]$command) {
    if ($Rest.Count -eq 0 -or -not $Rest[0]) {
        throw [OlkitError]::new("$command には id を渡してください（mail・cal の一覧に出ます）。")
    }
    return $Rest[0]
}

function Invoke-OlkitAction([string]$action, [hashtable]$arguments) {
    if ($Namespace) {
        # テストの偽物は、作ったスレッドでしか動かないのでその場で呼ぶ
        return & $action -Namespace $Namespace @arguments
    }
    return Invoke-OlkitIsolated -Action $action -Arguments $arguments -TimeoutSec $TimeoutSec
}

function Format-OlkitDay([datetime]$value) { return $value.ToString('M/d（ddd）', $ja) }

function Format-OlkitList($found) {
    if ($found.items.Count -eq 0) { return '見つかりませんでした。' }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# $($found.folder): $($found.items.Count) 件$(if ($found.more) { '（ほかにもあります。-Limit で増やすか、条件で絞る）' })")
    $showFolder = $found.folder -eq 'すべてのフォルダ'
    foreach ($m in $found.items) {
        $mark = if ($m.unread) { '（未読）' } else { '' }
        if ($showFolder) { $mark += "［$($m.folder)］" }
        $lines.Add("- $($m.received) $($m.from) 「$($m.subject)」$mark")
        $lines.Add("  id: $($m.id)")
    }
    return $lines -join "`n"
}

function Format-OlkitMail($mail) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# $($mail.subject)")
    $lines.Add("- 差出人: $($mail.from)")
    $lines.Add("- 受信: $($mail.received)")
    if ($mail.to) { $lines.Add("- 宛先: $($mail.to)") }
    if ($mail.cc) { $lines.Add("- CC: $($mail.cc)") }
    if ($mail.attachments.Count -gt 0) { $lines.Add("- 添付: $($mail.attachments -join ', ')") }
    $lines.Add('')
    $lines.Add($mail.body.TrimEnd())
    if ($mail.truncated) { $lines.Add(''); $lines.Add("（$($mail.body.Length) 字で切りました。-MaxChars で増やせます）") }
    return $lines -join "`n"
}

function Format-OlkitWhen($e) {
    $start = [datetime]$e.start
    $end = [datetime]$e.end
    if ($e.allDay) {
        $last = $end.AddDays(-1)
        if ($last.Date -le $start.Date) { return "$(Format-OlkitDay $start) 終日" }
        return "$(Format-OlkitDay $start)〜$(Format-OlkitDay $last) 終日"
    }
    if ($end.Date -eq $start.Date) { return "$(Format-OlkitDay $start) $($start.ToString('HH:mm'))-$($end.ToString('HH:mm'))" }
    return "$(Format-OlkitDay $start) $($start.ToString('HH:mm'))〜$(Format-OlkitDay $end) $($end.ToString('HH:mm'))"
}

function Format-OlkitEventDetail($detail) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# $($detail.subject)")
    $lines.Add("- 日時: $(Format-OlkitWhen $detail)")
    if ($detail.recurring) { $lines.Add('- 繰り返し: 日時は元の予定（最初の回）のもの。各回の日時は cal で見る') }
    if ($detail.location) { $lines.Add("- 場所: $($detail.location)") }
    if ($detail.canceled) { $lines.Add('- 状態: 中止') }
    if ($detail.organizer) { $lines.Add("- 主催: $($detail.organizer)") }
    if ($detail.response -and -not $detail.canceled) { $lines.Add("- 自分の返事: $($detail.response)") }
    if ($detail.required) { $lines.Add("- 出席者: $($detail.required)") }
    if ($detail.optional) { $lines.Add("- 任意の出席者: $($detail.optional)") }
    if ($detail.attachments.Count -gt 0) { $lines.Add("- 添付: $($detail.attachments -join ', ')") }
    if ($detail.body.Trim()) {
        $lines.Add('')
        $lines.Add($detail.body.TrimEnd())
        if ($detail.truncated) { $lines.Add(''); $lines.Add("（$($detail.body.Length) 字で切りました。-MaxChars で増やせます）") }
    }
    return $lines -join "`n"
}

function Format-OlkitNext($found) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# $($found.owner)の次の予定")
    if ($found.items.Count -eq 0) {
        $lines.Add("$(Format-OlkitDay ([datetime]$found.until).AddMinutes(-1)) まで、これから始まる予定はありません。")
        return $lines -join "`n"
    }
    $hide = -not $found.mine
    foreach ($e in $found.items) {
        $line = Format-OlkitEventLine -entry $e -hidePrivate $hide -now $null
        $lines.Add("- $(Format-OlkitDay ([datetime]$e.start)) $($line.Substring(2))")
        $lines.Add("  id: $($e.id)")
    }
    return $lines -join "`n"
}

function Format-OlkitCalendarList($list) {
    $lines = New-Object System.Collections.Generic.List[string]
    if ($list.items.Count -eq 0) {
        $lines.Add('Outlook の予定表に追加してある予定表は見つかりませんでした。')
    } else {
        $lines.Add("# 追加してある予定表: $($list.items.Count) 件（cal -Who '<名前>' で予定を見る。同じ名前があれば 'グループ / 名前'）")
        foreach ($group in ($list.items | Group-Object group)) {
            $lines.Add("## $($group.Name)")
            foreach ($c in $group.Group) { $lines.Add("- $($c.name)") }
        }
    }
    if ($list.skipped.Count -gt 0) {
        $where = (@($list.skipped | Group-Object | ForEach-Object { "$($_.Name) $($_.Count) 件" })) -join '、'
        $lines.Add("名前を読めなかった予定表: $($list.skipped.Count) 件（$where）。一覧と候補に出ません")
    }
    return $lines -join "`n"
}

function Format-OlkitWaiting($waiting) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# 返事が来ていないメール（$($waiting.since) 以降に送ったもの）: $($waiting.items.Count) 件$(if ($waiting.more) { '（ほかにもあります）' })")
    if ($waiting.items.Count -eq 0) { $lines.Add('ありません。') }
    foreach ($w in $waiting.items) {
        $lines.Add("- $($w.sent) 「$($w.subject)」 $($w.days) 日")
        $lines.Add("  id: $($w.id)")
    }
    return $lines -join "`n"
}

function Format-OlkitThread($thread) {
    if ($thread.items.Count -eq 0) { return '同じ会話のメールは見つかりませんでした。' }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# 会話「$($thread.topic)」: $($thread.items.Count) 件（古い順）$(if ($thread.more) { '。古いものは省きました' })")
    foreach ($m in $thread.items) {
        $mark = if ($m.current) { ' ← これ' } else { '' }
        $lines.Add("- $($m.received) $($m.from) 「$($m.subject)」$mark")
        $lines.Add("  id: $($m.id)")
    }
    return $lines -join "`n"
}

function Format-OlkitEventLine($entry, [bool]$hidePrivate, [Nullable[datetime]]$now) {
    $e = $entry
    $subject = if ($e.private -and $hidePrivate) { '（非公開）' } else { $e.subject }
    $when = if ($e.allDay) { '終日' } else { "$($e.start.Substring(11))-$($e.end.Substring(11))" }
    $line = "- $when $subject"
    if ($e.location) { $line += "（$($e.location)）" }
    $notes = @()
    if ($e.canceled) { $notes += '中止' } elseif ($e.response) { $notes += $e.response }
    if ($e.busy -ne '予定あり') { $notes += $e.busy }
    if ($e.recurring) { $notes += '繰り返し' }
    if ($e.overlaps) { $notes += '重なり' }
    if ($null -ne $now -and -not $e.allDay -and [datetime]$e.end -le $now) { $notes += '済' }
    if ($notes.Count -gt 0) { $line += " [$($notes -join '・')]" }
    return $line
}

function Format-OlkitEventList($found) {
    $lines = New-Object System.Collections.Generic.List[string]
    $from = [datetime]$found.since
    $to = ([datetime]$found.until).AddMinutes(-1)
    $range = if ($from.Date -eq $to.Date) { Format-OlkitDay $from } else { "$(Format-OlkitDay $from)〜$(Format-OlkitDay $to)" }
    $lines.Add("# $($found.owner)の予定 $range`: $($found.items.Count) 件$(if ($found.more) { '（ほかにもあります。期間を狭める）' })")
    if ($found.items.Count -eq 0) { $lines.Add('予定はありません。'); return $lines -join "`n" }
    $hide = -not $found.mine
    foreach ($group in ($found.items | Group-Object { $_.start.Substring(0, 10) })) {
        $lines.Add("## $(Format-OlkitDay ([datetime]$group.Name))")
        foreach ($e in $group.Group) {
            $lines.Add((Format-OlkitEventLine -entry $e -hidePrivate $hide -now $null))
            $lines.Add("  id: $($e.id)")
        }
    }
    return $lines -join "`n"
}

function Format-OlkitDayPlanner($found) {
    # Day Planner の書き方。終日の予定は時刻を持たないので、見出しの下に注記として出す
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($group in ($found.items | Group-Object { $_.start.Substring(0, 10) })) {
        $lines.Add("## $($group.Name)")
        foreach ($e in $group.Group) {
            if ($e.allDay) { $lines.Add("<!-- 終日: $($e.subject) -->"); continue }
            $lines.Add("- [ ] $($e.start.Substring(11)) - $($e.end.Substring(11)) $($e.subject)")
        }
    }
    if ($lines.Count -eq 0) { return '予定はありません。' }
    return $lines -join "`n"
}

function Format-OlkitToday($today, [datetime]$now) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# 今日 $(Format-OlkitDay ([datetime]$today.date))")
    $lines.Add("## 予定（$($today.events.Count) 件）")
    if ($today.events.Count -eq 0) { $lines.Add('予定はありません。') }
    foreach ($e in $today.events) { $lines.Add((Format-OlkitEventLine -entry $e -hidePrivate $false -now $now)) }
    $lines.Add("## フラグ付きのメール（$($today.flagged.Count) 件$(if ($today.flaggedMore) { '以上' })）")
    if ($today.flagged.Count -eq 0) { $lines.Add('ありません。') }
    foreach ($m in $today.flagged) { $lines.Add("- $($m.received.Substring(5)) $($m.from) 「$($m.subject)」") }
    $lines.Add('## 未読')
    $lines.Add("受信トレイの未読: $($today.unread) 件")
    return $lines -join "`n"
}

function Format-OlkitPerson($p) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# $($p.name)")
    foreach ($pair in @(@('メール', $p.email), @('部署', $p.department), @('役職', $p.title), @('会社', $p.company),
            @('場所', $p.office), @('電話', $p.phone), @('携帯', $p.mobile))) {
        if ($pair[1]) { $lines.Add("- $($pair[0]): $($pair[1])") }
    }
    return $lines -join "`n"
}

function Format-OlkitBusy($busy) {
    $base = [datetime]$busy.start
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# 空き具合 $(Format-OlkitDay $base) から $($busy.days) 日（$($busy.interval) 分ごと）")
    foreach ($p in $busy.people) {
        $lines.Add("## $($p.name)")
        $ranges = @(Get-OlkitBusyRange -Slots $p.slots -Base $base -Interval $busy.interval)
        if ($ranges.Count -eq 0) { $lines.Add('予定はありません（すべて空き）。'); continue }
        foreach ($r in $ranges) {
            $end = if ($r.end.Date -gt $r.start.Date -and $r.end.TimeOfDay -eq [timespan]::Zero) { '24:00' } else { $r.end.ToString('HH:mm') }
            $lines.Add("- $(Format-OlkitDay $r.start) $($r.start.ToString('HH:mm'))-$end $($r.status)")
        }
    }
    return $lines -join "`n"
}

function Format-OlkitFree($free) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# 全員が空いている時間: $($free.people -join '、')（$($free.minutes) 分以上、$($free.between)）")
    if ($free.ranges.Count -eq 0) {
        $lines.Add('見つかりませんでした。期間（-Days）や時間帯（-Between）を広げるか、-AllowTentative で仮の予定を空きとみなしてください。')
    }
    foreach ($r in $free.ranges) {
        $s = [datetime]$r.start
        $lines.Add("- $(Format-OlkitDay $s) $($s.ToString('HH:mm'))-$(([datetime]$r.end).ToString('HH:mm'))（$($r.minutes) 分）")
    }
    if ($free.more) { $lines.Add('（ほかにもあります。-Limit で増やせます）') }
    if ($free.unknown.Count -gt 0) {
        $lines.Add("注意: $($free.unknown -join '、') の空き具合が一部取れませんでした。その枠は空きとみなしていません。")
    }
    return $lines -join "`n"
}

function Format-OlkitRoom($result) {
    $s = [datetime]$result.start
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("# $(Format-OlkitDay $s) $($s.ToString('HH:mm'))-$(([datetime]$result.end).ToString('HH:mm')) に空いている部屋（$($result.minutes) 分）: $($result.free.Count) 件")
    foreach ($r in $result.rooms) { $lines.Add("- $($r.name): $($r.status)") }
    return $lines -join "`n"
}

function Write-OlkitResult($value, [scriptblock]$markdown) {
    if ($Json) { $value | ConvertTo-Json -Depth 6 } else { & $markdown $value }
}

try {
    $sinceDate = ConvertTo-OlkitDate $Since 'Since'
    $untilDate = ConvertTo-OlkitDate $Until 'Until'
    if ($Days -lt 0 -or $Days -gt 31) { throw [OlkitError]::new('-Days は 1〜31 で指定してください。') }
    switch ($Command) {
        'mail' {
            $found = Invoke-OlkitAction 'Find-OlkitMail' @{
                Query = ($Rest -join ' '); From = $From; Since = $sinceDate; Until = $untilDate
                Folder = $Folder; Body = [bool]$Body; Flagged = [bool]$Flagged; Unread = [bool]$Unread
                Attachment = $Attachment; Limit = (Get-OlkitLimit 20 500)
            }
            Write-OlkitResult $found { param($v) Format-OlkitList $v }
        }
        'unread' {
            $found = Invoke-OlkitAction 'Find-OlkitMail' @{ Folder = $Folder; Unread = $true; Limit = (Get-OlkitLimit 20 500) }
            Write-OlkitResult $found { param($v) Format-OlkitList $v }
        }
        'waiting' {
            $waiting = Invoke-OlkitAction 'Find-OlkitAwaitingReply' @{
                Since = $sinceDate; Days = $(if ($Days -gt 0) { $Days } else { 14 }); MinDays = $MinDays
                Folder = $Folder; Limit = (Get-OlkitLimit 20 500); Now = (Get-OlkitNow)
            }
            Write-OlkitResult $waiting { param($v) Format-OlkitWaiting $v }
        }
        'flagged' {
            $found = Invoke-OlkitAction 'Find-OlkitMail' @{ Folder = $Folder; Flagged = $true; Limit = (Get-OlkitLimit 20 500) }
            Write-OlkitResult $found { param($v) Format-OlkitList $v }
        }
        'show' {
            $id = Get-OlkitId 'show'
            if ($MaxChars -lt 100) { throw [OlkitError]::new('-MaxChars は 100 以上で指定してください。') }
            $entry = Invoke-OlkitAction 'Get-OlkitEntry' @{ Id = $id; MaxChars = $MaxChars }
            Write-OlkitResult $entry { param($v) if ($v.kind -eq 'event') { Format-OlkitEventDetail $v } else { Format-OlkitMail $v } }
        }
        'thread' {
            $thread = Invoke-OlkitAction 'Get-OlkitThread' @{ Id = (Get-OlkitId 'thread'); Limit = (Get-OlkitLimit 50 500) }
            Write-OlkitResult $thread { param($v) Format-OlkitThread $v }
        }
        'attach' {
            $id = Get-OlkitId 'attach'
            if (-not $SaveTo) { throw [OlkitError]::new('attach には -SaveTo <保存先のフォルダ> を渡してください。') }
            $saved = Invoke-OlkitAction 'Save-OlkitAttachment' @{ Id = $id; SaveTo = $SaveTo; Name = $Name }
            Write-OlkitResult $saved { param($v) (@('保存しました:') + @($v.saved | ForEach-Object { "- $_" })) -join "`n" }
        }
        'open' {
            $opened = Invoke-OlkitAction 'Open-OlkitItem' @{ Id = (Get-OlkitId 'open') }
            Write-OlkitResult $opened { param($v) "Outlook で開きました: $($v.subject)" }
        }
        'cal' {
            $start = if ($null -ne $sinceDate) { $sinceDate } else { [datetime]::Today }
            $query = $Rest -join ' '
            # 語で探すときは、期間を言われなければ先の予定まで広く見る
            $span = if ($Days -gt 0) { $Days } elseif ($query) { 90 } else { 1 }
            $end = if ($null -ne $untilDate) { $untilDate } else { $start.Date.AddDays($span) }
            $found = Invoke-OlkitAction 'Find-OlkitEvent' @{
                Since = $start; Until = $end; Who = $Who; Query = $query; Limit = (Get-OlkitLimit 200 1000); IncludeCanceled = [bool]$Canceled
            }
            if ($DayPlanner -and -not $Json) { Format-OlkitDayPlanner $found }
            else { Write-OlkitResult $found { param($v) Format-OlkitEventList $v } }
        }
        'next' {
            # 「次の予定」は今から先に始まるもの。期間は語の有無によらず広く見る（見つかった時点で読むのをやめる）
            $current = Get-OlkitNow
            $found = Invoke-OlkitAction 'Find-OlkitEvent' @{
                Since = $current; Until = $current.Date.AddDays($(if ($Days -gt 0) { $Days } else { 90 }))
                Who = $Who; Query = ($Rest -join ' '); Limit = (Get-OlkitLimit 1 50); Upcoming = $true
            }
            Write-OlkitResult $found { param($v) Format-OlkitNext $v }
        }
        'calendars' {
            $list = Invoke-OlkitAction 'Get-OlkitCalendarList' @{ Query = ($Rest -join ' ') }
            if ($list.error) { throw [OlkitError]::new($list.error) }
            Write-OlkitResult $list { param($v) Format-OlkitCalendarList $v }
        }
        'today' {
            $day = if ($null -ne $sinceDate) { $sinceDate.Date } else { [datetime]::Today }
            $today = Invoke-OlkitAction 'Get-OlkitToday' @{ Date = $day; FlaggedLimit = (Get-OlkitLimit 10 100) }
            $current = Get-OlkitNow
            Write-OlkitResult $today { param($v) Format-OlkitToday $v $current }
        }
        'who' {
            if ($Rest.Count -eq 0) { throw [OlkitError]::new('who には名前かメールアドレスを渡してください。') }
            $person = Invoke-OlkitAction 'Get-OlkitPerson' @{ Name = ($Rest -join ' ') }
            Write-OlkitResult $person { param($v) Format-OlkitPerson $v }
        }
        'busy' {
            $names = Get-OlkitNameList
            $busy = Invoke-OlkitAction 'Get-OlkitBusy' @{
                Names = $names; IncludeMe = ($names.Count -eq 0)
                Date = $(if ($null -ne $sinceDate) { $sinceDate } else { [datetime]::Today })
                Days = [Math]::Max(1, $Days); Interval = $Interval
            }
            Write-OlkitResult $busy { param($v) Format-OlkitBusy $v }
        }
        'free' {
            $names = Get-OlkitNameList
            if ($names.Count -eq 0 -and $NoMe) { throw [OlkitError]::new('free には相手の名前を渡してください。') }
            $free = Invoke-OlkitAction 'Find-OlkitFreeTime' @{
                Names = $names; Minutes = $Minutes
                Date = $(if ($null -ne $sinceDate) { $sinceDate } else { [datetime]::Today })
                Days = $(if ($Days -gt 0) { $Days } else { 5 })
                Between = $Between; SkipLunch = [bool]$SkipLunch; Weekends = [bool]$Weekends; NoMe = [bool]$NoMe
                AllowTentative = [bool]$AllowTentative; Limit = (Get-OlkitLimit 10 100); Now = (Get-OlkitNow)
            }
            Write-OlkitResult $free { param($v) Format-OlkitFree $v }
        }
        'rooms' {
            $names = Get-OlkitNameList
            $when = ConvertTo-OlkitDate $At 'At'
            if ($null -eq $when) {
                # 省いたら、次の 30 分の区切り
                $current = Get-OlkitNow
                $when = $current.Date.AddMinutes([Math]::Ceiling($current.TimeOfDay.TotalMinutes / 30) * 30)
            }
            $rooms = Invoke-OlkitAction 'Find-OlkitFreeRoom' @{ Names = $names; At = $when; Minutes = $Minutes }
            Write-OlkitResult $rooms { param($v) Format-OlkitRoom $v }
        }
        { $_ -in @('', 'help', '-h', '--help') } {
            $usage
        }
        default {
            throw [OlkitError]::new("知らないコマンドです: $Command`n$usage")
        }
    }
    exit 0
} catch {
    [Console]::Error.WriteLine("olkit: $($_.Exception.Message)")
    if ($_.Exception -is [OlkitTimeout]) {
        # 戻らない COM の呼び出しがスレッドに残るので、プロセスごと終える
        [Environment]::Exit(1)
    }
    exit 1
}
