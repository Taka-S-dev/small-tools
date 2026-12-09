# 人（アドレス帳）と空き具合を読む関数。core.ps1 から読み込む。

$script:OlkitSlotText = @{ '0' = '空き'; '1' = '仮の予定'; '2' = '予定あり'; '3' = '外出中'; '4' = '別の場所で勤務'; '?' = '不明' }

function Resolve-OlkitRecipient {
    param($Namespace, [Parameter(Mandatory)][string]$Name)
    $recipient = $Namespace.CreateRecipient($Name)
    $null = $recipient.Resolve()
    if (-not $recipient.Resolved) {
        throw [OlkitError]::new("「$Name」をアドレス帳で 1 人に決められません（見つからないか、候補が複数あります）。氏名を詳しくするか、メールアドレスで指定してください。")
    }
    return $recipient
}

function Get-OlkitPerson {
    # アドレス帳から、名前・メールアドレス・部署・電話などを引く
    param($Namespace, [Parameter(Mandatory)][string]$Name)
    $entry = (Resolve-OlkitRecipient -Namespace $Namespace -Name $Name).AddressEntry
    $user = $null
    try { $user = $entry.GetExchangeUser() } catch { $user = $null }
    if ($null -ne $user) {
        return [pscustomobject]@{
            name       = [string]$user.Name
            email      = [string]$user.PrimarySmtpAddress
            department = [string]$user.Department
            title      = [string]$user.JobTitle
            company    = [string]$user.CompanyName
            office     = [string]$user.OfficeLocation
            phone      = [string]$user.BusinessTelephoneNumber
            mobile     = [string]$user.MobileTelephoneNumber
        }
    }
    return [pscustomobject]@{
        name = [string]$entry.Name; email = [string]$entry.Address
        department = ''; title = ''; company = ''; office = ''; phone = ''; mobile = ''
    }
}

function Get-OlkitBusy {
    # 1 文字が Interval 分の枠。0 空き 1 仮 2 予定あり 3 外出中 4 別の場所で勤務、取れなかった枠は ?
    param(
        $Namespace,
        [string[]]$Names = @(),
        [datetime]$Date = [datetime]::Today,
        [ValidateRange(1, 31)][int]$Days = 1,
        [ValidateSet(15, 30, 60)][int]$Interval = 30,
        [switch]$IncludeMe
    )
    $base = $Date.Date
    $count = [int]($Days * 1440 / $Interval)
    $entries = New-Object System.Collections.Generic.List[object]
    if ($IncludeMe) { $entries.Add(@{ name = '自分'; entry = $Namespace.CurrentUser.AddressEntry }) }
    foreach ($n in $Names) {
        $r = Resolve-OlkitRecipient -Namespace $Namespace -Name $n
        $entries.Add(@{ name = [string]$r.Name; entry = $r.AddressEntry })
    }
    if ($entries.Count -eq 0) { throw [OlkitError]::new('誰の空き具合を見るか、名前を渡してください。') }
    $people = foreach ($e in $entries) {
        try {
            $slots = [string]$e.entry.GetFreeBusy($base, $Interval, $true)
        } catch {
            throw [OlkitError]::new("$($e.name) の空き具合を取れませんでした: $($_.Exception.Message)")
        }
        if ($slots.Length -ge $count) { $slots = $slots.Substring(0, $count) } else { $slots = $slots.PadRight($count, '?') }
        [pscustomobject]@{ name = $e.name; slots = $slots }
    }
    return [pscustomobject]@{
        start    = $base.ToString('yyyy-MM-dd')
        days     = $Days
        interval = $Interval
        people   = @($people)
    }
}

function Get-OlkitBusyRange {
    # 枠の文字列を「09:00-10:30 予定あり」のような範囲にまとめる（空きは出さない）
    param([string]$Slots, [datetime]$Base, [int]$Interval)
    $ranges = New-Object System.Collections.Generic.List[object]
    $i = 0
    while ($i -lt $Slots.Length) {
        $c = [string]$Slots[$i]
        if ($c -eq '0') { $i++; continue }
        $j = $i
        while ($j + 1 -lt $Slots.Length -and [string]$Slots[$j + 1] -eq $c) { $j++ }
        $ranges.Add([pscustomobject]@{
            start  = $Base.AddMinutes($i * $Interval)
            end    = $Base.AddMinutes(($j + 1) * $Interval)
            status = $script:OlkitSlotText[$c]
        })
        $i = $j + 1
    }
    return $ranges.ToArray()
}

function ConvertTo-OlkitTimeRange([string]$text, [string]$name) {
    if ($text -notmatch '^\s*(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})\s*$') {
        throw [OlkitError]::new("-$name は 09:00-18:00 の形で書いてください: $text")
    }
    $from = New-TimeSpan -Hours ([int]$Matches[1]) -Minutes ([int]$Matches[2])
    $to = New-TimeSpan -Hours ([int]$Matches[3]) -Minutes ([int]$Matches[4])
    if ($to -le $from -or $to.TotalHours -gt 24) { throw [OlkitError]::new("-$name の時間帯が正しくありません: $text") }
    return [pscustomobject]@{ start = $from; end = $to }
}

function Find-OlkitFreeRange {
    # 全員の枠が空いている時間を、つながった範囲にまとめて、Minutes 分以上のものを返す
    # Minutes は範囲を閉じる $close の中で読む
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Minutes')]
    param(
        [string[]]$Slots,
        [datetime]$Base,
        [int]$Interval,
        [int]$Minutes,
        [timespan]$DayStart,
        [timespan]$DayEnd,
        [object[]]$Exclude = @(),
        [Nullable[datetime]]$NotBefore,
        [switch]$Weekends,
        [switch]$AllowTentative,
        [int]$Limit = 10
    )
    $ok = if ($AllowTentative) { '01' } else { '0' }
    $n = ($Slots | Measure-Object -Property Length -Minimum).Minimum
    $ranges = New-Object System.Collections.Generic.List[object]
    $current = $null
    $close = {
        if ($null -ne $current -and ($current.end - $current.start).TotalMinutes -ge $Minutes) {
            $ranges.Add([pscustomobject]@{
                start   = $current.start
                end     = $current.end
                minutes = [int]($current.end - $current.start).TotalMinutes
            })
        }
    }
    for ($i = 0; $i -lt $n; $i++) {
        $t = $Base.AddMinutes($i * $Interval)
        $tEnd = $t.AddMinutes($Interval)
        $from = $t.TimeOfDay
        $to = $tEnd - $t.Date
        $free = $from -ge $DayStart -and $to -le $DayEnd
        if ($free -and -not $Weekends) { $free = $t.DayOfWeek -ne 'Saturday' -and $t.DayOfWeek -ne 'Sunday' }
        if ($free -and $null -ne $NotBefore) { $free = $t -ge $NotBefore }
        if ($free) {
            foreach ($x in $Exclude) { if ($from -lt $x.end -and $to -gt $x.start) { $free = $false; break } }
        }
        if ($free) {
            foreach ($s in $Slots) { if ($ok.IndexOf($s[$i]) -lt 0) { $free = $false; break } }
        }
        if ($free) {
            if ($null -ne $current -and $current.end -eq $t) { $current.end = $tEnd }
            else { . $close; $current = @{ start = $t; end = $tEnd } }
        } else {
            . $close
            $current = $null
        }
    }
    . $close
    return [pscustomobject]@{
        ranges = @($ranges | Select-Object -First $Limit)
        more   = $ranges.Count -gt $Limit
    }
}

function Find-OlkitFreeTime {
    # 自分と相手の全員が空いている時間を探す
    param(
        $Namespace,
        [string[]]$Names = @(),
        [ValidateRange(15, 1440)][int]$Minutes = 60,
        [datetime]$Date = [datetime]::Today,
        [ValidateRange(1, 31)][int]$Days = 5,
        [string]$Between = '09:00-18:00',
        [switch]$SkipLunch,
        [switch]$Weekends,
        [switch]$NoMe,
        [switch]$AllowTentative,
        [ValidateRange(1, 100)][int]$Limit = 10,
        # 今より前の枠は出さない。テストで差し替える
        [Nullable[datetime]]$Now = [datetime]::Now
    )
    $hours = ConvertTo-OlkitTimeRange $Between 'Between'
    $exclude = @()
    if ($SkipLunch) { $exclude += ConvertTo-OlkitTimeRange '12:00-13:00' 'SkipLunch' }
    $interval = if ($Minutes % 30 -eq 0) { 30 } else { 15 }
    $busy = Get-OlkitBusy -Namespace $Namespace -Names $Names -Date $Date -Days $Days -Interval $interval -IncludeMe:(-not $NoMe)
    $found = Find-OlkitFreeRange -Slots @($busy.people | ForEach-Object { $_.slots }) -Base $Date.Date -Interval $interval `
        -Minutes $Minutes -DayStart $hours.start -DayEnd $hours.end -Exclude $exclude -NotBefore $Now `
        -Weekends:$Weekends -AllowTentative:$AllowTentative -Limit $Limit
    $unknown = @($busy.people | Where-Object { $_.slots.Contains('?') } | ForEach-Object { $_.name })
    return [pscustomobject]@{
        people  = @($busy.people | ForEach-Object { $_.name })
        minutes = $Minutes
        between = $Between
        ranges  = @($found.ranges | ForEach-Object {
                [pscustomobject]@{ start = $_.start.ToString('yyyy-MM-dd HH:mm'); end = $_.end.ToString('yyyy-MM-dd HH:mm'); minutes = $_.minutes }
            })
        more    = $found.more
        unknown = $unknown
    }
}

function Find-OlkitFreeRoom {
    # 指定した時間に、どの部屋（や人）が空いているか。全員の空きではなく、1 つずつの空きを見る
    param(
        $Namespace,
        [string[]]$Names = @(),
        [Parameter(Mandatory)][datetime]$At,
        [ValidateRange(15, 1440)][int]$Minutes = 60
    )
    if ($Names.Count -eq 0) { throw [OlkitError]::new('会議室の名前を渡してください。') }
    $end = $At.AddMinutes($Minutes)
    $interval = if ($At.Minute % 30 -eq 0 -and $Minutes % 30 -eq 0) { 30 } else { 15 }
    $base = $At.Date
    $days = [int]($end.AddTicks(-1).Date - $base).TotalDays + 1
    $busy = Get-OlkitBusy -Namespace $Namespace -Names $Names -Date $base -Days $days -Interval $interval
    $first = [int][Math]::Floor(($At - $base).TotalMinutes / $interval)
    $last = [int][Math]::Ceiling(($end - $base).TotalMinutes / $interval) - 1
    $rooms = foreach ($person in $busy.people) {
        $part = $person.slots.Substring($first, $last - $first + 1)
        $state = if ($part -match '^0+$') { '空き' }
        elseif ($part.Contains('?')) { '不明' }
        else { (@($part.ToCharArray() | Where-Object { $_ -ne '0' } | Select-Object -Unique | ForEach-Object { $script:OlkitSlotText[[string]$_] }) -join '・') }
        [pscustomobject]@{ name = $person.name; free = $state -eq '空き'; status = $state }
    }
    $rooms = @($rooms | Sort-Object @{ Expression = { -not $_.free } }, name)
    return [pscustomobject]@{
        start   = $At.ToString('yyyy-MM-dd HH:mm')
        end     = $end.ToString('yyyy-MM-dd HH:mm')
        minutes = $Minutes
        free    = @($rooms | Where-Object { $_.free } | ForEach-Object { $_.name })
        rooms   = $rooms
    }
}
