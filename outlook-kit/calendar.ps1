# 予定を読む関数。core.ps1 から読み込む。

$script:OlkitCalendarFolderId = 9
$script:OlkitBusyText = @{ 0 = '空き'; 1 = '仮の予定'; 2 = '予定あり'; 3 = '外出中'; 4 = '別の場所で勤務' }

function ConvertTo-OlkitJetDate([datetime]$value) {
    # Items.Restrict の [Start] / [End] は手元の時刻で、Outlook と同じ地域の書式で読まれる
    return $value.ToString('g', [Globalization.CultureInfo]::CurrentCulture)
}

function ConvertFrom-OlkitEvent($item) {
    $private = [int]$item.Sensitivity -eq 2
    $busy = $script:OlkitBusyText[[int]$item.BusyStatus]
    if (-not $busy) { $busy = '不明' }
    return [pscustomobject]@{
        id        = [string]$item.EntryID
        subject   = [string]$item.Subject
        start     = ([datetime]$item.Start).ToString('yyyy-MM-dd HH:mm')
        end       = ([datetime]$item.End).ToString('yyyy-MM-dd HH:mm')
        allDay    = [bool]$item.AllDayEvent
        location  = [string]$item.Location
        busy      = $busy
        recurring = [bool]$item.IsRecurring
        private   = $private
    }
}

function Find-OlkitEvent {
    param(
        $Namespace,
        [Parameter(Mandatory)][datetime]$Since,
        [Parameter(Mandatory)][datetime]$Until,
        # 共有されている人・会議室の予定表。空なら自分
        [string]$Who,
        # 件名か場所に含む語（空ならすべて）。空白で区切ると AND、頭に - で除外
        [string]$Query,
        [ValidateRange(1, 1000)][int]$Limit = 200
    )
    if ($Until -le $Since) { throw [OlkitError]::new('期間の終わりが始まりより前です。') }
    $owner = '自分'
    if ($Who) {
        $recipient = Resolve-OlkitRecipient -Namespace $Namespace -Name $Who
        $owner = [string]$recipient.Name
        try {
            $folder = $Namespace.GetSharedDefaultFolder($recipient, $script:OlkitCalendarFolderId)
        } catch {
            throw [OlkitError]::new("$owner の予定表は開けません（共有されていないか、権限がありません）。空いているかどうかだけなら olkit busy で見られます。")
        }
    } else {
        $folder = $Namespace.GetDefaultFolder($script:OlkitCalendarFolderId)
    }
    # 繰り返しの予定は、並べる → 繰り返しを含める → 絞る の順でないと抜ける。
    # このときの Count は当てにならないので、GetFirst / GetNext でたどる。
    $items = $folder.Items
    $items.Sort('[Start]')
    $items.IncludeRecurrences = $true
    $found = $items.Restrict("[Start] < '$(ConvertTo-OlkitJetDate $Until)' AND [End] > '$(ConvertTo-OlkitJetDate $Since)'")
    $matcher = Get-OlkitMatcher $Query
    $events = New-Object System.Collections.Generic.List[object]
    $more = $false
    $item = $found.GetFirst()
    while ($null -ne $item) {
        if ([datetime]$item.Start -ge $Until) { break }
        # 繰り返しを含めた Restrict には語の条件を足せないので、ここで絞る
        $hit = Test-OlkitMatch $matcher (ConvertTo-OlkitSearchKey "$([string]$item.Subject)`t$([string]$item.Location)")
        if ($hit) {
            if ($events.Count -ge $Limit) { $more = $true; break }
            $events.Add((ConvertFrom-OlkitEvent $item))
        }
        $item = $found.GetNext()
    }
    return [pscustomobject]@{
        owner = $owner
        since = $Since.ToString('yyyy-MM-dd HH:mm')
        until = $Until.ToString('yyyy-MM-dd HH:mm')
        items = $events.ToArray()
        more  = $more
    }
}

function Get-OlkitToday {
    # 1 日の始まりに見るもの: その日の予定、フラグ付きのメール、受信トレイの未読の数
    param(
        $Namespace,
        [datetime]$Date = [datetime]::Today,
        [ValidateRange(1, 100)][int]$FlaggedLimit = 10
    )
    $day = $Date.Date
    $events = Find-OlkitEvent -Namespace $Namespace -Since $day -Until $day.AddDays(1)
    $flagged = Find-OlkitMail -Namespace $Namespace -Flagged -Limit $FlaggedLimit
    $inbox = $Namespace.GetDefaultFolder($script:OlkitFolderIds.inbox)
    return [pscustomobject]@{
        date        = $day.ToString('yyyy-MM-dd')
        events      = $events.items
        flagged     = $flagged.items
        flaggedMore = $flagged.more
        unread      = [int]$inbox.UnReadItemCount
    }
}
