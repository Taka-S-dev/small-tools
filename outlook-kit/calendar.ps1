# 予定を読む関数。core.ps1 から読み込む。

$script:OlkitCalendarFolderId = 9
$script:OlkitBusyText = @{ 0 = '空き'; 1 = '仮の予定'; 2 = '予定あり'; 3 = '外出中'; 4 = '別の場所で勤務' }

function ConvertTo-OlkitJetDate([datetime]$value) {
    # Items.Restrict の [Start] / [End] は手元の時刻で、Outlook と同じ地域の書式で読まれる
    return $value.ToString('g', [Globalization.CultureInfo]::CurrentCulture)
}

function Get-OlkitResponse($item, $status = $null) {
    # 予定表の持ち主の会議での立場。MeetingStatus は 1 が主催、3 が受け取った会議。会議でない予定は空。
    # status に MeetingStatus を読んであれば、読み直さない
    if ($null -eq $status) { $status = [int]$item.MeetingStatus }
    switch ($status) {
        1 { return '主催' }
        3 {
            switch ([int]$item.ResponseStatus) {
                2 { return '仮承諾' }
                3 { return '承諾' }
                4 { return '辞退' }
                default { return '未返信' }
            }
        }
    }
    return ''
}

function Test-OlkitCanceled([int]$Status) {
    # MeetingStatus の 5 は主催者として中止した会議、7 は中止の知らせを受け取った会議
    return $Status -in 5, 7
}

function ConvertFrom-OlkitEvent($item, [hashtable]$Known = @{}) {
    # 項目を読むたびに Outlook を呼ぶので、1 回ずつだけ読む。Known に読んであるもの（Start・Subject・Location・MeetingStatus）は使い回す
    $start = if ($Known.ContainsKey('Start')) { $Known.Start } else { [datetime]$item.Start }
    $subject = if ($Known.ContainsKey('Subject')) { $Known.Subject } else { [string]$item.Subject }
    $location = if ($Known.ContainsKey('Location')) { $Known.Location } else { [string]$item.Location }
    $status = if ($Known.ContainsKey('MeetingStatus')) { $Known.MeetingStatus } else { [int]$item.MeetingStatus }
    $busy = $script:OlkitBusyText[[int]$item.BusyStatus]
    if (-not $busy) { $busy = '不明' }
    return [pscustomobject]@{
        id        = [string]$item.EntryID
        subject   = $subject
        start     = $start.ToString('yyyy-MM-dd HH:mm')
        end       = ([datetime]$item.End).ToString('yyyy-MM-dd HH:mm')
        allDay    = [bool]$item.AllDayEvent
        location  = $location
        busy      = $busy
        recurring = [bool]$item.IsRecurring
        private   = [int]$item.Sensitivity -eq 2
        response  = Get-OlkitResponse $item $status
        canceled  = Test-OlkitCanceled $status
        overlaps  = $false
    }
}

function Get-OlkitOverlap($events) {
    # ほかの予定と時間が重なる予定を返す。終日・空き・辞退・中止の予定は、出る予定とぶつからないので数えない
    $timed = @($events | Where-Object { -not $_.allDay -and $_.busy -ne '空き' -and $_.response -ne '辞退' -and -not $_.canceled })
    $hit = New-Object 'bool[]' $timed.Count
    for ($i = 0; $i -lt $timed.Count; $i++) {
        $end = [datetime]$timed[$i].end
        for ($j = $i + 1; $j -lt $timed.Count; $j++) {
            # 開始で並んでいるので、この予定の終わり以降に始まるものから先は重ならない
            if ([datetime]$timed[$j].start -ge $end) { break }
            $hit[$i] = $true
            $hit[$j] = $true
        }
    }
    return , @(for ($i = 0; $i -lt $timed.Count; $i++) { if ($hit[$i]) { $timed[$i] } })
}

function Get-OlkitNavigationCalendar($Namespace, $Skipped) {
    # Outlook の予定表の左側に追加してある予定表（人・会議室・部署のグループ）を、グループの順にたどる。
    # 予定表を開くのは選ばれたときだけにする（共有の予定表を開くと、読み込みに時間がかかることがある）。
    # 名前を読めない予定表があっても、ほかの予定表は出す。読めなかったもののグループ名を Skipped（リスト）に足す
    $app = $Namespace.Application
    $explorer = $app.ActiveExplorer()
    # Outlook の画面が開いていなくても、見えない画面を作れば一覧を読める
    if ($null -eq $explorer) { $explorer = $Namespace.GetDefaultFolder($script:OlkitCalendarFolderId).GetExplorer() }
    # 1 は予定表のモジュール（olModuleCalendar）
    $module = $explorer.NavigationPane.Modules.GetNavigationModule(1)
    foreach ($group in $module.NavigationGroups) {
        $groupName = try { [string]$group.Name } catch { '（名前を読めないグループ）' }
        # GroupType の 5 は Outlook が作る会議室のグループ（olRoomsGroup）
        $room = try { [int]$group.GroupType -eq 5 } catch { $false }
        try {
            foreach ($navFolder in $group.NavigationFolders) {
                # 読めないときに、投げずに空の名前が返ることもある。どちらも候補にならないので飛ばす
                $name = try { [string]$navFolder.DisplayName } catch { '' }
                if (-not $name.Trim()) {
                    if ($null -ne $Skipped) { $Skipped.Add($groupName) }
                    continue
                }
                [pscustomobject]@{ group = $groupName; name = $name; room = $room; navFolder = $navFolder }
            }
        } catch {
            # グループの中をたどれなくなったら、そのグループの残りだけをあきらめる
            if ($null -ne $Skipped) { $Skipped.Add($groupName) }
        }
    }
}

function Get-OlkitCalendarList {
    # 追加してある予定表の一覧。語を渡すと、グループ名と名前で絞る（空白で AND、頭に - で除外、途中の文字でも当たる）。
    # 読めなかったときは投げずに error に理由を入れる（画面では候補が出ないだけにする）。
    # skipped は、名前を読めずに飛ばした予定表のグループ名（1 件ごとに 1 つ）
    param($Namespace, [string]$Query)
    $skipped = New-Object System.Collections.Generic.List[string]
    try {
        $all = @(Get-OlkitNavigationCalendar $Namespace $skipped)
    } catch {
        return [pscustomobject]@{ items = @(); skipped = @(); error = "Outlook の予定表の一覧を読めませんでした: $($_.Exception.Message)" }
    }
    $matcher = Get-OlkitMatcher $Query
    $items = @(foreach ($c in $all) {
            if (Test-OlkitMatch $matcher (ConvertTo-OlkitSearchKey "$($c.group)`t$($c.name)")) {
                [pscustomobject]@{ group = $c.group; name = $c.name; key = "$($c.group) / $($c.name)"; room = $c.room }
            }
        })
    return [pscustomobject]@{ items = $items; skipped = @($skipped); error = '' }
}

function Find-OlkitNavigationFolder($Namespace, [string]$Who) {
    # 追加してある予定表から、「グループ / 名前」か名前がそのまま同じものを探す。読めなければ $null（アドレス帳で引く）
    try {
        $all = @(Get-OlkitNavigationCalendar $Namespace)
    } catch {
        return $null
    }
    # 空白の有無では外さない（「営業部/佐藤 太郎」も「営業部 / 佐藤太郎」も同じ）
    $squash = { param($text) (ConvertTo-OlkitSearchKey $text) -replace '\s+', '' }
    $target = & $squash $Who
    foreach ($c in $all) {
        if ((& $squash "$($c.group)/$($c.name)") -eq $target) { return $c }
    }
    foreach ($c in $all) {
        if ((& $squash $c.name) -eq $target) { return $c }
    }
    return $null
}

function Find-OlkitEvent {
    param(
        $Namespace,
        [Parameter(Mandatory)][datetime]$Since,
        [Parameter(Mandatory)][datetime]$Until,
        # 見る予定表。空なら自分。Outlook に追加してある予定表の名前（「グループ / 名前」でも）か、アドレス帳で 1 人に決まる名前
        [string]$Who,
        # 件名か場所に含む語（空ならすべて）。空白で区切ると AND、頭に - で除外
        [string]$Query,
        [ValidateRange(1, 1000)][int]$Limit = 200,
        # 中止された会議も出す（既定では除く）
        [switch]$IncludeCanceled,
        # これから始まる予定だけ: Since より前に始まったもの・終日・辞退したものを除く
        [switch]$Upcoming
    )
    if ($Until -le $Since) { throw [OlkitError]::new('期間の終わりが始まりより前です。') }
    $owner = '自分'
    $mine = $true
    $navigation = if ($Who) { Find-OlkitNavigationFolder $Namespace $Who } else { $null }
    if ($null -ne $navigation) {
        $owner = $navigation.name
        try {
            $folder = $navigation.navFolder.Folder
        } catch {
            throw [OlkitError]::new("$owner の予定表は開けません（共有が外されたか、権限がありません）。空いているかどうかだけなら olkit busy で見られます。")
        }
        # 「マイ予定表」に足した自分の予定表もある。自分のメールボックスのものなら、非公開の予定も隠さない
        $mine = [string]$folder.StoreID -eq [string]$Namespace.GetDefaultFolder($script:OlkitCalendarFolderId).StoreID
    } elseif ($Who) {
        $mine = $false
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
        # 予定 1 件ごとに Outlook を呼ぶので、同じ項目は 1 回だけ読んで使い回す
        $known = @{ Start = [datetime]$item.Start }
        if ($known.Start -ge $Until) { break }
        $known.Subject = [string]$item.Subject
        $known.Location = [string]$item.Location
        # 繰り返しを含めた Restrict には語の条件を足せないので、ここで絞る
        $hit = Test-OlkitMatch $matcher (ConvertTo-OlkitSearchKey "$($known.Subject)`t$($known.Location)")
        if ($hit) { $known.MeetingStatus = [int]$item.MeetingStatus }
        if ($hit -and -not $IncludeCanceled) { $hit = -not (Test-OlkitCanceled $known.MeetingStatus) }
        if ($hit -and $Upcoming) {
            $hit = $known.Start -ge $Since -and -not [bool]$item.AllDayEvent -and (Get-OlkitResponse $item $known.MeetingStatus) -ne '辞退'
        }
        if ($hit) {
            if ($events.Count -ge $Limit) { $more = $true; break }
            $events.Add((ConvertFrom-OlkitEvent $item $known))
        }
        $item = $found.GetNext()
    }
    foreach ($e in (Get-OlkitOverlap $events)) { $e.overlaps = $true }
    return [pscustomobject]@{
        owner = $owner
        mine  = $mine
        since = $Since.ToString('yyyy-MM-dd HH:mm')
        until = $Until.ToString('yyyy-MM-dd HH:mm')
        items = $events.ToArray()
        more  = $more
    }
}

function Test-OlkitOwnCalendarItem($Namespace, $item) {
    # 自分のメールボックスの予定か。共有されている他人の予定表のものは別の置き場所にある
    try {
        return [string]$item.Parent.StoreID -eq [string]$Namespace.GetDefaultFolder($script:OlkitCalendarFolderId).StoreID
    } catch {
        return $false
    }
}

function ConvertTo-OlkitEventDetail($Namespace, $item, [string]$Id, [int]$MaxChars) {
    # show で予定を 1 件読む。他人の非公開の予定は、時間のほかは出さない
    $summary = ConvertFrom-OlkitEvent $item
    $hidden = $summary.private -and -not (Test-OlkitOwnCalendarItem $Namespace $item)
    $text = ''; $organizer = ''; $required = ''; $optional = ''; $attachments = @()
    if (-not $hidden) {
        # 本文と出席者は、環境によって Outlook が許可を求める項目。show で 1 件ずつだけ読む
        $text = [string]$item.Body
        $organizer = [string]$item.Organizer
        $required = [string]$item.RequiredAttendees
        $optional = [string]$item.OptionalAttendees
        $attachments = @(foreach ($a in $item.Attachments) { [string]$a.FileName })
    }
    $truncated = $text.Length -gt $MaxChars
    if ($truncated) { $text = $text.Substring(0, $MaxChars) }
    return [pscustomobject]@{
        kind        = 'event'
        id          = $Id
        subject     = $(if ($hidden) { '（非公開）' } else { $summary.subject })
        start       = $summary.start
        end         = $summary.end
        allDay      = $summary.allDay
        location    = $(if ($hidden) { '' } else { $summary.location })
        busy        = $summary.busy
        recurring   = $summary.recurring
        response    = $summary.response
        canceled    = $summary.canceled
        organizer   = $organizer
        required    = $required
        optional    = $optional
        attachments = $attachments
        body        = $text
        truncated   = $truncated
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
