# メールを読む関数。core.ps1 から読み込む。

$script:OlkitFolderIds = @{
    inbox   = 6
    sent    = 5
    drafts  = 16
    deleted = 3
}

# MAPI のプロパティ（DASL で名前のないもの）
$script:OlkitPropFlagStatus = 'http://schemas.microsoft.com/mapi/proptag/0x10900003'
$script:OlkitPropConversationTopic = 'http://schemas.microsoft.com/mapi/proptag/0x0070001F'

function ConvertTo-OlkitDaslText([string]$text) {
    # DASL の文字列は単引用符で囲むので、中の単引用符は重ねる
    return $text.Replace("'", "''")
}

function ConvertTo-OlkitDaslDate([datetime]$value) {
    # DASL の日時は UTC で比べ、書式は Outlook と同じ地域の設定で読まれる
    return $value.ToUniversalTime().ToString('g', [Globalization.CultureInfo]::CurrentCulture)
}

function Split-OlkitQuery([string]$Query) {
    # 空白（全角も）で区切った語は、すべて含むもの（AND）。頭に - を付けた語は、含むものを除く。
    # "..." で囲むと空白を含めて 1 語。
    $include = New-Object System.Collections.Generic.List[string]
    $exclude = New-Object System.Collections.Generic.List[string]
    if ($Query) {
        foreach ($m in [regex]::Matches($Query, '(-?)"([^"]+)"|(\S+)')) {
            if ($m.Groups[2].Success) {
                $word = $m.Groups[2].Value; $negative = $m.Groups[1].Value -eq '-'
            } else {
                $word = $m.Groups[3].Value; $negative = $word.StartsWith('-')
                if ($negative) { $word = $word.Substring(1) }
            }
            if (-not $word) { continue }
            if ($negative) { $exclude.Add($word) } else { $include.Add($word) }
        }
    }
    return [pscustomobject]@{ include = $include.ToArray(); exclude = $exclude.ToArray() }
}

function Get-OlkitTermCondition([string]$term, [switch]$Body) {
    # ci_phrasematch は語の区切りで当てるので、区切りのない日本語では取りこぼす。部分一致の like を使う。
    $q = ConvertTo-OlkitDaslText $term
    $subject = """urn:schemas:httpmail:subject"" like '%$q%'"
    if ($Body) { return "($subject OR ""urn:schemas:httpmail:textdescription"" like '%$q%')" }
    return $subject
}

function Get-OlkitMailFilter {
    param(
        [string]$Query,
        [string]$From,
        [Nullable[datetime]]$Since,
        [Nullable[datetime]]$Until,
        [switch]$Body,
        [switch]$Flagged,
        [switch]$Unread,
        [string]$Attachment
    )
    $parts = New-Object System.Collections.Generic.List[string]
    $terms = Split-OlkitQuery $Query
    foreach ($term in $terms.include) { $parts.Add((Get-OlkitTermCondition $term -Body:$Body)) }
    foreach ($term in $terms.exclude) { $parts.Add("NOT $(Get-OlkitTermCondition $term -Body:$Body)") }
    if ($From) {
        $parts.Add("""urn:schemas:httpmail:fromname"" like '%$(ConvertTo-OlkitDaslText $From)%'")
    }
    if ($null -ne $Since) {
        $parts.Add("""urn:schemas:httpmail:datereceived"" >= '$(ConvertTo-OlkitDaslDate $Since)'")
    }
    if ($null -ne $Until) {
        $parts.Add("""urn:schemas:httpmail:datereceived"" < '$(ConvertTo-OlkitDaslDate $Until)'")
    }
    if ($Unread) {
        $parts.Add('"urn:schemas:httpmail:read" = 0')
    }
    if ($Attachment) {
        $parts.Add("""urn:schemas:httpmail:attachmentfilename"" like '%$(ConvertTo-OlkitDaslText $Attachment)%'")
    }
    if ($Flagged) {
        # 2 = フラグ付き（完了にしたものは 1）
        $parts.Add("""$script:OlkitPropFlagStatus"" = 2")
    }
    if ($parts.Count -eq 0) { return $null }
    return '@SQL=' + ($parts -join ' AND ')
}

function Resolve-OlkitFolder {
    param($Namespace, [string]$Folder = 'inbox')
    $key = $Folder.ToLowerInvariant()
    if ($script:OlkitFolderIds.ContainsKey($key)) {
        return $Namespace.GetDefaultFolder($script:OlkitFolderIds[$key])
    }
    # それ以外は「受信トレイ/案件A」のような、受信トレイと同じメールボックスの中のパス
    $current = $Namespace.GetDefaultFolder($script:OlkitFolderIds.inbox).Parent
    foreach ($name in ($Folder -split '[\\/]' | Where-Object { $_ })) {
        $next = $null
        foreach ($child in $current.Folders) {
            if ($child.Name -eq $name) { $next = $child; break }
        }
        if ($null -eq $next) {
            throw [OlkitError]::new("フォルダが見つかりません: $Folder（「$name」がありません）")
        }
        $current = $next
    }
    return $current
}

function Get-OlkitTableBlock($table, [int]$Max = [int]::MaxValue) {
    # Table の行を 1000 行ずつまとめて読み、2 次元の配列のリストで返す。
    # 1 行ずつ読むと行と列の数だけ Outlook を呼ぶので、ヒットが多いと待ち時間がそのぶん延びる
    $blocks = New-Object System.Collections.Generic.List[object]
    $left = $Max
    while ($left -gt 0 -and -not $table.EndOfTable) {
        $rows = $table.GetArray([Math]::Min(1000, $left))
        $count = $rows.GetLength(0)
        if ($count -eq 0) { break }
        $blocks.Add($rows)
        $left -= $count
    }
    # 配列を返すと 1 つだけのときに中身がばらされるので、リストのまま返す
    return , $blocks
}

function Read-OlkitMailTable {
    # Table は中身を開かずに列だけ読むので速く、本文やアドレスのような許可の要る項目にも触れない
    param($Folder, [string]$Filter, [int]$Limit, [switch]$Ascending)
    $table = if ($Filter) { $Folder.GetTable($Filter) } else { $Folder.GetTable() }
    $table.Columns.RemoveAll()
    foreach ($c in 'EntryID', 'Subject', 'SenderName', 'ReceivedTime', 'UnRead') { $null = $table.Columns.Add($c) }
    $table.Sort('[ReceivedTime]', (-not $Ascending))
    $name = [string]$Folder.Name
    $items = New-Object System.Collections.Generic.List[object]
    $more = $false
    # 上限より 1 行多く読んで、ほかにもあるかを知る
    foreach ($rows in (Get-OlkitTableBlock $table ($Limit + 1))) {
        for ($i = 0; $i -lt $rows.GetLength(0); $i++) {
            if ($items.Count -ge $Limit) { $more = $true; break }
            # 2 次元の配列の添字は、ハッシュテーブルの中では書けないので先に取り出す
            $id = [string]$rows[$i, 0]
            $subject = [string]$rows[$i, 1]
            $from = [string]$rows[$i, 2]
            $received = ([datetime]$rows[$i, 3]).ToString('yyyy-MM-dd HH:mm')
            $unread = [bool]$rows[$i, 4]
            $items.Add([pscustomobject]@{ id = $id; subject = $subject; from = $from; received = $received; unread = $unread; folder = $name })
        }
    }
    return [pscustomobject]@{ items = $items.ToArray(); more = $more }
}

function ConvertFrom-OlkitMailRow($row, [string]$folderName = '') {
    return [pscustomobject]@{
        id       = [string]$row.Item('EntryID')
        subject  = [string]$row.Item('Subject')
        from     = [string]$row.Item('SenderName')
        received = ([datetime]$row.Item('ReceivedTime')).ToString('yyyy-MM-dd HH:mm')
        unread   = [bool]$row.Item('UnRead')
        folder   = $folderName
    }
}

function Get-OlkitMailFolderList {
    # 受信トレイと同じメールボックスの中の、メールのフォルダをすべて（予定表や連絡先は除く）
    param($Namespace, [int]$Max = 500)
    $found = New-Object System.Collections.Generic.List[object]
    $stack = New-Object System.Collections.Stack
    $rootFolder = $Namespace.GetDefaultFolder($script:OlkitFolderIds.inbox).Parent
    foreach ($child in $rootFolder.Folders) { $stack.Push($child) }
    while ($stack.Count -gt 0 -and $found.Count -lt $Max) {
        $f = $stack.Pop()
        # 0 = メールのフォルダ
        if ([int]$f.DefaultItemType -ne 0) { continue }
        $found.Add($f)
        foreach ($child in $f.Folders) { $stack.Push($child) }
    }
    return $found.ToArray()
}

function Find-OlkitMail {
    param(
        $Namespace,
        [string]$Query,
        [string]$From,
        [Nullable[datetime]]$Since,
        [Nullable[datetime]]$Until,
        [string]$Folder = 'inbox',
        [switch]$Body,
        [switch]$Flagged,
        [switch]$Unread,
        [string]$Attachment,
        [ValidateRange(1, 500)][int]$Limit = 20
    )
    $filter = Get-OlkitMailFilter -Query $Query -From $From -Since $Since -Until $Until -Body:$Body -Flagged:$Flagged `
        -Unread:$Unread -Attachment $Attachment
    if ($Folder -eq 'all') {
        # フォルダごとに新しい順で Limit + 1 件まで読み、まとめて並べ直す
        $all = New-Object System.Collections.Generic.List[object]
        $more = $false
        foreach ($f in (Get-OlkitMailFolderList -Namespace $Namespace)) {
            $read = Read-OlkitMailTable -Folder $f -Filter $filter -Limit $Limit
            if ($read.more) { $more = $true }
            foreach ($i in $read.items) { $all.Add($i) }
        }
        # フォルダが多いと数千件になるので、パイプラインを使わずに重複を除いて新しい順に並べる
        $seen = New-Object 'System.Collections.Generic.HashSet[string]'
        $unique = New-Object System.Collections.Generic.List[object]
        foreach ($i in $all) { if ($seen.Add($i.id)) { $unique.Add($i) } }
        $sorted = $unique.ToArray()
        $keys = [string[]]@(foreach ($i in $sorted) { $i.received })
        # [Array] と書かないと PowerShell は並べ替えない別の Sort を選ぶ
        [Array]::Sort([Array]$keys, [Array]$sorted, [StringComparer]::Ordinal)
        [Array]::Reverse($sorted)
        if ($sorted.Count -gt $Limit) { $more = $true; $sorted = $sorted[0..($Limit - 1)] }
        return [pscustomobject]@{ folder = 'すべてのフォルダ'; items = $sorted; more = $more }
    }
    $target = Resolve-OlkitFolder -Namespace $Namespace -Folder $Folder
    $read = Read-OlkitMailTable -Folder $target -Filter $filter -Limit $Limit
    return [pscustomobject]@{
        folder = [string]$target.Name
        items  = $read.items
        more   = $read.more
    }
}

function Get-OlkitItem($Namespace, [string]$Id) {
    try {
        return $Namespace.GetItemFromID($Id)
    } catch {
        throw [OlkitError]::new("見つかりません: $Id（id は mail・cal の一覧に出るもの）")
    }
}

function Get-OlkitMail {
    param(
        $Namespace,
        [Parameter(Mandatory)][string]$Id,
        [ValidateRange(100, 1000000)][int]$MaxChars = 15000
    )
    return ConvertTo-OlkitMailDetail -Item (Get-OlkitItem $Namespace $Id) -Id $Id -MaxChars $MaxChars
}

function Get-OlkitEntry {
    # show の中身。予定は予定の形で、それ以外はメールとして読む
    param(
        $Namespace,
        [Parameter(Mandatory)][string]$Id,
        [ValidateRange(100, 1000000)][int]$MaxChars = 15000
    )
    $item = Get-OlkitItem $Namespace $Id
    if ([string]$item.MessageClass -like 'IPM.Appointment*') { return ConvertTo-OlkitEventDetail -Namespace $Namespace -Item $item -Id $Id -MaxChars $MaxChars }
    return ConvertTo-OlkitMailDetail -Item $item -Id $Id -MaxChars $MaxChars
}

function ConvertTo-OlkitMailDetail($item, [string]$Id, [int]$MaxChars) {
    # 本文と宛先は、環境によって Outlook が許可を求める項目。show で 1 件ずつだけ読む。
    $text = [string]$item.Body
    $truncated = $text.Length -gt $MaxChars
    if ($truncated) { $text = $text.Substring(0, $MaxChars) }
    $attachments = @(foreach ($a in $item.Attachments) { [string]$a.FileName })
    return [pscustomobject]@{
        kind        = 'mail'
        id          = $Id
        subject     = [string]$item.Subject
        from        = [string]$item.SenderName
        to          = [string]$item.To
        cc          = [string]$item.CC
        received    = ([datetime]$item.ReceivedTime).ToString('yyyy-MM-dd HH:mm')
        attachments = $attachments
        body        = $text
        truncated   = $truncated
    }
}

function Get-OlkitThread {
    # 同じ会話のメールを古い順に並べる。受信トレイと送信済みをまたぐ。
    param(
        $Namespace,
        [Parameter(Mandatory)][string]$Id,
        [ValidateRange(1, 500)][int]$Limit = 50
    )
    $item = Get-OlkitItem $Namespace $Id
    $items = New-Object System.Collections.Generic.List[object]
    $conversation = $null
    try { $conversation = $item.GetConversation() } catch { $conversation = $null }
    if ($null -ne $conversation) {
        $table = $conversation.GetTable()
        foreach ($c in 'SenderName', 'ReceivedTime', 'UnRead') { $null = $table.Columns.Add($c) }
        while (-not $table.EndOfTable) { $items.Add((ConvertFrom-OlkitMailRow $table.GetNextRow())) }
    } else {
        # 会話の情報を持たないメールボックスでは、件名から Re: などを除いた「話題」で探す
        $topic = ConvertTo-OlkitDaslText ([string]$item.ConversationTopic)
        $filter = "@SQL=""$script:OlkitPropConversationTopic"" = '$topic'"
        foreach ($key in 'inbox', 'sent') {
            $read = Read-OlkitMailTable -Folder (Resolve-OlkitFolder -Namespace $Namespace -Folder $key) -Filter $filter -Limit 500
            foreach ($m in $read.items) { $items.Add($m) }
        }
    }
    $sorted = @($items | Sort-Object received, id -Unique)
    $more = $sorted.Count -gt $Limit
    if ($more) { $sorted = @($sorted | Select-Object -Last $Limit) }
    return [pscustomobject]@{
        topic = [string]$item.ConversationTopic
        items = @($sorted | ForEach-Object { $_ | Add-Member -NotePropertyName current -NotePropertyValue ($_.id -eq $Id) -PassThru })
        more  = $more
    }
}

function Get-OlkitSafeFileName([string]$name) {
    $invalid = [IO.Path]::GetInvalidFileNameChars()
    $clean = -join ($name.ToCharArray() | ForEach-Object { if ($invalid -contains $_) { '_' } else { $_ } })
    $clean = $clean.Trim().TrimEnd('.')
    if (-not $clean) { $clean = 'attachment' }
    return $clean
}

function Save-OlkitAttachment {
    # 添付を指定のフォルダに保存する。同じ名前のファイルがあれば上書きせず「 (2)」を付ける。
    param(
        $Namespace,
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][string]$SaveTo,
        [string]$Name
    )
    if (-not (Test-Path -LiteralPath $SaveTo -PathType Container)) {
        throw [OlkitError]::new("保存先のフォルダがありません: $SaveTo")
    }
    $item = Get-OlkitItem $Namespace $Id
    $saved = New-Object System.Collections.Generic.List[string]
    foreach ($a in $item.Attachments) {
        $fileName = [string]$a.FileName
        if (-not $fileName) { $fileName = [string]$a.DisplayName }
        if ($Name -and $fileName -notlike $Name) { continue }
        $safe = Get-OlkitSafeFileName $fileName
        $base = [IO.Path]::GetFileNameWithoutExtension($safe)
        $ext = [IO.Path]::GetExtension($safe)
        $path = Join-Path $SaveTo $safe
        $n = 2
        while (Test-Path -LiteralPath $path) {
            $path = Join-Path $SaveTo "$base ($n)$ext"
            $n++
        }
        $a.SaveAsFile($path)
        $saved.Add($path)
    }
    if ($saved.Count -eq 0) {
        $what = if ($Name) { "「$Name」に合う添付" } else { '添付' }
        throw [OlkitError]::new("$what がありません。")
    }
    return [pscustomobject]@{ id = $Id; saved = $saved.ToArray() }
}

function Open-OlkitItem {
    # Outlook の画面でメールや予定を開く（人が続きを操作するため）
    param($Namespace, [Parameter(Mandatory)][string]$Id)
    $item = Get-OlkitItem $Namespace $Id
    $item.Display()
    return [pscustomobject]@{ id = $Id; subject = [string]$item.Subject; opened = $true }
}

function Find-OlkitAwaitingReply {
    # 送ったのに返事が来ていないメール。同じ話題（件名から Re: などを除いたもの）で、
    # 最後に送ったあとに受け取ったメールがなければ、返事待ちとみなす。
    param(
        $Namespace,
        [Nullable[datetime]]$Since,
        [ValidateRange(1, 365)][int]$Days = 14,
        [ValidateRange(0, 365)][int]$MinDays = 0,
        # 返事を探すフォルダ。inbox か all
        [string]$Folder = 'inbox',
        [ValidateRange(1, 500)][int]$Limit = 20,
        [Nullable[datetime]]$Now = [datetime]::Now
    )
    $start = if ($null -ne $Since) { $Since } else { $Now.Date.AddDays(-$Days) }
    $filter = '@SQL=' + """urn:schemas:httpmail:datereceived"" >= '$(ConvertTo-OlkitDaslDate $start)'"
    $columns = @('EntryID', 'Subject', 'ReceivedTime', 'MessageClass', $script:OlkitPropConversationTopic)

    $latestSent = @{}
    $table = (Resolve-OlkitFolder -Namespace $Namespace -Folder 'sent').GetTable($filter)
    $table.Columns.RemoveAll()
    foreach ($c in $columns) { $null = $table.Columns.Add($c) }
    # 列は columns の順: 0 EntryID, 1 Subject, 2 ReceivedTime, 3 MessageClass, 4 話題
    foreach ($rows in (Get-OlkitTableBlock $table)) {
        for ($i = 0; $i -lt $rows.GetLength(0); $i++) {
            # 会議の返答や開封通知は除く
            if (-not ([string]$rows[$i, 3]).StartsWith('IPM.Note')) { continue }
            $topic = [string]$rows[$i, 4]
            $sent = [datetime]$rows[$i, 2]
            if (-not $latestSent.ContainsKey($topic) -or $latestSent[$topic].sent -lt $sent) {
                $latestSent[$topic] = [pscustomobject]@{ id = [string]$rows[$i, 0]; subject = [string]$rows[$i, 1]; sent = $sent }
            }
        }
    }

    $lastReceived = @{}
    $replyFolders = if ($Folder -eq 'all') {
        @(Get-OlkitMailFolderList -Namespace $Namespace | Where-Object { $_.Name -ne (Resolve-OlkitFolder -Namespace $Namespace -Folder 'sent').Name })
    } else { @(Resolve-OlkitFolder -Namespace $Namespace -Folder $Folder) }
    foreach ($f in $replyFolders) {
        $table = $f.GetTable($filter)
        $table.Columns.RemoveAll()
        foreach ($c in $columns) { $null = $table.Columns.Add($c) }
        foreach ($rows in (Get-OlkitTableBlock $table)) {
            for ($i = 0; $i -lt $rows.GetLength(0); $i++) {
                $topic = [string]$rows[$i, 4]
                $received = [datetime]$rows[$i, 2]
                if (-not $lastReceived.ContainsKey($topic) -or $lastReceived[$topic] -lt $received) { $lastReceived[$topic] = $received }
            }
        }
    }

    $waiting = New-Object System.Collections.Generic.List[object]
    foreach ($pair in $latestSent.GetEnumerator()) {
        $s = $pair.Value
        if ($lastReceived.ContainsKey($pair.Key) -and $lastReceived[$pair.Key] -gt $s.sent) { continue }
        $daysWaited = [int][Math]::Floor(($Now - $s.sent).TotalDays)
        if ($daysWaited -lt $MinDays) { continue }
        $waiting.Add([pscustomobject]@{ id = $s.id; subject = $s.subject; sent = $s.sent; days = $daysWaited })
    }
    $sorted = @($waiting | Sort-Object sent)
    $more = $sorted.Count -gt $Limit
    if ($more) { $sorted = @($sorted | Select-Object -First $Limit) }
    return [pscustomobject]@{
        since = $start.ToString('yyyy-MM-dd')
        items = @($sorted | ForEach-Object { [pscustomobject]@{ id = $_.id; subject = $_.subject; sent = $_.sent.ToString('yyyy-MM-dd HH:mm'); days = $_.days } })
        more  = $more
    }
}

function ConvertTo-OlkitSearchKey([string]$text) {
    # 全角・半角や大文字・小文字の違いで外れないよう、そろえてから比べる
    if (-not $text) { return '' }
    return $text.Normalize([Text.NormalizationForm]::FormKC).ToLowerInvariant()
}

function Get-OlkitMailIndex {
    # 絞り込み用に、メールの件名・差出人・日時・フォルダだけを一度に読む。本文は読まない。
    # GetArray でまとめて読むので、1 行ずつ読むより COM の呼び出しがずっと少ない。
    param(
        $Namespace,
        [ValidateRange(1, 3650)][int]$Days = 90,
        [string]$Folder = 'all',
        [ValidateRange(1, 200000)][int]$Max = 30000,
        [Nullable[datetime]]$Now = [datetime]::Now
    )
    $since = $Now.Date.AddDays(-$Days)
    $filter = '@SQL=' + """urn:schemas:httpmail:datereceived"" >= '$(ConvertTo-OlkitDaslDate $since)'"
    # if の結果は 1 つだと配列でなくなるので、外側で配列にする
    $folders = @(if ($Folder -eq 'all') { Get-OlkitMailFolderList -Namespace $Namespace } else { Resolve-OlkitFolder -Namespace $Namespace -Folder $Folder })
    $items = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    $more = $false
    foreach ($f in $folders) {
        $name = [string]$f.Name
        $table = $f.GetTable($filter)
        $table.Columns.RemoveAll()
        foreach ($c in 'EntryID', 'Subject', 'SenderName', 'ReceivedTime', 'UnRead') { $null = $table.Columns.Add($c) }
        while (-not $table.EndOfTable) {
            if ($items.Count -ge $Max) { $more = $true; break }
            $rows = $table.GetArray([Math]::Min(1000, $Max - $items.Count))
            for ($i = 0; $i -lt $rows.GetLength(0); $i++) {
                # 2 次元の配列の添字は、ハッシュテーブルの中では書けないので先に取り出す
                $id = [string]$rows[$i, 0]
                $subject = [string]$rows[$i, 1]
                $from = [string]$rows[$i, 2]
                $received = ([datetime]$rows[$i, 3]).ToString('yyyy-MM-dd HH:mm')
                $unread = [bool]$rows[$i, 4]
                if (-not $seen.Add($id)) { continue }
                $items.Add([pscustomobject]@{
                    id       = $id
                    subject  = $subject
                    from     = $from
                    received = $received
                    unread   = $unread
                    folder   = $name
                    key      = ConvertTo-OlkitSearchKey "$subject`t$from`t$name"
                })
            }
        }
        if ($more) { break }
    }
    return [pscustomobject]@{
        since   = $since.ToString('yyyy-MM-dd')
        folders = $folders.Count
        items   = @($items | Sort-Object received -Descending)
        more    = $more
    }
}

function Get-OlkitMatcher([string]$Text) {
    # 語を、そろえた形（全角・半角、大文字・小文字）の「含む」「含まない」に分ける。空なら $null
    $terms = Split-OlkitQuery $Text
    $include = @($terms.include | ForEach-Object { ConvertTo-OlkitSearchKey $_ })
    $exclude = @($terms.exclude | ForEach-Object { ConvertTo-OlkitSearchKey $_ })
    if ($include.Count -eq 0 -and $exclude.Count -eq 0) { return $null }
    return [pscustomobject]@{ include = $include; exclude = $exclude }
}

function Test-OlkitMatch($Matcher, [string]$Key) {
    # Key は ConvertTo-OlkitSearchKey でそろえたもの
    if ($null -eq $Matcher) { return $true }
    foreach ($t in $Matcher.include) { if ($Key.IndexOf($t, [StringComparison]::Ordinal) -lt 0) { return $false } }
    foreach ($t in $Matcher.exclude) { if ($Key.IndexOf($t, [StringComparison]::Ordinal) -ge 0) { return $false } }
    return $true
}

function Select-OlkitMailMatch {
    # 読み込んだ一覧を、件名・差出人・フォルダで絞る（AND と除外）。打つたびに呼ぶので Outlook には触れない
    param([object[]]$Items, [string]$Text)
    $matcher = Get-OlkitMatcher $Text
    if ($null -eq $matcher) { return , @($Items) }
    # 打つたびに何万件も回すので、関数を呼ばずにここで比べる
    $include = $matcher.include
    $exclude = $matcher.exclude
    $hits = New-Object System.Collections.Generic.List[object]
    foreach ($item in $Items) {
        $key = $item.key
        $ok = $true
        foreach ($t in $include) { if ($key.IndexOf($t, [StringComparison]::Ordinal) -lt 0) { $ok = $false; break } }
        if ($ok) { foreach ($t in $exclude) { if ($key.IndexOf($t, [StringComparison]::Ordinal) -ge 0) { $ok = $false; break } } }
        if ($ok) { $hits.Add($item) }
    }
    return , $hits.ToArray()
}
