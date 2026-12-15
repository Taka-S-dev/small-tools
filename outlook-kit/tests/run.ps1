# Outlook なしで流すテスト。COM と同じ形の偽物を作り、メール・予定・空き時間の条件・並び・上限・出力・終わり方を確かめる。
# 本物の Outlook での確認は README の「手元で確かめる」を参照。

# 偽物を作る関数は何も書き換えず、呼び出しは短く書きたいので、この 2 つの規則は外す
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPositionalParameters', '')]
# 偽物のメソッドは、本物と同じ引数の形を持つだけで、使わない引数がある
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '')]
param()

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$cli = Join-Path $root 'cli.ps1'
. (Join-Path $root 'core.ps1')

$script:passed = 0
function Assert([bool]$condition, [string]$name) {
    if (-not $condition) { throw "FAIL: $name" }
    $script:passed++
    Write-Output "PASS: $name"
}

# ---- 偽物の Outlook ----
function New-FakeRow([hashtable]$values) {
    $row = [pscustomobject]@{ Values = $values }
    $row | Add-Member ScriptMethod Item { param($name) $this.Values[$name] }
    return $row
}

function New-FakeTable([object[]]$mails, [hashtable]$log) {
    $table = [pscustomobject]@{ Rows = @($mails); Index = 0; Log = $log; Columns = $null }
    $columns = [pscustomobject]@{ Names = New-Object System.Collections.Generic.List[string] }
    $columns | Add-Member ScriptMethod RemoveAll { $this.Names.Clear() }
    $columns | Add-Member ScriptMethod Add { param($n) $this.Names.Add($n); $n }
    $table.Columns = $columns
    $table | Add-Member ScriptProperty EndOfTable { $this.Index -ge $this.Rows.Count }
    $table | Add-Member ScriptMethod Sort {
        param($by, $descending)
        $this.Log.sort = "$by $descending"
        $this.Rows = @($this.Rows | Sort-Object { $_.ReceivedTime } -Descending:$descending)
    }
    $table | Add-Member ScriptMethod GetArray {
        param($n)
        $count = [Math]::Min([int]$n, $this.Rows.Count - $this.Index)
        $names = $this.Columns.Names
        $arr = New-Object 'object[,]' $count, $names.Count
        for ($i = 0; $i -lt $count; $i++) {
            $m = $this.Rows[$this.Index + $i]
            for ($j = 0; $j -lt $names.Count; $j++) { $arr[$i, $j] = if ($names[$j] -eq 'http://schemas.microsoft.com/mapi/proptag/0x0070001F') { $m.ConversationTopic } else { $m.($names[$j]) } }
        }
        $this.Index += $count
        $this.Log['arrays'] = 1 + [int]$this.Log['arrays']
        , $arr
    }
    $table | Add-Member ScriptMethod GetNextRow {
        $m = $this.Rows[$this.Index]; $this.Index++
        $this.Log['reads'] = 1 + [int]$this.Log['reads']
        $values = @{}
        foreach ($c in $this.Columns.Names) {
            $values[$c] = if ($c -eq 'http://schemas.microsoft.com/mapi/proptag/0x0070001F') { $m.ConversationTopic } else { $m.$c }
        }
        New-FakeRow $values
    }
    return $table
}

function New-FakeFolder([string]$name, [object[]]$mails, [hashtable]$log, [object[]]$children = @()) {
    $folder = [pscustomobject]@{ Name = $name; Mails = @($mails); Log = $log; Folders = @($children); Parent = $null; DefaultItemType = 0 }
    $folder | Add-Member ScriptMethod GetTable {
        param($filter)
        $this.Log.filter = $filter
        $this.Log.folder = $this.Name
        # 偽物が解釈するのは、フラグと会話の話題の条件だけ（ほかの条件は文字列で確かめる）
        $rows = $this.Mails
        if ($filter -match '0x10900003" = 2') { $rows = @($rows | Where-Object { $_.FlagStatus -eq 2 }) }
        if ($filter -match 'httpmail:read" = 0') { $rows = @($rows | Where-Object { $_.UnRead }) }
        if ($filter -match "0x0070001F"" = '(.+)'") {
            $topic = $Matches[1].Replace("''", "'")
            $rows = @($rows | Where-Object { $_.ConversationTopic -eq $topic })
        }
        New-FakeTable $rows $this.Log
    }
    return $folder
}

function New-FakeCalendar([object[]]$events, [hashtable]$log, [string]$store = 'me') {
    $items = [pscustomobject]@{ Events = @($events); Log = $log; IncludeRecurrences = $false }
    $items | Add-Member ScriptMethod Sort { param($by) $this.Log.steps.Add("sort $by") }
    $items | Add-Member ScriptMethod Restrict {
        param($filter)
        $this.Log.steps.Add("restrict include=$($this.IncludeRecurrences)")
        $this.Log.calFilter = $filter
        if ($filter -notmatch "^\[Start\] < '(.+)' AND \[End\] > '(.+)'$") { throw "bad filter: $filter" }
        $until = [datetime]::Parse($Matches[1], [Globalization.CultureInfo]::CurrentCulture)
        $since = [datetime]::Parse($Matches[2], [Globalization.CultureInfo]::CurrentCulture)
        $hits = @($this.Events | Where-Object { $_.Start -lt $until -and $_.End -gt $since } | Sort-Object Start)
        $found = [pscustomobject]@{ Hits = $hits; Index = 0 }
        $found | Add-Member ScriptMethod GetFirst { $this.Index = 0; $this.GetNext() }
        $found | Add-Member ScriptMethod GetNext {
            if ($this.Index -ge $this.Hits.Count) { return $null }
            $e = $this.Hits[$this.Index]; $this.Index++; $e
        }
        $found
    }
    # 予定表のフォルダ（1）。メールのフォルダを回るときに除かれることを確かめる。GetTable は持たない
    $calendar = [pscustomobject]@{ Name = '予定表'; Items = $items; DefaultItemType = 1; Folders = @(); StoreID = $store }
    foreach ($e in $events) { $e | Add-Member -Force NoteProperty Parent $calendar }
    return $calendar
}

function New-FakeEvent([string]$id, [string]$subject, [datetime]$start, [datetime]$end, [int]$busy = 2, [bool]$allDay = $false, [string]$location = '', [bool]$recurring = $false, [int]$sensitivity = 0, [int]$meeting = 0, [int]$response = 0) {
    [pscustomobject]@{
        EntryID = $id; Subject = $subject; Start = $start; End = $end; BusyStatus = $busy; AllDayEvent = $allDay
        Location = $location; IsRecurring = $recurring; Sensitivity = $sensitivity
        MeetingStatus = $meeting; ResponseStatus = $response; MessageClass = 'IPM.Appointment'
        Organizer = '佐藤 太郎'; RequiredAttendees = '自分; 鈴木 花子'; OptionalAttendees = ''; Body = "議題: $subject"; Attachments = @()
    }
}

function New-FakeEntry([string]$name, [string]$slots, [hashtable]$log, [hashtable]$user = $null) {
    $entry = [pscustomobject]@{ Name = $name; Address = "/o=x/cn=$name"; Slots = $slots; Log = $log; User = $user }
    $entry | Add-Member ScriptMethod GetFreeBusy {
        param($start, $interval, $complete)
        $this.Log.freeBusy = "$($start.ToString('yyyy-MM-dd HH:mm')) $interval $complete"
        if ($this.Slots -eq 'ERROR') { throw 'no free/busy' }
        $this.Slots
    }
    $entry | Add-Member ScriptMethod GetExchangeUser { if ($this.User) { [pscustomobject]$this.User } else { $null } }
    return $entry
}

function New-FakeNamespace([object[]]$mails, [hashtable]$log, [object[]]$events = @(), [hashtable]$people = @{}, [string]$mySlots = '', [object[]]$sentMails = @()) {
    if (-not $log.ContainsKey('steps')) { $log.steps = New-Object System.Collections.Generic.List[string] }
    $sub = New-FakeFolder '案件A' @($mails[0]) $log
    $inbox = New-FakeFolder '受信トレイ' $mails $log @($sub)
    $inbox | Add-Member NoteProperty UnReadItemCount (@($mails | Where-Object { $_.UnRead }).Count)
    $sent = New-FakeFolder '送信済みアイテム' $sentMails $log
    $calendar = New-FakeCalendar $events $log
    $rootFolder = [pscustomobject]@{ Name = 'me'; Folders = @($inbox, $sent, $calendar) }
    $inbox.Parent = $rootFolder
    $ns = [pscustomobject]@{
        Folders = @{ 6 = $inbox; 5 = $sent; 9 = $calendar }
        Mails = $mails; People = $people; Log = $log
        CurrentUser = [pscustomobject]@{ AddressEntry = (New-FakeEntry '自分' $mySlots $log) }
    }
    $ns | Add-Member ScriptMethod GetDefaultFolder { param($id) $this.Folders[[int]$id] }
    $ns | Add-Member ScriptMethod GetItemFromID {
        param($id)
        $shared = @($this.People.Values | ForEach-Object { $_.events } | Where-Object { $_ })
        $all = @($this.Mails) + @($this.Folders[9].Items.Events) + $shared
        $m = $all | Where-Object { $_.EntryID -eq $id } | Select-Object -First 1
        if (-not $m) { throw 'not found' }
        $m
    }
    $ns | Add-Member ScriptMethod CreateRecipient {
        param($name)
        # 部分一致で 1 人に決まれば解決できる（アドレス帳の動きをまねる）
        $keys = @($this.People.Keys | Where-Object { $_ -like "*$name*" })
        $p = if ($keys.Count -eq 1) { $this.People[$keys[0]] } else { $null }
        $r = [pscustomobject]@{ Name = $(if ($p) { $keys[0] } else { $name }); Resolved = $false; Person = $p; AddressEntry = $null }
        if ($p) { $r.AddressEntry = New-FakeEntry $keys[0] $p.slots $this.Log $p.user }
        $r | Add-Member ScriptMethod Resolve { $this.Resolved = $null -ne $this.Person; $this.Resolved }
        $r
    }
    $ns | Add-Member ScriptMethod GetSharedDefaultFolder {
        param($recipient, $id)
        if ($null -eq $recipient.Person.events) { throw 'not shared' }
        New-FakeCalendar $recipient.Person.events $this.Log 'other'
    }
    return $ns
}

function Add-FakeNavigation($ns, [object[]]$groups) {
    # Outlook の予定表の左側（追加してある予定表のグループ）をまねる。groups は @{ Name; Folders = @(@{ Name; Events; Store }) }
    $navGroups = @(foreach ($g in $groups) {
            [pscustomobject]@{
                Name              = $g.Name
                GroupType         = $(if ($g.ContainsKey('Type')) { $g.Type } else { 0 })
                NavigationFolders = @(foreach ($f in $g.Folders) {
                        if ($f.ContainsKey('Broken')) {
                            # まだ読み込まれていない共有の予定表のように、名前を読むと失敗する
                            $broken = [pscustomobject]@{ Folder = $null }
                            $broken | Add-Member ScriptProperty DisplayName { throw 'not loaded yet' }
                            $broken
                        } else {
                            [pscustomobject]@{ DisplayName = $f.Name; Folder = (New-FakeCalendar $f.Events $ns.Log $f.Store) }
                        }
                    })
            }
        })
    $module = [pscustomobject]@{ NavigationGroups = $navGroups }
    $modules = [pscustomobject]@{ Module = $module }
    $modules | Add-Member ScriptMethod GetNavigationModule { param($type) if ($type -eq 1) { $this.Module } else { throw 'not calendar' } }
    $explorer = [pscustomobject]@{ NavigationPane = [pscustomobject]@{ Modules = $modules } }
    $app = [pscustomobject]@{ Explorer = $explorer }
    $app | Add-Member ScriptMethod ActiveExplorer { $this.Explorer }
    $ns | Add-Member -Force NoteProperty Application $app
    $ns.Folders[9] | Add-Member -Force NoteProperty StoreID 'me'
}

function New-FakeMail([string]$id, [string]$subject, [string]$from, [datetime]$received, [bool]$unread, [string]$body = '', [string[]]$attachments = @(), [string]$topic = '') {
    $mail = [pscustomobject]@{
        EntryID = $id; Subject = $subject; SenderName = $from; ReceivedTime = $received; UnRead = $unread
        Body = $body; To = '自分'; CC = ''; ConversationTopic = $(if ($topic) { $topic } else { $subject -replace '^(Re|RE|Fw|FW): ', '' })
        Displayed = $false; FlagStatus = 0; MessageClass = 'IPM.Note'
        Attachments = @($attachments | ForEach-Object {
                $a = [pscustomobject]@{ FileName = $_; DisplayName = $_ }
                $a | Add-Member ScriptMethod SaveAsFile { param($path) [IO.File]::WriteAllText($path, $this.FileName) }
                $a
            })
    }
    $mail | Add-Member ScriptMethod GetConversation { $null }
    $mail | Add-Member ScriptMethod Display { $this.Displayed = $true }
    return $mail
}

$mails = @(
    (New-FakeMail 'A1' '見積の件' '佐藤 太郎' ([datetime]'2026-12-01 09:00') $false '本文その1' @('見積.xlsx')),
    (New-FakeMail 'A2' 'Re: 見積の件' '鈴木 花子' ([datetime]'2026-12-03 15:30') $true ('あ' * 300)),
    (New-FakeMail 'A3' '会議室の予約' '佐藤 太郎' ([datetime]'2026-12-02 11:00') $false)
)

# ---- 検索の条件 ----
$f = Get-OlkitMailFilter -Query '見積'
Assert ($f -eq '@SQL="urn:schemas:httpmail:subject" like ''%見積%''') 'a query searches the subject by substring'
$f = Get-OlkitMailFilter -Query '見積' -Body
Assert ($f -match 'subject" like ''%見積%'' OR "urn:schemas:httpmail:textdescription" like ''%見積%''\)$') '-Body also searches the body'
$f = Get-OlkitMailFilter -Query "O'Brien"
Assert ($f -match "%O''Brien%") 'a single quote in the query is escaped'
$f = Get-OlkitMailFilter -From '佐藤' -Since ([datetime]'2026-12-01') -Until ([datetime]'2026-12-05')
$since = ConvertTo-OlkitDaslDate ([datetime]'2026-12-01')
Assert ($f -match 'fromname" like ''%佐藤%''' -and $f -match ([regex]::Escape("datereceived"" >= '$since'")) -and $f -match 'datereceived" < ') 'sender and date range are combined with AND'
Assert ($null -eq (Get-OlkitMailFilter)) 'no conditions give no filter'
Assert ((ConvertTo-OlkitDaslDate ([datetime]'2026-12-01 09:00')) -eq ([datetime]'2026-12-01 09:00').ToUniversalTime().ToString('g')) 'dates are compared in UTC'

# ---- 一覧 ----
$log = @{ reads = 0 }
$ns = New-FakeNamespace $mails $log
$found = Find-OlkitMail -Namespace $ns -Query '見積' -Limit 20
Assert ($found.items.Count -eq 3 -and $found.items[0].id -eq 'A2' -and $found.items[2].id -eq 'A1') 'mail is listed newest first'
Assert ($log.sort -eq '[ReceivedTime] True') 'the table is sorted by received time, descending'
Assert (-not $found.more -and $found.folder -eq '受信トレイ') 'the folder name is reported and nothing is left over'
Assert ($found.items[0].unread -and $found.items[0].received -eq '2026-12-03 15:30') 'unread and received time are read'

$log = @{ reads = 0 }
$found = Find-OlkitMail -Namespace (New-FakeNamespace $mails $log) -Limit 2
Assert ($found.items.Count -eq 2 -and $found.more -and $log.reads -eq 0 -and $log.arrays -eq 1) 'the limit reads one row past it in a single block and says there is more'

$log = @{ reads = 0 }
$found = Find-OlkitMail -Namespace (New-FakeNamespace $mails $log) -Folder '受信トレイ/案件A'
Assert ($log.folder -eq '案件A' -and $found.items.Count -eq 1) 'a folder path is walked from the mailbox root'
$log = @{ reads = 0 }
$null = Find-OlkitMail -Namespace (New-FakeNamespace $mails $log) -Folder 'SENT'
Assert ($log.folder -eq '送信済みアイテム') 'folder keywords ignore case'
$threw = $false
try { $null = Find-OlkitMail -Namespace (New-FakeNamespace $mails @{ reads = 0 }) -Folder '受信トレイ/ない' } catch { $threw = $_.Exception -is [OlkitError] -and $_.Exception.Message -match 'ない' }
Assert $threw 'a missing folder is named in the error'

# ---- 1 件 ----
$mail = Get-OlkitMail -Namespace (New-FakeNamespace $mails @{}) -Id 'A1'
Assert ($mail.subject -eq '見積の件' -and $mail.body -eq '本文その1' -and $mail.attachments[0] -eq '見積.xlsx' -and -not $mail.truncated) 'show reads one mail with its attachments'
$mail = Get-OlkitMail -Namespace (New-FakeNamespace $mails @{}) -Id 'A2' -MaxChars 100
Assert ($mail.body.Length -eq 100 -and $mail.truncated) 'a long body is cut and marked'
$threw = $false
try { $null = Get-OlkitMail -Namespace (New-FakeNamespace $mails @{}) -Id 'ZZ' } catch { $threw = $_.Exception -is [OlkitError] }
Assert $threw 'an unknown id is an error'

# ---- コマンド ----
$ns = New-FakeNamespace $mails @{ reads = 0 }
$out = (& $cli mail 見積 -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# 受信トレイ: 3 件' -and $out -match '鈴木 花子 「Re: 見積の件」（未読）' -and $out -match 'id: A2') 'mail prints a Markdown list with ids'
$out = (& $cli mail 見積 -Json -Namespace (New-FakeNamespace $mails @{ reads = 0 })) -join "`n"
$parsed = $out | ConvertFrom-Json
Assert ($LASTEXITCODE -eq 0 -and $parsed.items.Count -eq 3 -and $parsed.items[0].id -eq 'A2' -and $parsed.folder -eq '受信トレイ') 'mail -Json prints the same result as JSON'
$out = (& $cli mail 見積 -Json -Limit 1 -Namespace (New-FakeNamespace $mails @{ reads = 0 })) -join "`n" | ConvertFrom-Json
Assert ($out.items.Count -eq 1 -and $out.more -eq $true) 'a one-item JSON result is still a list'
$empty = New-FakeNamespace @((New-FakeMail 'X' 'x' 'x' ([datetime]'2026-12-01') $false)) @{ reads = 0 }
$empty.Folders[6].Mails = @()
$out = (& $cli mail 見積 -Namespace $empty) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -eq '見つかりませんでした。') 'no match prints a message and exits 0'
$out = (& $cli show A2 -MaxChars 100 -Namespace (New-FakeNamespace $mails @{})) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# Re: 見積の件' -and $out -match '100 字で切りました') 'show prints the mail and says when it was cut'

$null = & $cli show -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'show without an id exits 1'
$null = & $cli mail -Since 'いつか' -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'an unreadable date exits 1'
$null = & $cli mail -Limit 501 -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'a limit out of range exits 1'
$null = & $cli nosuch -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'an unknown command exits 1'
$out = (& $cli) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '使い方') 'no command prints the usage'

# ---- フラグ・会話・添付・開く ----
$f = Get-OlkitMailFilter -Flagged
Assert ($f -eq '@SQL="http://schemas.microsoft.com/mapi/proptag/0x10900003" = 2') 'flagged mail is found by the flag status property'
$mails[2].FlagStatus = 2
$found = Find-OlkitMail -Namespace (New-FakeNamespace $mails @{ reads = 0 }) -Flagged
Assert ($found.items.Count -eq 1 -and $found.items[0].id -eq 'A3') 'only flagged mail is listed'
$out = (& $cli flagged -Namespace (New-FakeNamespace $mails @{ reads = 0 })) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '会議室の予約' -and $out -notmatch '見積') 'flagged prints the flagged mail'

$thread = Get-OlkitThread -Namespace (New-FakeNamespace $mails @{ reads = 0 }) -Id 'A2'
Assert ($thread.topic -eq '見積の件' -and $thread.items.Count -eq 2 -and $thread.items[0].id -eq 'A1' -and $thread.items[1].current) 'a thread lists the same topic oldest first and marks the mail asked about'
$out = (& $cli thread A2 -Namespace (New-FakeNamespace $mails @{ reads = 0 })) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '「Re: 見積の件」 ← これ') 'thread prints the conversation'

$saveDir = Join-Path ([IO.Path]::GetTempPath()) ("olkit-test-" + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $saveDir
try {
    $ns = New-FakeNamespace $mails @{}
    $first = Save-OlkitAttachment -Namespace $ns -Id 'A1' -SaveTo $saveDir
    $second = Save-OlkitAttachment -Namespace $ns -Id 'A1' -SaveTo $saveDir
    Assert ((Split-Path -Leaf $first.saved[0]) -eq '見積.xlsx' -and (Split-Path -Leaf $second.saved[0]) -eq '見積 (2).xlsx') 'an attachment is saved without overwriting a file of the same name'
    $odd = New-FakeMail 'B1' 'x' 'x' ([datetime]'2026-12-01') $false '' @('a:b?.txt')
    $saved = Save-OlkitAttachment -Namespace (New-FakeNamespace @($odd) @{}) -Id 'B1' -SaveTo $saveDir
    Assert ((Split-Path -Leaf $saved.saved[0]) -eq 'a_b_.txt') 'characters a file name cannot hold are replaced'
    $threw = $false
    try { $null = Save-OlkitAttachment -Namespace $ns -Id 'A1' -SaveTo $saveDir -Name '*.pdf' } catch { $threw = $_.Exception.Message -match '\*\.pdf' }
    Assert $threw 'a name pattern that matches nothing is an error'
    $threw = $false
    try { $null = Save-OlkitAttachment -Namespace $ns -Id 'A1' -SaveTo (Join-Path $saveDir 'none') } catch { $threw = $_.Exception.Message -match '保存先のフォルダがありません' }
    Assert $threw 'a missing destination folder is an error, not created'
    $null = & $cli attach A1 -Namespace $ns 2>$null
    Assert ($LASTEXITCODE -eq 1) 'attach without -SaveTo exits 1'
} finally {
    Remove-Item -LiteralPath $saveDir -Recurse -Force
}

$ns = New-FakeNamespace $mails @{}
$null = Open-OlkitItem -Namespace $ns -Id 'A1'
Assert ($mails[0].Displayed) 'open shows the item in Outlook'

# ---- 予定 ----
$events = @(
    (New-FakeEvent 'E0' '前日の会議' ([datetime]'2026-12-09 15:00') ([datetime]'2026-12-09 16:00')),
    (New-FakeEvent 'E1' '定例' ([datetime]'2026-12-10 09:00') ([datetime]'2026-12-10 10:00') 2 $false '会議室A' $true),
    (New-FakeEvent 'E2' '有給' ([datetime]'2026-12-10 00:00') ([datetime]'2026-12-11 00:00') 3 $true),
    (New-FakeEvent 'E3' '打ち合わせ（仮）' ([datetime]'2026-12-10 13:00') ([datetime]'2026-12-10 14:00') 1),
    (New-FakeEvent 'E4' '翌日の会議' ([datetime]'2026-12-11 10:00') ([datetime]'2026-12-11 11:00'))
)
$log = @{}
$ns = New-FakeNamespace $mails $log $events
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11')
Assert (($found.items | ForEach-Object { $_.id }) -join ',' -eq 'E2,E1,E3') 'events of the day are listed by start time, all-day ones included'
Assert (($log.steps -join ';') -eq 'sort [Start];restrict include=True') 'recurring events are included: sort, then include recurrences, then restrict'
Assert ($found.owner -eq '自分' -and $found.items[1].recurring -and $found.items[1].location -eq '会議室A' -and $found.items[0].busy -eq '外出中') 'event fields are read'
$found = Find-OlkitEvent -Namespace (New-FakeNamespace $mails @{} $events) -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Limit 1
Assert ($found.items.Count -eq 1 -and $found.more) 'the event limit says there is more'
$threw = $false
try { $null = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-11') -Until ([datetime]'2026-12-10') } catch { $threw = $true }
Assert $threw 'an end before the start is an error'

$people = @{
    '佐藤 太郎' = @{ slots = ''; events = @((New-FakeEvent 'S1' '来客' ([datetime]'2026-12-10 11:00') ([datetime]'2026-12-10 12:00') 2 $false '' $false 2)); user = $null }
    '佐藤 次郎' = @{ slots = ''; events = $null; user = $null }
    '鈴木 花子' = @{ slots = ''; events = $null; user = $null }
}
$ns = New-FakeNamespace $mails @{} $events $people
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '太郎'
Assert ($found.owner -eq '佐藤 太郎' -and $found.items.Count -eq 1) 'a shared calendar is read by name'
$out = (& $cli cal -Who 太郎 -Since 2026-12-10 -Namespace $ns) -join "`n"
Assert ($out -match '# 佐藤 太郎の予定' -and $out -match '11:00-12:00 （非公開）' -and $out -notmatch '来客') 'a private event in someone else''s calendar is not shown by subject'
$threw = ''
try { $null = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '鈴木' } catch { $threw = $_.Exception.Message }
Assert ($threw -match '共有されていない' -and $threw -match 'olkit busy') 'a calendar that is not shared points to busy'
$threw = ''
try { $null = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '佐藤' } catch { $threw = $_.Exception.Message }
Assert ($threw -match '1 人に決められません') 'an ambiguous name is an error'

$ns = New-FakeNamespace $mails @{} $events
$out = (& $cli cal -Since 2026-12-10 -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# 自分の予定 12/10（木）: 3 件' -and $out -match '- 終日 有給 \[外出中\]' -and
    $out -match '- 09:00-10:00 定例（会議室A） \[繰り返し\]' -and $out -match '- 13:00-14:00 打ち合わせ（仮） \[仮の予定\]' -and $out -match 'id: E1') 'cal prints the day with marks and ids'
$out = (& $cli cal -Since 2026-12-10 -Days 2 -Namespace $ns) -join "`n"
Assert ($out -match '12/10（木）〜12/11（金）: 4 件' -and $out -match '## 12/11（金）' -and $out -match '翌日の会議') 'cal -Days covers several days, grouped by day'
$out = (& $cli cal -Since 2026-12-10 -DayPlanner -Namespace $ns) -join "`n"
Assert ($out -match '- \[ \] 09:00 - 10:00 定例' -and $out -match '<!-- 終日: 有給 -->' -and $out -notmatch 'id:') 'cal -DayPlanner prints planner lines'
$out = (& $cli cal -Since 2026-12-10 -Json -Namespace $ns) -join "`n" | ConvertFrom-Json
Assert ($out.items.Count -eq 3 -and $out.items[1].start -eq '2026-12-10 09:00') 'cal -Json prints the events'

$today = Get-OlkitToday -Namespace (New-FakeNamespace $mails @{ reads = 0 } $events) -Date ([datetime]'2026-12-10')
Assert ($today.events.Count -eq 3 -and $today.flagged.Count -eq 1 -and $today.unread -eq 1) 'today gathers the events, flagged mail and unread count'
$out = (& $cli today -Since 2026-12-10 -Now '2026-12-10 11:00' -Namespace (New-FakeNamespace $mails @{ reads = 0 } $events)) -join "`n"
Assert ($out -match '^# 今日 12/10（木）' -and $out -match '定例（会議室A） \[繰り返し・済\]' -and $out -match '13:00-14:00 打ち合わせ（仮） \[仮の予定\]' -and
    $out -match 'フラグ付きのメール（1 件）' -and $out -match '受信トレイの未読: 1 件') 'today marks finished events and prints the counts'

# ---- 人と空き時間 ----
function New-SlotString([int]$count, [object[]]$marks) {
    # marks: @(最初の枠, 最後の枠, 文字) の並び
    $chars = ('0' * $count).ToCharArray()
    foreach ($m in $marks) { foreach ($i in $m[0]..$m[1]) { $chars[$i] = [char]$m[2] } }
    return -join $chars
}
# 30 分ごと。9:00 は 18 番目、13:00 は 26 番目、15:00 は 30 番目
$mine = New-SlotString 96 @(, @(18, 19, '2'))
$sato = New-SlotString 96 @(@(26, 29, '2'), @(30, 30, '1'))
$people = @{
    '佐藤 太郎' = @{ slots = $sato; events = $null; user = @{ Name = '佐藤 太郎'; PrimarySmtpAddress = 'sato@example.com'; Department = '営業部'; JobTitle = '課長'; CompanyName = ''; OfficeLocation = ''; BusinessTelephoneNumber = '03-0000-0000'; MobileTelephoneNumber = '' } }
    '会議室A' = @{ slots = ('0' * 10); events = $null; user = $null }
    '故障中' = @{ slots = 'ERROR'; events = $null; user = $null }
}
$log = @{}
$ns = New-FakeNamespace $mails $log @() $people $mine

$p = Get-OlkitPerson -Namespace $ns -Name '佐藤'
Assert ($p.email -eq 'sato@example.com' -and $p.department -eq '営業部' -and $p.phone -eq '03-0000-0000') 'who reads the directory entry'
$p = Get-OlkitPerson -Namespace $ns -Name '会議室'
Assert ($p.name -eq '会議室A' -and $p.email -eq '/o=x/cn=会議室A') 'who falls back to the address when there is no directory user'
$out = (& $cli who 佐藤 -Namespace $ns) -join "`n"
Assert ($out -match '^# 佐藤 太郎' -and $out -match '- 部署: 営業部' -and $out -notmatch '携帯') 'who prints only the fields that are set'

$busy = Get-OlkitBusy -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-10 15:20') -Days 1
Assert ($busy.people[0].slots.Length -eq 48 -and $log.freeBusy -eq '2026-12-10 00:00 30 True') 'busy asks from midnight and keeps one day of slots'
$busy = Get-OlkitBusy -Namespace $ns -Names @('会議室') -Date ([datetime]'2026-12-10') -Days 1
Assert ($busy.people[0].slots -eq (('0' * 10) + ('?' * 38))) 'slots Outlook did not return are marked unknown'
$ranges = @(Get-OlkitBusyRange -Slots $sato.Substring(0, 48) -Base ([datetime]'2026-12-10') -Interval 30)
Assert ($ranges.Count -eq 2 -and $ranges[0].start -eq [datetime]'2026-12-10 13:00' -and $ranges[0].end -eq [datetime]'2026-12-10 15:00' -and $ranges[1].status -eq '仮の予定') 'busy slots are merged into ranges'
$threw = ''
try { $null = Get-OlkitBusy -Namespace $ns -Names @('故障') } catch { $threw = $_.Exception.Message }
Assert ($threw -match '故障中 の空き具合を取れませんでした') 'a failed lookup names the person'
$out = (& $cli busy 佐藤 -Since 2026-12-10 -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '## 佐藤 太郎' -and $out -match '- 12/10（木） 13:00-15:00 予定あり' -and $out -match '15:00-15:30 仮の予定') 'busy prints the busy ranges'
$out = (& $cli busy -Since 2026-12-10 -Namespace $ns) -join "`n"
Assert ($out -match '## 自分' -and $out -match '09:00-10:00 予定あり') 'busy without names shows my own'

$free = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-10') -Days 2 -Now ([datetime]'2026-12-10 08:00')
$text = ($free.ranges | ForEach-Object { "$($_.start)-$($_.end.Substring(11))" }) -join ' | '
Assert ($text -eq '2026-12-10 10:00-13:00 | 2026-12-10 15:30-18:00 | 2026-12-11 09:00-18:00') "free time is where everyone is free within working hours ($text)"
Assert ((@($free.people) -join ',') -eq '自分,佐藤 太郎') 'free time includes me unless told not to'
$free = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-10') -Days 1 -AllowTentative -Now ([datetime]'2026-12-10 08:00')
Assert ($free.ranges[1].start -eq '2026-12-10 15:00') '-AllowTentative counts tentative time as free'
$free = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-10') -Days 2 -SkipLunch -Now ([datetime]'2026-12-10 08:00')
$text = ($free.ranges | ForEach-Object { "$($_.start.Substring(5))-$($_.end.Substring(11))" }) -join ' | '
Assert ($text -eq '12-10 10:00-12:00 | 12-10 15:30-18:00 | 12-11 09:00-12:00 | 12-11 13:00-18:00') "-SkipLunch leaves out 12:00-13:00 ($text)"
$free = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-10') -Days 1 -Minutes 180 -Now ([datetime]'2026-12-10 08:00')
Assert ($free.ranges.Count -eq 1 -and $free.ranges[0].minutes -eq 180) 'ranges shorter than the length asked for are left out'
$free = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-10') -Days 1 -Now ([datetime]'2026-12-10 16:10')
Assert ($free.ranges.Count -eq 1 -and $free.ranges[0].start -eq '2026-12-10 16:30') 'time already past is not offered'
$free = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-12') -Days 2 -Now ([datetime]'2026-12-10 08:00')
Assert ($free.ranges.Count -eq 0) 'weekends are skipped'
$free = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Date ([datetime]'2026-12-12') -Days 1 -Weekends -Now ([datetime]'2026-12-10 08:00')
Assert ($free.ranges.Count -gt 0) '-Weekends includes them'
$null = Find-OlkitFreeTime -Namespace $ns -Names @('佐藤') -Minutes 45 -Date ([datetime]'2026-12-10') -Days 1 -Now ([datetime]'2026-12-10 08:00')
Assert ($log.freeBusy -match ' 15 True$') 'a length that is not a multiple of 30 minutes asks for 15-minute slots'
$free = Find-OlkitFreeTime -Namespace $ns -Names @('会議室') -Date ([datetime]'2026-12-10') -Days 1 -Now ([datetime]'2026-12-10 08:00')
Assert ($free.ranges.Count -eq 0 -and $free.unknown -contains '会議室A') 'unknown slots are not offered as free and are reported'

$out = (& $cli free 佐藤 -Since 2026-12-10 -Days 2 -Now '2026-12-10 08:00' -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# 全員が空いている時間: 自分、佐藤 太郎（60 分以上、09:00-18:00）' -and $out -match '- 12/10（木） 10:00-13:00（180 分）') 'free prints the candidate ranges'
$out = (& $cli free 会議室 -Since 2026-12-10 -Days 1 -Now '2026-12-10 08:00' -Namespace $ns) -join "`n"
Assert ($out -match '見つかりませんでした' -and $out -match '注意: 会議室A の空き具合が一部取れませんでした') 'free says when nothing fits and who could not be read'
$null = & $cli free 佐藤 -Between '18:00-09:00' -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'a backwards -Between exits 1'
$null = & $cli free -NoMe -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'free with nobody to check exits 1'
$out = (& $cli free '佐藤,会議室' -Since 2026-12-10 -Days 1 -Now '2026-12-10 08:00' -Namespace $ns -Json) -join "`n" | ConvertFrom-Json
Assert ((@($out.people) -join ',') -eq '自分,佐藤 太郎,会議室A') 'names can be separated by commas'

# ---- 別のスレッドで動かし、時間で打ち切る ----
$fake = '$n = [pscustomobject]@{}; $n | Add-Member ScriptMethod GetDefaultFolder { param($i) [pscustomobject]@{ Name = "f$i" } }; $n'
$r = Invoke-OlkitIsolated -Action 'Resolve-OlkitFolder' -Arguments @{ Folder = 'sent' } -Connect $fake -TimeoutSec 20
Assert ($r.Name -eq 'f5') 'the isolated run loads the functions and returns the result'
$threw = $null
try { $null = Invoke-OlkitIsolated -Action 'Resolve-OlkitFolder' -Connect 'throw "接続できない"' -TimeoutSec 20 } catch { $threw = $_.Exception }
Assert ($threw -is [OlkitError] -and -not ($threw -is [OlkitTimeout]) -and $threw.Message -match '接続できない') 'an error inside the isolated run comes back with its message'
$threw = $null
try { $null = Invoke-OlkitIsolated -Action 'Resolve-OlkitFolder' -Connect 'throw "操作を完了できません。接続されていません。"' -TimeoutSec 20 } catch { $threw = $_.Exception }
Assert ($threw.Message -match 'アカウントが設定されていないか、オフライン' -and $threw.Message -match '接続されていません') 'a not-connected error says what to check and keeps the original message'
$clock = [Diagnostics.Stopwatch]::StartNew()
$threw = $null
try { $null = Invoke-OlkitIsolated -Action 'Resolve-OlkitFolder' -Connect 'Start-Sleep 30' -TimeoutSec 1 } catch { $threw = $_.Exception }
Assert ($threw -is [OlkitTimeout] -and $clock.Elapsed.TotalSeconds -lt 10 -and $threw.Message -match '1 秒応答しません') 'a run that does not return is cut off at the time limit'

# ---- 未読・添付の名前・すべてのフォルダ・返事待ち・予定を語で ----
$f = Get-OlkitMailFilter -Unread -Attachment "見積's"
Assert ($f -match '"urn:schemas:httpmail:read" = 0' -and $f -match "attachmentfilename"" like '%見積''s%'") 'unread and attachment names become filter conditions'
$found = Find-OlkitMail -Namespace (New-FakeNamespace $mails @{ reads = 0 }) -Unread
Assert ($found.items.Count -eq 1 -and $found.items[0].id -eq 'A2' -and $found.items[0].folder -eq '受信トレイ') 'only unread mail is listed, with its folder'
$out = (& $cli unread -Namespace (New-FakeNamespace $mails @{ reads = 0 })) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '鈴木 花子' -and $out -notmatch '佐藤') 'unread prints the unread mail'

$latest = New-FakeMail 'S9' '新しい送信' '自分' ([datetime]'2026-12-05 09:00') $false
$log = @{ reads = 0 }
$found = Find-OlkitMail -Namespace (New-FakeNamespace $mails $log @() @{} '' @($latest)) -Folder all
Assert ($found.folder -eq 'すべてのフォルダ' -and (($found.items | ForEach-Object { $_.id }) -join ',') -eq 'S9,A2,A3,A1') 'all folders are searched, merged newest first, without duplicates and without the calendar'
Assert ($found.items[0].folder -eq '送信済みアイテム') 'each result says which folder it is in'
$found = Find-OlkitMail -Namespace (New-FakeNamespace $mails @{ reads = 0 } @() @{} '' @($latest)) -Folder all -Limit 2
Assert ($found.items.Count -eq 2 -and $found.more) 'the limit applies to the merged list'
$out = (& $cli mail -Folder all -Namespace (New-FakeNamespace $mails @{ reads = 0 } @() @{} '' @($latest))) -join "`n"
Assert ($out -match '^# すべてのフォルダ: 4 件' -and $out -match '「新しい送信」［送信済みアイテム］') 'mail -Folder all prints the folder of each mail'

function New-SentMail([string]$id, [string]$subject, [datetime]$sent, [string]$class = 'IPM.Note') {
    $m = New-FakeMail $id $subject '自分' $sent $false
    $m.MessageClass = $class
    return $m
}
$sentMails = @(
    (New-SentMail 'S1' '見積の件' ([datetime]'2026-12-01 08:00')),
    (New-SentMail 'S2' '日程のご相談' ([datetime]'2026-12-02 10:00')),
    (New-SentMail 'S3' 'Re: 会議室の予約' ([datetime]'2026-12-02 12:00')),
    (New-SentMail 'S4' 'Re: 見積の件' ([datetime]'2026-12-04 10:00')),
    (New-SentMail 'S5' '承諾: 定例' ([datetime]'2026-12-04 11:00') 'IPM.Schedule.Meeting.Resp.Pos')
)
$ns = New-FakeNamespace $mails @{ reads = 0 } @() @{} '' $sentMails
$waiting = Find-OlkitAwaitingReply -Namespace $ns -Since ([datetime]'2026-11-30') -Now ([datetime]'2026-12-05 10:00')
Assert ((($waiting.items | ForEach-Object { $_.id }) -join ',') -eq 'S2,S3,S4') 'mail without a later reply on the same topic is waiting, oldest first; meeting responses are left out'
Assert ($waiting.items[0].days -eq 3 -and $waiting.items[2].days -eq 1) 'the days waited are counted'
Assert ($ns.Log.reads -eq 0 -and $ns.Log.arrays -gt 0) 'waiting reads the sent and received mail in blocks, not row by row'
$waiting = Find-OlkitAwaitingReply -Namespace $ns -Since ([datetime]'2026-11-30') -MinDays 2 -Now ([datetime]'2026-12-05 10:00')
Assert ((($waiting.items | ForEach-Object { $_.id }) -join ',') -eq 'S2,S3') '-MinDays leaves out mail sent recently'
$out = (& $cli waiting -Since 2026-11-30 -Now '2026-12-05 10:00' -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '返事が来ていないメール（2026-11-30 以降に送ったもの）: 3 件' -and $out -match '「日程のご相談」 3 日') 'waiting prints the mail and the days waited'

$ns = New-FakeNamespace $mails @{} $events
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-09') -Until ([datetime]'2026-12-20') -Query '会議'
Assert ((($found.items | ForEach-Object { $_.id }) -join ',') -eq 'E0,E1,E4') 'events are found by a word in the subject or the location'
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-09') -Until ([datetime]'2026-12-20') -Query '会議 -翌日'
Assert ((($found.items | ForEach-Object { $_.id }) -join ',') -eq 'E0,E1') 'event search takes AND and NOT words like mail'
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-09') -Until ([datetime]'2026-12-20') -Query '会議室ａ 定例'
Assert ((($found.items | ForEach-Object { $_.id }) -join ',') -eq 'E1') 'event search ignores full-width and case differences across subject and location'
$out = (& $cli cal 翌日 -Since 2026-12-01 -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '翌日の会議' -and $out -notmatch '定例') 'cal with a word looks ahead beyond one day'

# ---- AND・除外の検索と、絞り込み用の一覧 ----
$terms = Split-OlkitQuery '見積　佐藤 -Re "定例 会議" -"社外 秘"'
Assert ((($terms.include) -join '|') -eq '見積|佐藤|定例 会議' -and (($terms.exclude) -join '|') -eq 'Re|社外 秘') 'words split on spaces (full-width too), - excludes, quotes keep spaces'
Assert ((Split-OlkitQuery '- ').include.Count -eq 0 -and (Split-OlkitQuery '- ').exclude.Count -eq 0) 'a lone minus is ignored while typing'
$f = Get-OlkitMailFilter -Query '見積 -Re'
Assert ($f -eq '@SQL="urn:schemas:httpmail:subject" like ''%見積%'' AND NOT "urn:schemas:httpmail:subject" like ''%Re%''') 'words become AND and NOT conditions'
$f = Get-OlkitMailFilter -Query '見積 佐藤' -Body
Assert ($f -match '^@SQL=\("urn:schemas:httpmail:subject" like ''%見積%'' OR "urn:schemas:httpmail:textdescription" like ''%見積%''\) AND \(.*%佐藤%.*\)$') 'with -Body every word may be in the subject or the body'

$log = @{ reads = 0; arrays = 0 }
$index = Get-OlkitMailIndex -Namespace (New-FakeNamespace $mails $log @() @{} '' @($latest)) -Days 30 -Now ([datetime]'2026-12-10 12:00')
Assert ($index.items.Count -eq 4 -and $index.items[0].id -eq 'S9' -and $index.folders -eq 3 -and $log.arrays -gt 0 -and $log.reads -eq 0) 'the index reads every mail folder in blocks, newest first'
Assert ($log.filter -match ([regex]::Escape((ConvertTo-OlkitDaslDate ([datetime]'2026-11-10'))))) 'the index reads only the days asked for'
Assert ($index.items[1].key -eq (ConvertTo-OlkitSearchKey "Re: 見積の件`t鈴木 花子`t受信トレイ")) 'each entry keeps a search key of subject, sender and folder'
$index = Get-OlkitMailIndex -Namespace (New-FakeNamespace $mails @{} @() @{} '' @($latest)) -Max 2 -Now ([datetime]'2026-12-10 12:00')
Assert ($index.items.Count -eq 2 -and $index.more) 'the index stops at its maximum and says so'

$index = Get-OlkitMailIndex -Namespace (New-FakeNamespace $mails @{} @() @{} '' @($latest)) -Now ([datetime]'2026-12-10 12:00')
$hit = Select-OlkitMailMatch -Items $index.items -Text '見積'
Assert ($hit.Count -eq 2) 'local filtering finds every entry with the word'
$hit = Select-OlkitMailMatch -Items $index.items -Text '見積 鈴木'
Assert ($hit.Count -eq 1 -and $hit[0].id -eq 'A2') 'local filtering ANDs the words across subject and sender'
$hit = Select-OlkitMailMatch -Items $index.items -Text '見積 -re:'
Assert ($hit.Count -eq 1 -and $hit[0].id -eq 'A1') 'local filtering leaves out excluded words, ignoring case'
$hit = Select-OlkitMailMatch -Items $index.items -Text '送信済み'
Assert ($hit.Count -eq 1 -and $hit[0].id -eq 'S9') 'local filtering also matches the folder name'
$wide = New-FakeMail 'W1' 'ＡＢＣ の件 ｶﾀｶﾅ' 'x' ([datetime]'2026-12-09') $false
$wideIndex = Get-OlkitMailIndex -Namespace (New-FakeNamespace @($wide) @{}) -Folder inbox -Now ([datetime]'2026-12-10')
Assert ((Select-OlkitMailMatch -Items $wideIndex.items -Text 'abc カタカナ').Count -eq 1) 'full-width letters and half-width katakana match their usual forms'
Assert ((Select-OlkitMailMatch -Items $index.items -Text '  ').Count -eq 4) 'an empty filter keeps everything'
$many = foreach ($i in 1..20000) { [pscustomobject]@{ id = "$i"; key = "件名 $i の件`t送り主 $($i % 50)`t受信トレイ" } }
$clock = [Diagnostics.Stopwatch]::StartNew()
$hit = Select-OlkitMailMatch -Items $many -Text '件名 送り主 7 -99'
$elapsed = $clock.Elapsed.TotalMilliseconds
Assert ($hit.Count -gt 0 -and $elapsed -lt 3000) "20,000 entries are filtered quickly enough to follow typing ($([int]$elapsed) ms)"

$out = (& $cli mail '見積 -Re' -Namespace (New-FakeNamespace $mails @{ reads = 0 })) -join "`n"
Assert ($LASTEXITCODE -eq 0) 'mail accepts AND and NOT words'

# ---- 画面 ----
$built = & powershell -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $root 'gui.ps1') -NoShow 2>&1
Assert ($LASTEXITCODE -eq 0 -and ($built -join '') -eq 'built') "the window is built without errors ($built)"

# ---- 日付の言い方と、空いている部屋 ----
$now = [datetime]'2026-12-10 15:20'   # 木曜
$cases = [ordered]@{
    'today' = '2026-12-10 00:00'; '今日' = '2026-12-10 00:00'; 'yesterday' = '2026-12-09 00:00'; '明日' = '2026-12-11 00:00'
    'thisweek' = '2026-12-07 00:00'; '先週' = '2026-11-30 00:00'; 'nextweek' = '2026-12-14 00:00'
    'thismonth' = '2026-12-01 00:00'; '先月' = '2026-11-01 00:00'; '7d' = '2026-12-03 00:00'; '+3d' = '2026-12-13 00:00'
    '明日 14:00' = '2026-12-11 14:00'; '14:30' = '2026-12-10 14:30'; '2026-12-01' = '2026-12-01 00:00'; '2026-12-01 9:05' = '2026-12-01 09:05'
}
$bad = @()
foreach ($k in $cases.Keys) {
    $got = ConvertFrom-OlkitDateText -Text $k -Now $now
    if ($null -eq $got -or $got.ToString('yyyy-MM-dd HH:mm') -ne $cases[$k]) { $bad += "$k=$got" }
}
Assert ($bad.Count -eq 0) "date words become dates ($($bad -join ', '))"
Assert ($null -eq (ConvertFrom-OlkitDateText -Text 'そのうち' -Now $now)) 'an unreadable date gives nothing'
$sunday = ConvertFrom-OlkitDateText -Text 'thisweek' -Now ([datetime]'2026-12-13 10:00')
Assert ($sunday -eq [datetime]'2026-12-07') 'on Sunday this week still starts on the Monday before'

$ns = New-FakeNamespace $mails @{} $events
$out = (& $cli cal -Since today -Now '2026-12-10 08:00' -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '12/10（木）: 3 件') 'commands accept date words'
$null = & $cli mail -Since 'そのうち' -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'an unreadable date word exits 1'

# 30 分ごと。14:00 は 28 番目、14:30 は 29 番目
$roomPeople = @{
    '会議室A' = @{ slots = (New-SlotString 96 @(, @(28, 29, '2'))); events = $null; user = $null }
    '会議室B' = @{ slots = ('0' * 96); events = $null; user = $null }
    '会議室C' = @{ slots = (New-SlotString 96 @(, @(29, 29, '1'))); events = $null; user = $null }
    '会議室D' = @{ slots = ('0' * 20); events = $null; user = $null }
}
$log = @{}
$ns = New-FakeNamespace $mails $log @() $roomPeople
$rooms = Find-OlkitFreeRoom -Namespace $ns -Names @('会議室A', '会議室B', '会議室C', '会議室D') -At ([datetime]'2026-12-11 14:00') -Minutes 60
Assert ((($rooms.free) -join ',') -eq '会議室B') 'only rooms free for the whole time are free'
$states = @{}; foreach ($r in $rooms.rooms) { $states[$r.name] = $r.status }
Assert ($states['会議室A'] -eq '予定あり' -and $states['会議室C'] -eq '仮の予定' -and $states['会議室D'] -eq '不明' -and $rooms.rooms[0].name -eq '会議室B') 'busy, tentative and unknown rooms say why, free rooms first'
$rooms = Find-OlkitFreeRoom -Namespace $ns -Names @('会議室A') -At ([datetime]'2026-12-11 15:00') -Minutes 30
Assert ($rooms.free.Count -eq 1) 'a room is free right after its booking ends'
$null = Find-OlkitFreeRoom -Namespace $ns -Names @('会議室B') -At ([datetime]'2026-12-11 14:10') -Minutes 30
Assert ($log.freeBusy -match ' 15 True$') 'a start off the half hour asks for 15-minute slots'
$rooms = Find-OlkitFreeRoom -Namespace $ns -Names @('会議室B') -At ([datetime]'2026-12-11 23:30') -Minutes 60
Assert ($rooms.free.Count -eq 1 -and $rooms.end -eq '2026-12-12 00:30') 'a time across midnight reads the next day too'
$out = (& $cli rooms '会議室A,会議室B' -At '明日 14:00' -Now '2026-12-10 09:00' -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# 12/11（金） 14:00-15:00 に空いている部屋（60 分）: 1 件' -and $out -match '- 会議室B: 空き' -and $out -match '- 会議室A: 予定あり') 'rooms prints free rooms first'
$out = (& $cli rooms 会議室B -Now '2026-12-10 09:10' -Namespace $ns -Json) -join "`n" | ConvertFrom-Json
Assert ($out.start -eq '2026-12-10 09:30') 'rooms without -At starts at the next half hour'
$null = & $cli rooms -Namespace $ns 2>$null
Assert ($LASTEXITCODE -eq 1) 'rooms without names exits 1'

# ---- 絞り込みのタブ（偽物の Outlook を渡して、画面の部品を直接操作する） ----
$guiNs = New-FakeNamespace $mails @{} @() @{} '' @($latest)
& {
    $null = . (Join-Path $root 'gui.ps1') -NoShow -Namespace $guiNs
    Invoke-FindLoad
    Assert ($script:baseItems.Count -eq 4 -and $findStatus.Text -match '^4 / 4 件') 'the filter tab loads the list'
    $findText.Text = '見積'; Update-FindList
    Assert ($findList.VirtualListSize -eq 2) 'typing narrows the list'
    $findText.Text = '見積 鈴木'; Update-FindList
    Assert ($script:shown.Count -eq 1 -and $script:shown[0].id -eq 'A2') 'adding a word narrows further from the shown rows'
    $findText.Text = '見積 -re'; Update-FindList
    Assert ($script:shown.Count -eq 1 -and $script:shown[0].id -eq 'A1') 'an excluded word filters again from the whole list'
    # 仮想の一覧は、ウィンドウの実体ができてから選べる（見せていないので、ここで作る）
    $null = $findList.Handle
    $findText.Text = '見積'; Update-FindList
    Select-FindRow 5
    Assert ((Get-FindSelectedId) -eq $script:shown[1].id) 'moving past the end stays on the last row'
    Select-FindRow -3
    Assert ((Get-FindSelectedId) -eq $script:shown[0].id) 'moving before the start stays on the first row'
    $findText.Text = 'zzz'; Update-FindList
    Assert ($findList.VirtualListSize -eq 0 -and $findStatus.Text -match '^0 / 4') 'no match shows zero rows'
    $findText.Text = '見積'
    Invoke-FindBodySearch
    Assert (-not $script:baseIsIndex -and $findText.Text -eq '' -and $findStatus.Text -match '本文も探した結果') 'a body search replaces the list and clears the filter box'
    Set-FindBase $script:indexItems $true
    Assert ($script:baseIsIndex -and $script:shown.Count -eq 4) 'the loaded list comes back'
    Set-FindBase @() $true
    Assert ($findList.VirtualListSize -eq 0 -and $findStatus.Text -match '^0 / 0') 'an empty list shows no rows (a lone empty row once broke the window)'
    Set-FindBase $script:indexItems $true

    # 条件で探す・返事待ち・会話は、同じ一覧に出して、Esc で読み込んだ一覧に戻る
    Switch-MailCondition
    Assert ($findCondToggle.Text -match '閉じる') 'the condition fields open from the mail tab'
    $mailQuery.Text = '見積'
    Invoke-MailSearch
    Assert (-not $script:baseIsIndex -and $script:shown.Count -eq 3 -and $findStatus.Text -match '条件で探した結果' -and $findStatus.Text -match 'Esc') 'a condition search fills the same list and says how to go back'
    Assert ((Get-FindSelectedId) -eq $script:shown[0].id) 'the first result is selected so its body shows'
    Invoke-MailThread
    Assert ($findStatus.Text -match '会話「見積の件」' -and @($script:shown | Where-Object { $_.folder -match '選んでいた' }).Count -eq 1) 'the conversation of the selected mail fills the list, marking the selected one'
    Invoke-MailWaiting
    Assert ($findStatus.Text -match '返事が来ていないメール' -and -not $script:baseIsIndex) 'mail waiting for a reply fills the same list'
    Set-FindBase $script:indexItems $true
    Assert ($script:baseIsIndex -and $script:shown.Count -eq 4) 'the loaded list comes back after a search'
    $findList.SelectedIndices.Clear()
    Invoke-MailThread
    Assert ($messageLabel.Text -match '選んでください') 'asking for a conversation with nothing selected says what to do'
    $form.Dispose()
}

# ---- 画面が待たずに使う、始める・受け取る・止める ----
$job = Start-OlkitIsolated -Action 'Resolve-OlkitFolder' -Arguments @{ Folder = 'sent' } -Connect $fake
$null = $job.Async.AsyncWaitHandle.WaitOne(20000)
Assert ((Receive-OlkitIsolated $job).Name -eq 'f5') 'a started run is received when it finishes'
$job = Start-OlkitIsolated -Action 'Resolve-OlkitFolder' -Connect 'Start-Sleep 30'
$clock = [Diagnostics.Stopwatch]::StartNew()
Start-Sleep -Milliseconds 300
Stop-OlkitIsolated $job
# 止まるのを待たずに戻ることだけを見る（Start-Sleep はすぐ止まるので、終わったかどうかは見ない）
Assert ($clock.Elapsed.TotalSeconds -lt 5) 'stopping returns without waiting for the run to end'

# ---- 会議の返事・中止・重なり・次の予定・予定の中身 ----
$meetings = @(
    (New-FakeEvent 'M1' '設計レビュー' ([datetime]'2026-12-10 10:00') ([datetime]'2026-12-10 11:00') 2 $false '会議室B' $false 0 3 3),
    (New-FakeEvent 'M2' '週次の共有' ([datetime]'2026-12-10 10:30') ([datetime]'2026-12-10 11:30') 2 $false '' $false 0 3 0),
    (New-FakeEvent 'M3' '中止になった会' ([datetime]'2026-12-10 10:00') ([datetime]'2026-12-10 11:00') 2 $false '' $false 0 7 3),
    (New-FakeEvent 'M4' '自分の会議' ([datetime]'2026-12-10 13:00') ([datetime]'2026-12-10 14:00') 2 $false '' $false 2 1 1),
    (New-FakeEvent 'M5' '断った会' ([datetime]'2026-12-10 13:30') ([datetime]'2026-12-10 14:30') 2 $false '' $false 0 3 4),
    (New-FakeEvent 'M6' '休み' ([datetime]'2026-12-11 00:00') ([datetime]'2026-12-12 00:00') 3 $true),
    (New-FakeEvent 'M7' '翌日の定例' ([datetime]'2026-12-11 09:00') ([datetime]'2026-12-11 10:00') 2 $false '' $true 0 3 2)
)
$people = @{ '佐藤 太郎' = @{ slots = ''; events = @((New-FakeEvent 'S1' '来客' ([datetime]'2026-12-10 11:00') ([datetime]'2026-12-10 12:00') 2 $false '応接室' $false 2)); user = $null } }
$ns = New-FakeNamespace $mails @{} $meetings $people
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11')
$byId = @{}; foreach ($e in $found.items) { $byId[$e.id] = $e }
Assert ((($found.items | ForEach-Object { $_.id }) -join ',') -eq 'M1,M2,M4,M5') 'canceled meetings are left out by default'
Assert ($byId.M1.response -eq '承諾' -and $byId.M2.response -eq '未返信' -and $byId.M4.response -eq '主催' -and $byId.M5.response -eq '辞退') 'the reply to each meeting is read'
Assert ($byId.M1.overlaps -and $byId.M2.overlaps -and -not $byId.M4.overlaps -and -not $byId.M5.overlaps) 'overlapping events are marked, but a declined one does not count'
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -IncludeCanceled
$canceled = $found.items | Where-Object { $_.id -eq 'M3' }
Assert ($found.items.Count -eq 5 -and $canceled.canceled -and -not $canceled.overlaps) 'canceled meetings come back on request and do not count as overlaps'
$today = Get-OlkitToday -Namespace $ns -Date ([datetime]'2026-12-10')
Assert ($today.events.Count -eq 4) 'today leaves out canceled meetings'

$out = (& $cli cal -Since 2026-12-10 -Namespace $ns) -join "`n"
Assert ($out -match '- 10:00-11:00 設計レビュー（会議室B） \[承諾・重なり\]' -and $out -match '- 10:30-11:30 週次の共有 \[未返信・重なり\]' -and
    $out -match '- 13:00-14:00 自分の会議 \[主催\]' -and $out -notmatch '中止になった会') 'cal marks replies and overlaps and hides canceled meetings'
$out = (& $cli cal -Since 2026-12-10 -Canceled -Namespace $ns) -join "`n"
Assert ($out -match '中止になった会 \[中止\]') 'cal -Canceled shows canceled meetings marked as such'

$out = (& $cli next -Now '2026-12-10 10:15' -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# 自分の次の予定' -and $out -match '- 12/10（木） 10:30-11:30 週次の共有' -and $out -match 'id: M2' -and $out -notmatch '設計レビュー') 'next shows the first event that starts after now'
$out = (& $cli next -Now '2026-12-10 13:10' -Json -Namespace $ns) -join "`n" | ConvertFrom-Json
Assert ($out.items.Count -eq 1 -and $out.items[0].id -eq 'M7') 'next skips declined and all-day events'
$out = (& $cli next 自分 -Now '2026-12-10 08:00' -Limit 3 -Namespace $ns) -join "`n"
Assert ($out -match '自分の会議' -and $out -notmatch '設計レビュー') 'next with a word finds the next matching event'
$out = (& $cli next -Now '2026-12-12 00:00' -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match 'これから始まる予定はありません') 'next with nothing ahead says so and exits 0'

$out = (& $cli show M1 -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# 設計レビュー' -and $out -match '- 日時: 12/10（木） 10:00-11:00' -and $out -match '- 場所: 会議室B' -and
    $out -match '- 主催: 佐藤 太郎' -and $out -match '- 自分の返事: 承諾' -and $out -match '- 出席者: 自分; 鈴木 花子' -and $out -match '議題: 設計レビュー') 'show reads an event with its people, reply and body'
$out = (& $cli show M7 -Namespace $ns) -join "`n"
Assert ($out -match '- 繰り返し:' -and $out -match '仮承諾') 'show says a recurring event shows the first occurrence'
$out = (& $cli show M6 -Namespace $ns) -join "`n"
Assert ($out -match '- 日時: 12/11（金） 終日') 'show prints a one-day all-day event as one day'
$out = (& $cli show M4 -Json -Namespace $ns) -join "`n" | ConvertFrom-Json
Assert ($out.kind -eq 'event' -and $out.subject -eq '自分の会議' -and $out.body -match '議題') 'my own private event is shown in full'
# 共有されている予定表を開くと、その予定は自分のでない置き場所に属する
$null = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '太郎'
$out = (& $cli show S1 -Namespace $ns) -join "`n"
Assert ($out -match '^# （非公開）' -and $out -notmatch '来客|応接室|議題|佐藤') 'a private event in someone else''s calendar shows only its time'
$out = (& $cli show A1 -Json -Namespace $ns) -join "`n" | ConvertFrom-Json
Assert ($out.kind -eq 'mail' -and $out.subject -eq '見積の件') 'show still reads mail'

# 予定のタブ: 既定は今日から 1 年先まで、語で探すときは 1 年前から。から・まで は任意で絞る
& {
    $null = . (Join-Path $root 'gui.ps1') -NoShow -Namespace (New-FakeNamespace $mails @{} $meetings)
    $range = Get-GuiCalendarRange ([datetime]'2026-12-11')
    Assert ($range.Since -eq [datetime]'2026-12-11' -and $range.Until -eq [datetime]'2027-12-11') 'the calendar tab reads from today to a year ahead by default'
    $null = $calList.Handle
    Invoke-CalendarShow ([datetime]'2026-12-11')
    Assert ($calList.Items.Count -eq 2 -and $calList.SelectedIndices[0] -eq 0 -and $calList.Items[0].SubItems[2].Text -eq '休み') 'the calendar tab lists the events from today and selects the first one'
    $calQuery.Text = '定例'
    $range = Get-GuiCalendarRange ([datetime]'2026-12-11')
    Assert ($range.Since -eq [datetime]'2025-12-11') 'a word searches from a year back'
    Invoke-CalendarShow ([datetime]'2026-12-11')
    Assert ($calList.Items.Count -eq 1 -and $calList.Items[0].SubItems[4].Text -match '仮承諾') 'a word finds past events too'
    $calQuery.Text = ''
    $calFrom.Value = [datetime]'2026-12-10'; $calFrom.Checked = $true
    $calUntil.Value = [datetime]'2026-12-10'; $calUntil.Checked = $true
    Invoke-CalendarShow ([datetime]'2026-12-11')
    Assert ($calList.Items.Count -eq 4 -and $calList.SelectedIndices[0] -eq 3) 'from and until narrow the range, until included; with nothing ahead the last one is selected'
    $script:guiBusy = $true
    Invoke-GuiWhenIdle { Invoke-CalendarShow }
    Assert ($guiPendingTimer.Enabled -and $null -ne $script:guiPending -and $waitLabel.Text -match '前の読み込みが終わったら') 'an action asked for during another load waits for it instead of being dropped'
    $guiPendingTimer.Stop(); $script:guiPending = $null; $script:guiBusy = $false

    # 「まで」が「から」より前: ダイアログで止めずに、下の帯で知らせる
    $calFrom.Value = [datetime]'2026-12-12'; $calUntil.Value = [datetime]'2026-12-10'
    Invoke-CalendarShow ([datetime]'2026-12-11')
    Assert ($messageLabel.Text -match '「まで」を「から」より後') 'a mistake is shown in the message bar instead of a dialog'
    Hide-GuiMessage
    $calFrom.Checked = $false; $calUntil.Checked = $false

    # 閉じ始めたら、それ以降は Outlook を読まない（閉じたのに次の読み込みを始めて、閉じられなくなっていた）
    $script:guiClosing = $true
    Assert ($null -eq (Invoke-GuiAction 'Get-OlkitCalendarList' @{})) 'nothing is read from Outlook once the window is closing'
    $script:ranWhileClosing = $false
    Invoke-GuiWhenIdle { $script:ranWhileClosing = $true }
    Assert (-not $script:ranWhileClosing -and -not $guiPendingTimer.Enabled) 'actions asked for while closing are dropped, not queued'
    $script:guiClosing = $false

    # 読み込みが長引く間はボタンを押せなくする
    Set-GuiButtonState $false
    Assert (-not $calShow.Enabled -and -not $findLoad.Enabled -and -not $freeFind.Enabled) 'buttons are disabled while Outlook is slow'
    Set-GuiButtonState $true
    Assert ($calShow.Enabled -and $roomFind.Enabled) 'buttons come back when it finishes'

    # 選んだ予定の中身を下に出す
    Show-CalendarDetail 'M1'
    Assert ($calText.Text -match '件名: 設計レビュー' -and $calText.Text -match '主催: 佐藤 太郎' -and $calText.Text -match '自分の返事: 承諾' -and $calText.Text -match '議題: 設計レビュー') 'the selected event is shown below the list with its people and body'
    Show-CalendarDetail 'M7'
    Assert ($calText.Text -match '繰り返し:') 'a recurring event says its time is the first occurrence'
    Assert ($calBar.Controls.Count -eq 2 -and $freeBar.Controls.Count -eq 3) 'the bars are laid out in fixed rows'
    $form.Dispose()
}

# ---- 追加してある予定表（人・会議室・部署のグループ）から選ぶ ----
$roomEvents = @((New-FakeEvent 'R1' '部屋の予約' ([datetime]'2026-12-10 15:00') ([datetime]'2026-12-10 16:00')))
$taroEvents = @((New-FakeEvent 'T1' '外回り' ([datetime]'2026-12-10 09:00') ([datetime]'2026-12-10 12:00') 2 $false '' $false 2))
$mySubEvents = @((New-FakeEvent 'P1' '習い事' ([datetime]'2026-12-10 19:00') ([datetime]'2026-12-10 20:00') 2 $false '' $false 2))
$ns = New-FakeNamespace $mails @{} $meetings
Add-FakeNavigation $ns @(
    @{ Name = 'マイ予定表'; Folders = @(@{ Name = '趣味'; Events = $mySubEvents; Store = 'me' }) },
    @{ Name = '営業部'; Folders = @(@{ Name = '佐藤 太郎'; Events = $taroEvents; Store = 'other' }, @{ Name = '会議室A'; Events = $roomEvents; Store = 'other' }) },
    @{ Name = '会議室'; Type = 5; Folders = @(@{ Name = '会議室A'; Events = $roomEvents; Store = 'other' }) }
)
$list = Get-OlkitCalendarList -Namespace $ns
Assert ($list.items.Count -eq 4 -and $list.items[1].key -eq '営業部 / 佐藤 太郎' -and -not $list.error) 'the calendars added in Outlook are listed with their groups'
$list = Get-OlkitCalendarList -Namespace $ns -Query '議室 -会議室 '
Assert ($list.items.Count -eq 0) 'the calendar list is narrowed like the other searches'
$list = Get-OlkitCalendarList -Namespace $ns -Query '営業 議室'
Assert ($list.items.Count -eq 1 -and $list.items[0].name -eq '会議室A') 'words match the group and the name together, even in the middle'
$list = Get-OlkitCalendarList -Namespace (New-FakeNamespace $mails @{} $meetings)
Assert ($list.items.Count -eq 0 -and $list.error -match '読めませんでした') 'a calendar list that cannot be read is reported, not thrown'

$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '佐藤太郎'
Assert ($found.owner -eq '佐藤 太郎' -and -not $found.mine -and $found.items[0].id -eq 'T1') 'an added calendar is opened directly by its name, ignoring spaces'
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '会議室/会議室A'
Assert ($found.owner -eq '会議室A' -and $found.items[0].id -eq 'R1') 'an added calendar can be named with its group'
$found = Find-OlkitEvent -Namespace $ns -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '趣味'
Assert ($found.mine -and $found.items[0].subject -eq '習い事') 'one of my own added calendars counts as mine'
$out = (& $cli cal -Who 趣味 -Since 2026-12-10 -Namespace $ns) -join "`n"
Assert ($out -match '19:00-20:00 習い事' -and $out -notmatch '（非公開）') 'private events in my own added calendar are shown'
$out = (& $cli cal -Who 佐藤太郎 -Since 2026-12-10 -Namespace $ns) -join "`n"
Assert ($out -match '# 佐藤 太郎の予定' -and $out -match '（非公開）' -and $out -notmatch '外回り') 'private events in someone else''s added calendar stay hidden'
$out = (& $cli calendars -Namespace $ns) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '^# 追加してある予定表: 4 件' -and $out -match '## 営業部' -and $out -match '- 佐藤 太郎') 'calendars prints the added calendars by group'
$out = (& $cli calendars 議室 -Json -Namespace $ns) -join "`n" | ConvertFrom-Json
Assert ($out.items.Count -eq 2 -and $out.items[0].key -eq '営業部 / 会議室A') 'calendars -Json prints the matching calendars'
$null = & $cli calendars -Namespace (New-FakeNamespace $mails @{} $meetings) 2>$null
Assert ($LASTEXITCODE -eq 1) 'calendars exits 1 when the list cannot be read'

# 名前を読めない予定表が 1 件あっても、ほかの予定表は出す
$brokenNs = New-FakeNamespace $mails @{} $meetings
Add-FakeNavigation $brokenNs @(
    @{ Name = '第一課'; Folders = @(@{ Name = '高橋'; Events = @(); Store = 'other' }, @{ Broken = $true }, @{ Name = '田中'; Events = @(); Store = 'other' }) },
    @{ Name = '会議室'; Type = 5; Folders = @(@{ Name = '会議室A'; Events = $roomEvents; Store = 'other' }) }
)
$list = Get-OlkitCalendarList -Namespace $brokenNs
Assert ($list.items.Count -eq 3 -and $list.items[1].name -eq '田中' -and @($list.skipped) -join ',' -eq '第一課' -and -not $list.error) 'a calendar whose name cannot be read is skipped, and the rest are still listed'
$out = (& $cli calendars -Namespace $brokenNs) -join "`n"
Assert ($LASTEXITCODE -eq 0 -and $out -match '- 田中' -and $out -match '名前を読めなかった予定表: 1 件（第一課 1 件）') 'calendars says how many calendars it could not read, and in which group'
$found = Find-OlkitEvent -Namespace $brokenNs -Since ([datetime]'2026-12-10') -Until ([datetime]'2026-12-11') -Who '会議室A'
Assert ($found.items[0].id -eq 'R1') 'a calendar after an unreadable one can still be opened by name'

& {
    $null = . (Join-Path $root 'gui.ps1') -NoShow -Namespace $ns
    $script:indexItems = @([pscustomobject]@{ from = '鈴木 花子' }, [pscustomobject]@{ from = '佐藤 太郎' }, [pscustomobject]@{ from = '鈴木 花子' })
    Invoke-CalendarFirstLoad
    Assert ($script:navCalendars.Count -eq 4 -and $script:navCalendars[3].room) 'the calendar tab reads the added calendars, marking the rooms group'

    # 画面を開いたあとに Outlook で追加した予定表も、タブを移ると候補に出る（前回から 1 分たっていれば）
    $groups = $ns.Application.Explorer.NavigationPane.Modules.Module
    $saved = $groups.NavigationGroups
    $groups.NavigationGroups = @($saved) + @([pscustomobject]@{ Name = '第二課'; GroupType = 0; NavigationFolders = @([pscustomobject]@{ DisplayName = '山田'; Folder = $null }) })
    Initialize-GuiCalendarList -Refresh
    Assert ($script:navCalendars.Count -eq 4) 'the candidates are not read again within a minute'
    $script:navReadAt = [datetime]::Now.AddMinutes(-2)
    Initialize-GuiCalendarList
    Assert ($script:navCalendars.Count -eq 4) 'without Refresh the candidates are read only once'
    Initialize-GuiCalendarList -Refresh
    Assert ($script:navCalendars.Count -eq 5 -and $script:navCalendars[4].name -eq '山田') 'a calendar added in Outlook after the window opened becomes a candidate'
    $groups.NavigationGroups = $saved
    $script:navReadAt = [datetime]::Now.AddMinutes(-2)
    $modules = $ns.Application.Explorer.NavigationPane.Modules
    $modules | Add-Member -Force ScriptMethod GetNavigationModule { param($type) throw 'Outlook is not answering' }
    Initialize-GuiCalendarList -Refresh
    Assert ($script:navCalendars.Count -eq 5) 'when the list cannot be read again, the earlier candidates stay'
    $modules | Add-Member -Force ScriptMethod GetNavigationModule { param($type) if ($type -eq 1) { $this.Module } else { throw 'not calendar' } }
    $script:navReadAt = [datetime]::Now.AddMinutes(-2)
    Initialize-GuiCalendarList -Refresh

    # 予定表の欄（1 つだけ選ぶ）
    Set-GuiPickerText $calWho '議室'
    Update-GuiPicker $calWho -focused $true
    Assert ($calWho.List.Items.Count -eq 2 -and $calWho.List.SelectedIndex -eq 0 -and $calWho.List.Items[0] -match '会議室A　（営業部）') 'typing in the calendar box lists matching candidates with their groups'
    Assert (Select-GuiPicker $calWho) 'Enter picks the highlighted candidate'
    Assert ($calWho.Text.Text -eq '営業部 / 会議室A' -and $form.Text -match '会議室Aの予定') 'a name that appears in two groups is filled in with its group, and the calendar is shown'
    Set-GuiPickerText $calWho 'sato'
    Update-GuiPicker $calWho -focused $true
    Assert ($calWho.List.SelectedIndex -eq -1 -and -not (Select-GuiPicker $calWho)) 'with no candidate, Enter uses the typed name as it is'
    Set-GuiPickerText $calWho ''
    Update-GuiPicker $calWho -focused $true
    Assert ($calWho.List.Items.Count -eq 4 -and $calWho.List.SelectedIndex -eq -1) 'an empty box lists every candidate but picks none, so Enter shows my own calendar'

    # 相手の欄（複数を選ぶ）: 追加してある人と最近の差出人から。会議室のグループは出さない
    Set-GuiPickerText $freeNames ''
    Update-GuiPicker $freeNames -focused $true
    $labels = @($freeNames.List.Items)
    Assert ($labels.Count -eq 4 -and $labels -contains '佐藤 太郎　（営業部）' -and $labels -contains '鈴木 花子　（最近のメール）' -and
        $labels -contains '会議室A　（営業部）' -and @($labels | Where-Object { $_ -match '（会議室）' }).Count -eq 0) 'the people box offers added people and recent senders once each, without the rooms group'
    Set-GuiPickerText $freeNames '花子'
    Update-GuiPicker $freeNames -focused $true
    $null = Select-GuiPicker $freeNames
    Assert ($freeNames.Values.Count -eq 1 -and $freeNames.Values[0] -eq '鈴木 花子' -and $freeNames.Text.Text -eq '' -and $freeNames.Panel.Controls[0].Text -eq '鈴木 花子 ×') 'Enter adds the person as a removable name and clears the box for the next one'
    Update-GuiPicker $freeNames -focused $true
    Assert (@($freeNames.List.Items) -notcontains '鈴木 花子　（最近のメール）') 'a person already added is not offered again'
    Set-GuiPickerText $freeNames '山田'
    Update-GuiPicker $freeNames -focused $true
    $null = Select-GuiPicker $freeNames
    Set-GuiPickerText $freeNames '田中, 高橋'
    $names = Get-GuiPickedName $freeNames
    Assert ((@($names) -join '|') -eq '鈴木 花子|山田|田中|高橋') 'a name not in the candidates is added as typed, and names still being typed count too'
    $key = New-Object Windows.Forms.KeyEventArgs ([Windows.Forms.Keys]::Back)
    Set-GuiPickerText $freeNames ''
    Invoke-GuiPickerKey $freeNames $key
    Assert ($freeNames.Values.Count -eq 1 -and $freeNames.Panel.Controls.Count -eq 2) 'Backspace in an empty box removes the last name'
    Remove-GuiPickerValue $freeNames '鈴木 花子'
    Assert ($freeNames.Values.Count -eq 0 -and $freeNames.Panel.Controls.Count -eq 1) 'a name can be removed with its button'

    # 会議室の欄: 会議室のグループを先に出す
    Set-GuiPickerText $roomNames ''
    Update-GuiPicker $roomNames -focused $true
    Assert ($roomNames.List.Items[0] -eq '会議室A　（会議室）' -and $roomNames.List.Items.Count -eq 3) 'the room box offers the rooms group first, each name once'

    # 差出人の欄: 最近の差出人から
    Set-GuiPickerText $mailFrom '鈴木'
    Update-GuiPicker $mailFrom -focused $true
    Assert ($mailFrom.List.Items.Count -eq 1 -and $mailFrom.List.Items[0] -eq '鈴木 花子') 'the sender box offers recent senders'

    # フォルダの欄は日本語の名前を見せ、olkit のキーワードで渡す
    Assert ($mailFolder.Text -eq '受信トレイ' -and (Get-GuiFolder $mailFolder) -eq 'inbox' -and $findFolder.Text -eq 'すべてのフォルダ' -and (Get-GuiFolder $findFolder) -eq 'all') 'folder boxes show Japanese names and pass the keywords'
    $mailFolder.Text = '受信トレイ/案件A'
    Assert ((Get-GuiFolder $mailFolder) -eq '受信トレイ/案件A') 'a typed folder path is passed as it is'
    $form.Dispose()
}

# ---- 画面の設定を覚える ----
$settingsDir = Join-Path ([IO.Path]::GetTempPath()) ("olkit-test-" + [guid]::NewGuid().ToString('N'))
$settingsFile = Join-Path $settingsDir 'settings.json'
& {
    $null = . (Join-Path $root 'gui.ps1') -NoShow -Namespace (New-FakeNamespace $mails @{}) -SettingsPath $settingsFile
    $findDays.Value = 30; $findFolder.Text = '受信トレイ'; $freeBetween.Text = '10:00-17:00'; $freeLunch.Checked = $true; $freeMinutes.Value = 30
    Save-GuiSetting
    $form.Dispose()
}
Assert (Test-Path -LiteralPath $settingsFile) 'the window settings are saved'
$saved = Get-Content -LiteralPath $settingsFile -Raw | ConvertFrom-Json
Assert ($null -eq $saved.PSObject.Properties['names'] -and $saved.findDays -eq 30) 'only window settings are saved, not names or mail'
& {
    $null = . (Join-Path $root 'gui.ps1') -NoShow -Namespace (New-FakeNamespace $mails @{}) -SettingsPath $settingsFile
    Assert ($findDays.Value -eq 30 -and $findFolder.Text -eq '受信トレイ' -and $freeBetween.Text -eq '10:00-17:00' -and $freeLunch.Checked -and $freeMinutes.Value -eq 30) 'saved settings come back the next time'
    $form.Dispose()
}
[IO.File]::WriteAllText($settingsFile, '{ broken')
& {
    $null = . (Join-Path $root 'gui.ps1') -NoShow -Namespace (New-FakeNamespace $mails @{}) -SettingsPath $settingsFile
    Assert ($findDays.Value -eq 90) 'a broken settings file is ignored'
    $form.Dispose()
}
Remove-Item -LiteralPath $settingsDir -Recurse -Force

# ---- ファイルの決まり ----
foreach ($file in Get-ChildItem -LiteralPath $root -Recurse -Filter *.ps1 -File) {
    $bytes = [IO.File]::ReadAllBytes($file.FullName)
    Assert ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) "$($file.Name) is UTF-8 with BOM (Windows PowerShell reads it as Japanese text)"
}

Write-Output "SUCCESS: $script:passed assertions."
