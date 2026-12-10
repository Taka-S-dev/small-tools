# outlook-kit の画面版。絞り込み・メール・予定・空き時間のタブで、olkit と同じ関数を呼ぶ。読むだけ。
# 開き方: outlook-kit.cmd をダブルクリック。
# -NoShow は画面を組み立てるだけで見せない。-Namespace は偽物の Outlook を渡す口。どちらもテスト用。

# 画面の部品を作る関数は何も書き換えず、呼び出しは並びが短いので、この 2 つの規則は外す
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPositionalParameters', '')]
# Namespace は Invoke-GuiAction の中から読む
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Namespace')]
param([switch]$NoShow, [object]$Namespace)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
. (Join-Path $PSScriptRoot 'core.ps1')
[Windows.Forms.Application]::EnableVisualStyles()

$font = New-Object Drawing.Font('Yu Gothic UI', 9.5)
$title = 'outlook-kit'

$script:guiBusy = $false
$script:guiCancel = $false

function Invoke-GuiAction([string]$action, [hashtable]$arguments, [int]$timeout = 60) {
    # Outlook を読む処理は裏で動かし、終わるまで画面を動かし続ける。Esc か画面を閉じると中止する。
    # Outlook が確認の画面を出して戻らないときも、決めた秒数で打ち切って知らせる。
    if ($script:guiBusy) { return $null }
    if ($Namespace) {
        # テストの偽物は、作ったスレッドでしか動かないのでその場で呼ぶ
        return & $action -Namespace $Namespace @arguments
    }
    $script:guiBusy = $true
    $script:guiCancel = $false
    $form.UseWaitCursor = $true
    try {
        $job = Start-OlkitIsolated -Action $action -Arguments $arguments
        $clock = [Diagnostics.Stopwatch]::StartNew()
        while (-not $job.Async.IsCompleted) {
            $waitLabel.Text = "Outlook を待っています… $([int]$clock.Elapsed.TotalSeconds) 秒（Esc で中止）"
            [Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 40
            if ($script:guiCancel) {
                Stop-OlkitIsolated $job
                return $null
            }
            if ($clock.Elapsed.TotalSeconds -gt $timeout) {
                Stop-OlkitIsolated $job
                $waitLabel.Text = ''
                [void][Windows.Forms.MessageBox]::Show($form, "Outlook が $timeout 秒応答しません。Outlook の画面に初回設定・許可・確認が出ていないか見てください。", $title, 'OK', 'Warning')
                return $null
            }
        }
        return Receive-OlkitIsolated $job
    } catch {
        # 待っている表示を消してから知らせる
        $waitLabel.Text = ''
        $form.UseWaitCursor = $false
        [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, $title, 'OK', 'Warning')
        return $null
    } finally {
        $script:guiBusy = $false
        $form.UseWaitCursor = $false
        if (-not $form.IsDisposed) { $waitLabel.Text = '' }
    }
}

function New-GuiLabel([string]$text) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $text; $l.AutoSize = $true; $l.Margin = '6,8,2,0'
    return $l
}

function New-GuiText([int]$width, [string]$text = '') {
    $t = New-Object Windows.Forms.TextBox
    $t.Width = $width; $t.Text = $text; $t.Margin = '2,4,6,0'
    return $t
}

function New-GuiDate([bool]$checkable) {
    $d = New-Object Windows.Forms.DateTimePicker
    $d.Format = 'Short'; $d.Width = 120; $d.Margin = '2,4,6,0'
    if ($checkable) { $d.ShowCheckBox = $true; $d.Checked = $false }
    return $d
}

function New-GuiNumber([int]$min, [int]$max, [int]$value, [int]$step = 1) {
    $n = New-Object Windows.Forms.NumericUpDown
    $n.Minimum = $min; $n.Maximum = $max; $n.Value = $value; $n.Increment = $step; $n.Width = 60; $n.Margin = '2,4,6,0'
    return $n
}

function New-GuiButton([string]$text) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $text; $b.AutoSize = $true; $b.Margin = '6,2,2,0'
    return $b
}

function New-GuiPair([string]$label, $control, [string]$suffix = '') {
    # ラベルと入力欄を 1 組にして、折り返しで離れないようにする
    $pair = New-Object Windows.Forms.FlowLayoutPanel
    $pair.AutoSize = $true; $pair.WrapContents = $false; $pair.Margin = '0,0,0,0'
    if ($label) { $pair.Controls.Add((New-GuiLabel $label)) }
    $pair.Controls.Add($control)
    if ($suffix) { $pair.Controls.Add((New-GuiLabel $suffix)) }
    return $pair
}

function New-GuiBar([object[]]$controls) {
    $bar = New-Object Windows.Forms.FlowLayoutPanel
    $bar.Dock = 'Top'; $bar.AutoSize = $true; $bar.WrapContents = $true; $bar.Padding = '4,4,4,4'
    $bar.Controls.AddRange($controls)
    return $bar
}

function New-GuiList([object[]]$columns) {
    $list = New-Object Windows.Forms.ListView
    $list.View = 'Details'; $list.FullRowSelect = $true; $list.MultiSelect = $false; $list.HideSelection = $false
    $list.Dock = 'Fill'
    foreach ($c in $columns) { [void]$list.Columns.Add($c[0], $c[1]) }
    return $list
}

function Add-GuiRow($list, [string[]]$cells, [string]$id) {
    $item = New-Object Windows.Forms.ListViewItem($cells[0])
    foreach ($c in $cells[1..($cells.Count - 1)]) { [void]$item.SubItems.Add([string]$c) }
    $item.Tag = $id
    [void]$list.Items.Add($item)
}

function Get-GuiSelectedId($list) {
    if ($list.SelectedItems.Count -eq 0) { return $null }
    return [string]$list.SelectedItems[0].Tag
}

$form = New-Object Windows.Forms.Form
$form.Text = $title
$form.Font = $font
$form.Size = New-Object Drawing.Size(1000, 700)
$form.StartPosition = 'CenterScreen'
$tabs = New-Object Windows.Forms.TabControl
$tabs.Dock = 'Fill'
$form.Controls.Add($tabs)
$statusBar = New-Object Windows.Forms.StatusStrip
$waitLabel = New-Object Windows.Forms.ToolStripStatusLabel
[void]$statusBar.Items.Add($waitLabel)
$form.Controls.Add($statusBar)
# Esc は、Outlook を待っている間は中止に使う（KeyPreview で各欄より先に受け取る）
$form.KeyPreview = $true
$form.Add_KeyDown({ if ($script:guiBusy -and $_.KeyCode -eq 'Escape') { $script:guiCancel = $true; $_.SuppressKeyPress = $true } })
$form.Add_FormClosing({ $script:guiCancel = $true })

# ---- 絞り込み ----
# 件名・差出人・フォルダを先に読み込み、打つたびに手元で絞る。Outlook に触れるのは、読み込み・本文の表示・本文の検索のときだけ。
$script:indexItems = @()
$script:baseItems = @()
$script:shown = @()
$script:lastText = ''
$script:baseIsIndex = $true

$findTab = New-Object Windows.Forms.TabPage('絞り込み')
$findDays = New-GuiNumber 1 3650 90
$findFolder = New-Object Windows.Forms.ComboBox
$findFolder.Width = 90; $findFolder.Margin = '2,4,6,0'
$findFolder.Items.AddRange(@('all', 'inbox', 'sent')); $findFolder.Text = 'all'
$findLoad = New-GuiButton '読み込む'
$findBodySearch = New-GuiButton '本文も Outlook で探す'
$findOpen = New-GuiButton 'Outlook で開く'
$findStatus = New-GuiLabel 'まず「読み込む」を押してください。'
$findBar = New-GuiBar @((New-GuiPair '直近' $findDays '日'), (New-GuiPair 'フォルダ' $findFolder), $findLoad, $findBodySearch, $findOpen, $findStatus)
$findText = New-Object Windows.Forms.TextBox
$findText.Dock = 'Top'; $findText.Font = New-Object Drawing.Font('Yu Gothic UI', 12)
$findHint = New-Object Windows.Forms.Label
$findHint.Dock = 'Top'; $findHint.Height = 22; $findHint.Padding = '6,4,6,0'; $findHint.ForeColor = [Drawing.SystemColors]::GrayText
$findHint.Text = '空白で区切ると AND、-語 で除外、"…" で空白を含む語。↑↓ で選ぶ、Enter で Outlook で開く、Ctrl+Enter で本文も探す、Esc で消す'
$findList = New-GuiList @(@('受信', 130), @('差出人', 150), @('件名', 480), @('フォルダ', 130))
$findList.VirtualMode = $true
$findList.VirtualListSize = 0
$findPreview = New-Object Windows.Forms.TextBox
$findPreview.Multiline = $true; $findPreview.ReadOnly = $true; $findPreview.ScrollBars = 'Vertical'; $findPreview.Dock = 'Fill'
$findPreview.BackColor = [Drawing.SystemColors]::Window
$findSplit = New-Object Windows.Forms.SplitContainer
$findSplit.Dock = 'Fill'; $findSplit.Orientation = 'Horizontal'
$findSplit.Panel1.Controls.Add($findList)
$findSplit.Panel2.Controls.Add($findPreview)
$findTab.Controls.Add($findSplit)
$findTab.Controls.Add($findHint)
$findTab.Controls.Add($findText)
$findTab.Controls.Add($findBar)
$tabs.TabPages.Add($findTab)

$findList.Add_RetrieveVirtualItem({
        # ここで例外が出ると .NET のエラーの画面で止まるので、描けない行は空で返す
        $item = New-Object Windows.Forms.ListViewItem('')
        try {
            $m = $script:shown[$_.ItemIndex]
            $item.Text = [string]$m.received
            $subject = if ($m.unread) { "● $($m.subject)" } else { $m.subject }
            foreach ($c in @($m.from, $subject, $m.folder)) { [void]$item.SubItems.Add([string]$c) }
        } catch {
            while ($item.SubItems.Count -lt 4) { [void]$item.SubItems.Add('') }
        }
        $_.Item = $item
    })

function Update-FindList {
    $text = $findText.Text
    $source = $script:baseItems
    # 打ち足しただけなら、前の結果からさらに絞る（除外の語や引用符があると狭まるとは限らないので、元から絞る）
    $terms = Split-OlkitQuery $text
    if ($script:lastText -and $text.StartsWith($script:lastText) -and $terms.exclude.Count -eq 0 -and -not $text.Contains('"')) {
        $source = $script:shown
    }
    # Select-OlkitMailMatch は配列を 1 つの値として返すので、@() で包まない
    $script:shown = Select-OlkitMailMatch -Items $source -Text $text
    $script:lastText = $text
    $findList.SelectedIndices.Clear()
    $findList.VirtualListSize = $script:shown.Count
    $findList.Invalidate()
    $what = if ($script:baseIsIndex) { '読み込んだ一覧' } else { '本文も探した結果（Esc で読み込んだ一覧に戻る）' }
    $findStatus.Text = "$($script:shown.Count) / $($script:baseItems.Count) 件  $what"
}

function Set-FindBase([object[]]$items, [bool]$isIndex) {
    $script:baseItems = $items
    $script:baseIsIndex = $isIndex
    $script:lastText = ''
    $script:shown = @()
    Update-FindList
}

function Get-FindSelectedId {
    if ($findList.SelectedIndices.Count -eq 0) { return $null }
    return [string]$script:shown[$findList.SelectedIndices[0]].id
}

function Select-FindRow([int]$index) {
    if ($script:shown.Count -eq 0) { return }
    $index = [Math]::Max(0, [Math]::Min($script:shown.Count - 1, $index))
    $findList.SelectedIndices.Clear()
    [void]$findList.SelectedIndices.Add($index)
    $findList.EnsureVisible($index)
}

$filterTimer = New-Object Windows.Forms.Timer
$filterTimer.Interval = 120
$filterTimer.Add_Tick({ $filterTimer.Stop(); Update-FindList })
$findText.Add_TextChanged({ $filterTimer.Stop(); $filterTimer.Start() })

# 矢印で続けて動かしている間は本文を読まず、止まってから読む
$previewTimer = New-Object Windows.Forms.Timer
$previewTimer.Interval = 350
$previewTimer.Add_Tick({
        $previewTimer.Stop()
        $id = Get-FindSelectedId
        if (-not $id) { return }
        $mail = Invoke-GuiAction 'Get-OlkitMail' @{ Id = $id }
        if (-not $mail) { return }
        $head = @("件名: $($mail.subject)", "差出人: $($mail.from)", "受信: $($mail.received)")
        if ($mail.to) { $head += "宛先: $($mail.to)" }
        if ($mail.attachments.Count -gt 0) { $head += "添付: $($mail.attachments -join ', ')" }
        $findPreview.Text = (($head + @('', $mail.body)) -join "`r`n") -replace "(?<!`r)`n", "`r`n"
    })
$findList.Add_SelectedIndexChanged({ $previewTimer.Stop(); if ($findList.SelectedIndices.Count -gt 0) { $previewTimer.Start() } })

function Invoke-FindLoad {
    $findStatus.Text = '読み込み中…'
    [Windows.Forms.Application]::DoEvents()
    $index = Invoke-GuiAction 'Get-OlkitMailIndex' @{ Days = [int]$findDays.Value; Folder = $findFolder.Text } 300
    if (-not $index) { $findStatus.Text = '読み込めませんでした。「読み込む」でやり直せます。'; return }
    $script:indexItems = @($index.items)
    Set-FindBase $script:indexItems $true
    if ($index.more) { $findStatus.Text += '（上限で止めました。日数を減らしてください）' }
    $null = $findText.Focus()
}
$findLoad.Add_Click({ Invoke-FindLoad })

function Invoke-FindBodySearch {
    $text = $findText.Text.Trim()
    if (-not $text) { return }
    $found = Invoke-GuiAction 'Find-OlkitMail' @{
        Query = $text; Body = $true; Folder = $findFolder.Text; Since = [datetime]::Today.AddDays(-[int]$findDays.Value); Limit = 500
    } 300
    if (-not $found) { return }
    $items = @($found.items | ForEach-Object { $_ | Add-Member -NotePropertyName key -NotePropertyValue (ConvertTo-OlkitSearchKey "$($_.subject)`t$($_.from)`t$($_.folder)") -PassThru })
    # 本文で当たったものは件名に語がないこともあるので、絞り込みの欄を空けて全部見せる
    $findText.Text = ''
    Set-FindBase $items $false
}
$findBodySearch.Add_Click({ Invoke-FindBodySearch })

$findOpenSelected = {
    $id = Get-FindSelectedId
    if (-not $id -and $script:shown.Count -gt 0) { $id = [string]$script:shown[0].id }
    if ($id) { $null = Invoke-GuiAction 'Open-OlkitItem' @{ Id = $id } }
}
$findOpen.Add_Click($findOpenSelected)
$findList.Add_DoubleClick($findOpenSelected)

$findText.Add_KeyDown({
        $current = if ($findList.SelectedIndices.Count -gt 0) { $findList.SelectedIndices[0] } else { -1 }
        switch ($_.KeyCode) {
            'Down' { Select-FindRow ($current + 1); $_.Handled = $true }
            'Up' { Select-FindRow ($current - 1); $_.Handled = $true }
            'PageDown' { Select-FindRow ($current + 20); $_.Handled = $true }
            'PageUp' { Select-FindRow ($current - 20); $_.Handled = $true }
            'Enter' {
                $_.SuppressKeyPress = $true
                if ($_.Control) { $findBodySearch.PerformClick() } else { & $findOpenSelected }
            }
            'Escape' {
                $_.SuppressKeyPress = $true
                if ($script:guiBusy) { return }
                if ($findText.Text) { $findText.Text = '' }
                elseif (-not $script:baseIsIndex) { Set-FindBase $script:indexItems $true }
            }
        }
    })

# ---- メール ----
$mailTab = New-Object Windows.Forms.TabPage('メール')
$mailQuery = New-GuiText 200
$mailFrom = New-GuiText 100
$mailFolder = New-Object Windows.Forms.ComboBox
$mailFolder.Width = 140; $mailFolder.Margin = '2,4,6,0'
$mailFolder.Items.AddRange(@('inbox', 'sent', 'drafts', 'deleted', 'all')); $mailFolder.Text = 'inbox'
$mailSince = New-GuiDate $true
$mailBody = New-Object Windows.Forms.CheckBox
$mailBody.Text = '本文も'; $mailBody.AutoSize = $true; $mailBody.Margin = '6,6,2,0'
$mailFlagged = New-Object Windows.Forms.CheckBox
$mailFlagged.Text = 'フラグ付き'; $mailFlagged.AutoSize = $true; $mailFlagged.Margin = '6,6,2,0'
$mailUnread = New-Object Windows.Forms.CheckBox
$mailUnread.Text = '未読'; $mailUnread.AutoSize = $true; $mailUnread.Margin = '6,6,2,0'
$mailAttachment = New-GuiText 100
$mailWaiting = New-GuiButton '返事待ち'
$mailSearch = New-GuiButton '探す'
$mailOpen = New-GuiButton 'Outlook で開く'
$mailThread = New-GuiButton '会話'
$mailSave = New-GuiButton '添付を保存'
$mailBar = New-GuiBar @((New-GuiPair '語' $mailQuery), (New-GuiPair '差出人' $mailFrom), (New-GuiPair 'フォルダ' $mailFolder),
    (New-GuiPair '添付の名前' $mailAttachment), (New-GuiPair 'この日から' $mailSince), $mailBody, $mailUnread, $mailFlagged,
    $mailSearch, $mailWaiting, $mailOpen, $mailThread, $mailSave)
$mailList = New-GuiList @(@('受信', 130), @('差出人', 150), @('件名', 460), @('', 140))
$mailText = New-Object Windows.Forms.TextBox
$mailText.Multiline = $true; $mailText.ReadOnly = $true; $mailText.ScrollBars = 'Vertical'; $mailText.Dock = 'Fill'
$mailText.BackColor = [Drawing.SystemColors]::Window
$mailSplit = New-Object Windows.Forms.SplitContainer
$mailSplit.Dock = 'Fill'; $mailSplit.Orientation = 'Horizontal'
$mailSplit.Panel1.Controls.Add($mailList)
$mailSplit.Panel2.Controls.Add($mailText)
$mailTab.Controls.Add($mailSplit)
$mailTab.Controls.Add($mailBar)
$tabs.TabPages.Add($mailTab)

function Show-GuiMailList($found, [string]$heading) {
    $mailList.BeginUpdate()
    $mailList.Items.Clear()
    foreach ($m in $found.items) {
        $mark = if ($m.PSObject.Properties['current'] -and $m.current) { '← これ' } elseif ($m.unread) { '未読' } else { '' }
        if ($found.folder -eq 'すべてのフォルダ') { $mark = ("$mark $($m.folder)").Trim() }
        Add-GuiRow $mailList @($m.received, $m.from, $m.subject, $mark) $m.id
    }
    $mailList.EndUpdate()
    $more = if ($found.more) { '（ほかにもあります。条件で絞ってください）' } else { '' }
    $mailText.Text = "$heading$($found.items.Count) 件$more"
}

$mailSearch.Add_Click({
        $arguments = @{
            Query = $mailQuery.Text; From = $mailFrom.Text; Folder = $mailFolder.Text; Body = $mailBody.Checked
            Flagged = $mailFlagged.Checked; Unread = $mailUnread.Checked; Attachment = $mailAttachment.Text; Limit = 200
        }
        if ($mailSince.Checked) { $arguments.Since = $mailSince.Value.Date }
        $found = Invoke-GuiAction 'Find-OlkitMail' $arguments
        if ($found) { Show-GuiMailList $found "$($found.folder): " }
    })
$mailWaiting.Add_Click({
        $folder = if ($mailFolder.Text -eq 'all') { 'all' } else { 'inbox' }
        $waiting = Invoke-GuiAction 'Find-OlkitAwaitingReply' @{ Days = 14; Folder = $folder; Limit = 200 }
        if (-not $waiting) { return }
        $mailList.BeginUpdate()
        $mailList.Items.Clear()
        foreach ($w in $waiting.items) { Add-GuiRow $mailList @($w.sent, '（送信）', $w.subject, "$($w.days) 日待ち") $w.id }
        $mailList.EndUpdate()
        $mailText.Text = "返事が来ていないメール（$($waiting.since) 以降に送ったもの）: $($waiting.items.Count) 件"
    })
$mailQuery.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; $mailSearch.PerformClick() } })
$mailList.Add_SelectedIndexChanged({
        $id = Get-GuiSelectedId $mailList
        if (-not $id) { return }
        $mail = Invoke-GuiAction 'Get-OlkitMail' @{ Id = $id }
        if (-not $mail) { return }
        $head = @("件名: $($mail.subject)", "差出人: $($mail.from)", "受信: $($mail.received)")
        if ($mail.to) { $head += "宛先: $($mail.to)" }
        if ($mail.cc) { $head += "CC: $($mail.cc)" }
        if ($mail.attachments.Count -gt 0) { $head += "添付: $($mail.attachments -join ', ')" }
        $mailText.Text = (($head + @('', $mail.body)) -join "`r`n") -replace "(?<!`r)`n", "`r`n"
    })
$openSelected = {
    $id = Get-GuiSelectedId $mailList
    if ($id) { $null = Invoke-GuiAction 'Open-OlkitItem' @{ Id = $id } }
}
$mailOpen.Add_Click($openSelected)
$mailList.Add_DoubleClick($openSelected)
$mailThread.Add_Click({
        $id = Get-GuiSelectedId $mailList
        if (-not $id) { return }
        $thread = Invoke-GuiAction 'Get-OlkitThread' @{ Id = $id }
        if ($thread) { Show-GuiMailList $thread "会話「$($thread.topic)」: " }
    })
$mailSave.Add_Click({
        $id = Get-GuiSelectedId $mailList
        if (-not $id) { return }
        $dialog = New-Object Windows.Forms.FolderBrowserDialog
        $dialog.Description = '添付の保存先'
        if ($dialog.ShowDialog($form) -ne 'OK') { return }
        $saved = Invoke-GuiAction 'Save-OlkitAttachment' @{ Id = $id; SaveTo = $dialog.SelectedPath }
        if ($saved) { [void][Windows.Forms.MessageBox]::Show($form, "保存しました:`r`n$($saved.saved -join "`r`n")", $title) }
    })

# ---- 予定 ----
$calTab = New-Object Windows.Forms.TabPage('予定')
$calDate = New-GuiDate $false
$calDays = New-GuiNumber 1 31 1
$calWho = New-GuiText 140
$calQuery = New-GuiText 140
$calShow = New-GuiButton '表示'
$calToday = New-GuiButton '今日'
$calOpen = New-GuiButton 'Outlook で開く'
$calBar = New-GuiBar @((New-GuiPair 'この日から' $calDate), (New-GuiPair '' $calDays '日'), (New-GuiPair '人・会議室（空なら自分）' $calWho),
    (New-GuiPair '語' $calQuery), $calShow, $calToday, $calOpen)
$calList = New-GuiList @(@('日付', 110), @('時刻', 110), @('件名', 320), @('場所', 160), @('状態', 200))
$calTab.Controls.Add($calList)
$calTab.Controls.Add($calBar)
$tabs.TabPages.Add($calTab)

$calShow.Add_Click({
        $start = $calDate.Value.Date
        $found = Invoke-GuiAction 'Find-OlkitEvent' @{ Since = $start; Until = $start.AddDays([int]$calDays.Value); Who = $calWho.Text.Trim(); Query = $calQuery.Text.Trim() }
        if (-not $found) { return }
        $calList.BeginUpdate()
        $calList.Items.Clear()
        $hide = $found.owner -ne '自分'
        foreach ($e in $found.items) {
            $when = if ($e.allDay) { '終日' } else { "$($e.start.Substring(11))-$($e.end.Substring(11))" }
            $subject = if ($e.private -and $hide) { '（非公開）' } else { $e.subject }
            $state = @(if ($e.response) { $e.response }) + @($e.busy) + @(if ($e.recurring) { '繰り返し' }) + @(if ($e.overlaps) { '重なり' })
            Add-GuiRow $calList @($e.start.Substring(0, 10), $when, $subject, $e.location, ($state -join '・')) $e.id
        }
        $calList.EndUpdate()
        $form.Text = "$title - $($found.owner)の予定 $($found.items.Count) 件"
    })
$calToday.Add_Click({ $calDate.Value = [datetime]::Today; $calDays.Value = 1; $calWho.Text = ''; $calShow.PerformClick() })
$calOpenSelected = {
    $id = Get-GuiSelectedId $calList
    if ($id) { $null = Invoke-GuiAction 'Open-OlkitItem' @{ Id = $id } }
}
$calOpen.Add_Click($calOpenSelected)
$calList.Add_DoubleClick($calOpenSelected)

# ---- 空き時間 ----
$freeTab = New-Object Windows.Forms.TabPage('空き時間')
$freeNames = New-GuiText 240
$freeMinutes = New-GuiNumber 15 480 60 15
$freeDate = New-GuiDate $false
$freeDays = New-GuiNumber 1 31 5
$freeBetween = New-GuiText 90 '09:00-18:00'
$freeLunch = New-Object Windows.Forms.CheckBox
$freeLunch.Text = '昼休みを除く'; $freeLunch.AutoSize = $true; $freeLunch.Margin = '6,6,2,0'
$freeTentative = New-Object Windows.Forms.CheckBox
$freeTentative.Text = '仮の予定は空き'; $freeTentative.AutoSize = $true; $freeTentative.Margin = '6,6,2,0'
$freeFind = New-GuiButton '探す'
$freeBar = New-GuiBar @((New-GuiPair '相手（「,」区切り）' $freeNames), (New-GuiPair '' $freeMinutes '分以上'), (New-GuiPair 'この日から' $freeDate),
    (New-GuiPair '' $freeDays '日'), (New-GuiPair '時間帯' $freeBetween), $freeLunch, $freeTentative, $freeFind)
$freeList = New-GuiList @(@('日付', 130), @('時間', 160), @('長さ', 100))
$freeNote = New-Object Windows.Forms.Label
$freeNote.Dock = 'Bottom'; $freeNote.AutoSize = $false; $freeNote.Height = 40; $freeNote.Padding = '6,4,6,4'
$roomNames = New-GuiText 240
$roomDate = New-GuiDate $false
$roomTime = New-GuiText 60 '14:00'
$roomMinutes = New-GuiNumber 15 480 60 15
$roomFind = New-GuiButton '空いている部屋'
$roomBar = New-GuiBar @((New-GuiPair '会議室（「,」区切り）' $roomNames), (New-GuiPair '' $roomDate), (New-GuiPair '' $roomTime 'から'),
    (New-GuiPair '' $roomMinutes '分'), $roomFind)
$freeTab.Controls.Add($freeList)
$freeTab.Controls.Add($freeNote)
$freeTab.Controls.Add($roomBar)
$freeTab.Controls.Add($freeBar)

$roomFind.Add_Click({
        $names = @($roomNames.Text -split '[,、]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($names.Count -eq 0) { $freeNote.Text = '会議室の名前を入れてください。'; return }
        $time = [timespan]::Zero
        if (-not [timespan]::TryParse($roomTime.Text, [ref]$time)) { $freeNote.Text = '時刻は 14:00 の形で入れてください。'; return }
        $result = Invoke-GuiAction 'Find-OlkitFreeRoom' @{ Names = $names; At = $roomDate.Value.Date.Add($time); Minutes = [int]$roomMinutes.Value }
        if (-not $result) { return }
        $busyRooms = @($result.rooms | Where-Object { -not $_.free } | ForEach-Object { "$($_.name)（$($_.status)）" })
        $freeText = if ($result.free.Count -gt 0) { $result.free -join '、' } else { 'なし' }
        $freeNote.Text = "$($result.start)-$($result.end.Substring(11)) に空いている部屋: $freeText" + $(if ($busyRooms.Count -gt 0) { "。空いていない: $($busyRooms -join '、')" } else { '' })
    })
$tabs.TabPages.Add($freeTab)

$ja = [Globalization.CultureInfo]::GetCultureInfo('ja-JP')
$freeFind.Add_Click({
        $names = @($freeNames.Text -split '[,、]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $free = Invoke-GuiAction 'Find-OlkitFreeTime' @{
            Names = $names; Minutes = [int]$freeMinutes.Value; Date = $freeDate.Value.Date; Days = [int]$freeDays.Value
            Between = $freeBetween.Text; SkipLunch = $freeLunch.Checked; AllowTentative = $freeTentative.Checked; Limit = 50
        }
        if (-not $free) { return }
        $freeList.BeginUpdate()
        $freeList.Items.Clear()
        foreach ($r in $free.ranges) {
            $s = [datetime]$r.start
            Add-GuiRow $freeList @($s.ToString('M/d（ddd）', $ja), "$($s.ToString('HH:mm'))-$(([datetime]$r.end).ToString('HH:mm'))", "$($r.minutes) 分") ''
        }
        $freeList.EndUpdate()
        $note = "対象: $($free.people -join '、')。"
        if ($free.ranges.Count -eq 0) { $note += '見つかりませんでした。期間や時間帯を広げてください。' }
        if ($free.unknown.Count -gt 0) { $note += " $($free.unknown -join '、') の空き具合が一部取れませんでした（その枠は空きとみなしていません）。" }
        $freeNote.Text = $note
    })

if ($NoShow) {
    # テストが部品を触れるよう、閉じずに戻る
    Write-Output 'built'
    return
}
# 分割の位置は、画面の大きさが決まってからでないと設定できない
$form.Add_Shown({
        $mailSplit.SplitterDistance = 280
        $findSplit.SplitterDistance = 300
        $form.Activate()
        # 開いたらすぐ読み込み、絞り込みの欄で打てるようにする
        $null = $findText.Focus()
        Invoke-FindLoad
    })
[void]$form.ShowDialog()
