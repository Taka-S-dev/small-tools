# outlook-kit の画面版。絞り込み・メール・予定・空き時間のタブで、olkit と同じ関数を呼ぶ。読むだけ。
# 開き方: outlook-kit.cmd をダブルクリック。
# -NoShow は画面を組み立てるだけで見せない。-Namespace は偽物の Outlook を渡す口。どちらもテスト用。
# 画面の設定（フォルダ・日数・ウィンドウの大きさなど）だけを %LOCALAPPDATA%\outlook-kit\settings.json に覚える。
# メールや予定の中身・人の名前は書かない。-SettingsPath で置き場所を変えられる（テスト用）。

# 画面の部品を作る関数は何も書き換えず、呼び出しは並びが短いので、この 2 つの規則は外す
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPositionalParameters', '')]
# Namespace は Invoke-GuiAction の中から読む
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Namespace')]
param([switch]$NoShow, [object]$Namespace, [string]$SettingsPath)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
. (Join-Path $PSScriptRoot 'core.ps1')
[Windows.Forms.Application]::EnableVisualStyles()

$font = New-Object Drawing.Font('Yu Gothic UI', 9.5)
$ja = [Globalization.CultureInfo]::GetCultureInfo('ja-JP')
$title = 'outlook-kit'

$script:guiBusy = $false
$script:guiCancel = $false
# 閉じ始めたら、それ以降は Outlook を読まない（開いたときの処理の続きが、閉じたあとに読み込みを始めないように）
$script:guiClosing = $false

function Invoke-GuiAction([string]$action, [hashtable]$arguments, [int]$timeout = 60) {
    # Outlook を読む処理は裏で動かし、終わるまで画面を動かし続ける。Esc か画面を閉じると中止する。
    # Outlook が確認の画面を出して戻らないときも、決めた秒数で打ち切って知らせる。
    if ($script:guiBusy -or $script:guiClosing) { return $null }
    if ($Namespace) {
        # テストの偽物は、作ったスレッドでしか動かないのでその場で呼ぶ
        return & $action -Namespace $Namespace @arguments
    }
    $script:guiBusy = $true
    $script:guiCancel = $false
    $form.UseWaitCursor = $true
    $disabled = $false
    try {
        $job = Start-OlkitIsolated -Action $action -Arguments $arguments
        $clock = [Diagnostics.Stopwatch]::StartNew()
        while (-not $job.Async.IsCompleted) {
            $waitLabel.Text = "Outlook を待っています… $([int]$clock.Elapsed.TotalSeconds) 秒（Esc で中止）"
            # すぐ終わる読み込み（本文の表示など）でボタンがちらつかないよう、少し待ってから押せなくする
            if (-not $disabled -and $clock.ElapsedMilliseconds -gt 300) { Set-GuiButtonState $false; $disabled = $true }
            [Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 40
            if ($script:guiCancel) {
                Stop-OlkitIsolated $job
                if (-not $script:guiClosing) { Show-GuiMessage '中止しました。' 'info' }
                return $null
            }
            if ($clock.Elapsed.TotalSeconds -gt $timeout) {
                Stop-OlkitIsolated $job
                Show-GuiMessage "Outlook が $timeout 秒応答しません。Outlook の画面に初回設定・許可・確認が出ていないか見てください。"
                return $null
            }
        }
        return Receive-OlkitIsolated $job
    } catch {
        Show-GuiMessage $_.Exception.Message
        return $null
    } finally {
        $script:guiBusy = $false
        if (-not $form.IsDisposed) {
            $form.UseWaitCursor = $false
            $waitLabel.Text = ''
            if ($disabled) { Set-GuiButtonState $true }
        }
    }
}

# ---- 待ち行列とお知らせ ----
# ボタン・Enter・タブを開くなどの操作は Invoke-GuiWhenIdle を通す。Outlook を読んでいる途中なら、捨てずに終わってから行う
# （同じ間に何度か頼まれたら、最後のものだけ行う）。
$script:guiButtons = New-Object System.Collections.Generic.List[object]
$script:guiPending = $null
$guiPendingTimer = New-Object Windows.Forms.Timer
$guiPendingTimer.Interval = 150
$guiPendingTimer.Add_Tick({
        if ($script:guiBusy) { return }
        $guiPendingTimer.Stop()
        $command = $script:guiPending
        $script:guiPending = $null
        if ($command) { & $command }
    })

function Invoke-GuiWhenIdle([scriptblock]$Command) {
    if ($script:guiClosing) { return }
    if ($script:guiBusy) {
        $script:guiPending = $Command
        $waitLabel.Text = '前の読み込みが終わったら続けます…'
        $guiPendingTimer.Start()
        return
    }
    & $Command
}

function Set-GuiButtonState([bool]$enabled) {
    foreach ($button in $script:guiButtons) { $button.Enabled = $enabled }
}

function Show-GuiMessage([string]$text, [string]$kind = 'error') {
    # ウィンドウの下の帯に出す。ダイアログと違って操作を止めない。× か、次の読み込みで消える
    $messageLabel.Text = $text
    $messageBar.BackColor = if ($kind -eq 'error') { [Drawing.Color]::FromArgb(253, 236, 234) } else { [Drawing.Color]::FromArgb(232, 244, 253) }
    $messageBar.Visible = $true
}

function Hide-GuiMessage { $messageBar.Visible = $false }

function New-GuiLabel([string]$text) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $text; $l.AutoSize = $true; $l.Margin = '6,8,2,0'
    return $l
}

if (-not ('OlkitGui.Native' -as [type])) {
    Add-Type -Namespace OlkitGui -Name Native -MemberDefinition '[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);'
}

function New-GuiText([int]$width, [string]$text = '', [string]$cue = '') {
    $t = New-Object Windows.Forms.TextBox
    $t.Width = $width; $t.Text = $text; $t.Margin = '2,4,6,0'
    if ($cue) { Set-GuiCue $t $cue }
    return $t
}

function Set-GuiCue($box, [string]$cue) {
    # 空のときに薄い字で出す説明（EM_SETCUEBANNER）。この版の TextBox には PlaceholderText がない
    $box.AccessibleDescription = $cue
    $box.Add_HandleCreated({ param($s) $null = [OlkitGui.Native]::SendMessage($s.Handle, 0x1501, [IntPtr]1, $s.AccessibleDescription) })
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

function New-GuiButton([string]$text, [scriptblock]$command) {
    # 押したときの操作は、読み込みの途中なら終わってから行う。読み込みが長引く間は押せなくなる
    $b = New-Object Windows.Forms.Button
    $b.Text = $text; $b.AutoSize = $true; $b.Margin = '6,2,2,0'
    if ($command) {
        $b.Tag = $command
        $b.Add_Click({ param($s) Invoke-GuiWhenIdle $s.Tag })
    }
    $script:guiButtons.Add($b)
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

function New-GuiBar([object[]]$rows) {
    # 行ごとに並べる。行の中は折り返さないので、ウィンドウの幅でボタンが別の行に落ちない
    $bar = New-Object Windows.Forms.FlowLayoutPanel
    $bar.Dock = 'Top'; $bar.AutoSize = $true; $bar.WrapContents = $false; $bar.FlowDirection = 'TopDown'; $bar.Padding = '4,2,4,2'
    foreach ($row in $rows) {
        $line = New-Object Windows.Forms.FlowLayoutPanel
        $line.AutoSize = $true; $line.WrapContents = $false; $line.Margin = '0,2,0,2'
        $line.Controls.AddRange([Windows.Forms.Control[]]@($row))
        $bar.Controls.Add($line)
    }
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

# ---- 候補から選ぶ欄 ----
# 打つと欄の下に候補が出る（途中の文字でも当たり、空白で区切ると AND）。↑↓ で選んで Enter かクリックで決める。
# 複数を選ぶ欄では、決めた名前が欄の左に並び、続けて打てる。名前の × か、欄が空のときの Backspace で外す。
# 候補にない名前も、そのまま打って Enter で使える（アドレス帳で引く）。
function New-GuiPicker($Page, [int]$Width, [string]$Cue, [bool]$Multi, [scriptblock]$Candidates) {
    $panel = New-Object Windows.Forms.FlowLayoutPanel
    $panel.AutoSize = $true; $panel.WrapContents = $false; $panel.Margin = '0,0,0,0'
    # 複数の欄は、選んだ名前が増えたら折り返す（行がウィンドウからはみ出さないように）
    if ($Multi) { $panel.WrapContents = $true; $panel.MaximumSize = [Drawing.Size]::new(620, 0) }
    $text = New-GuiText $Width '' $Cue
    $list = New-Object Windows.Forms.ListBox
    $list.Visible = $false; $list.Width = 420; $list.Height = 220; $list.IntegralHeight = $false
    $Page.Controls.Add($list)
    $picker = [pscustomobject]@{
        Panel = $panel; Text = $text; List = $list; Page = $Page; Multi = $Multi; Candidates = $Candidates
        Shown = @(); Values = (New-Object System.Collections.Generic.List[string]); Setting = $false
        # 候補を決めたとき（1 つだけ選ぶ欄）と、選ばずに Enter を押したときにすること
        OnPick = $null; OnSubmit = $null
    }
    $panel.Controls.Add($text)
    $text.Tag = $picker
    $list.Tag = $picker
    $text.Add_TextChanged({ param($s) if (-not $s.Tag.Setting) { Update-GuiPicker $s.Tag } })
    $text.Add_GotFocus({ param($s) Update-GuiPicker $s.Tag })
    $text.Add_KeyDown({ param($s, $e) Invoke-GuiPickerKey $s.Tag $e })
    # 候補をマウスで押すと、先に欄がフォーカスを失う。フォーカスの移り先が決まってから閉じるか決める
    $text.Add_LostFocus({ param($s) $null = $form.BeginInvoke([Action[object]] { param($p) Close-GuiPickerIfLeft $p }, $s.Tag) })
    $list.Add_LostFocus({ param($s) $null = $form.BeginInvoke([Action[object]] { param($p) Close-GuiPickerIfLeft $p }, $s.Tag) })
    $list.Add_Click({ param($s) $null = Select-GuiPicker $s.Tag })
    return $picker
}

function Hide-GuiPicker($p) {
    # 閉じたら選びも外す（Enter で、見えていない候補を選ばないように）
    $p.List.Visible = $false
    $p.List.SelectedIndex = -1
}

function Close-GuiPickerIfLeft($p) {
    if (-not $p.Text.Focused -and -not $p.List.Focused) { Hide-GuiPicker $p }
}

function Update-GuiPicker($p, [bool]$focused = $p.Text.Focused) {
    # 欄の語で候補を絞って、欄のすぐ下に出す。語が空ならすべて。もう選んだものは出さない
    $matcher = Get-OlkitMatcher $p.Text.Text
    $p.Shown = @(& $p.Candidates | Where-Object { -not $p.Values.Contains($_.value) -and (Test-OlkitMatch $matcher (ConvertTo-OlkitSearchKey $_.search)) } | Select-Object -First 200)
    if ($p.Shown.Count -eq 0 -or -not $focused) { Hide-GuiPicker $p; return }
    $p.List.BeginUpdate()
    $p.List.Items.Clear()
    foreach ($c in $p.Shown) { [void]$p.List.Items.Add($c.label) }
    $p.List.EndUpdate()
    # 空のまま Enter を押したら選ばずに進めたいので、語があるときだけ先頭を選んでおく
    $p.List.SelectedIndex = if ($p.Text.Text.Trim()) { 0 } else { -1 }
    # 候補の数に合わせて高さを決める（多いときは 12 件分でスクロール）
    $p.List.Height = [Math]::Min($p.Shown.Count, 12) * $p.List.ItemHeight + 4
    $p.List.Location = $p.Page.PointToClient($p.Text.PointToScreen([Drawing.Point]::new(0, $p.Text.Height)))
    $p.List.Visible = $true
    $p.List.BringToFront()
}

function Set-GuiPickerText($p, [string]$value) {
    $p.Setting = $true
    $p.Text.Text = $value
    $p.Text.SelectionStart = $value.Length
    $p.Setting = $false
}

function Add-GuiPickerValue($p, [string]$value) {
    # 決めた名前を、欄の左に × 付きで並べる
    $value = $value.Trim()
    if (-not $value -or $p.Values.Contains($value)) { return }
    $p.Values.Add($value)
    $chip = New-Object Windows.Forms.Button
    $chip.Text = "$value ×"; $chip.AutoSize = $true; $chip.FlatStyle = 'Flat'; $chip.Margin = '2,3,2,0'
    $chip.Tag = [pscustomobject]@{ Picker = $p; Value = $value }
    $chip.Add_Click({ param($s) Remove-GuiPickerValue $s.Tag.Picker $s.Tag.Value })
    $p.Panel.Controls.Add($chip)
    $p.Panel.Controls.SetChildIndex($chip, $p.Panel.Controls.Count - 2)
}

function Remove-GuiPickerValue($p, [string]$value) {
    $null = $p.Values.Remove($value)
    foreach ($c in @($p.Panel.Controls)) {
        if ($c -is [Windows.Forms.Button] -and $c.Tag.Value -eq $value) { $p.Panel.Controls.Remove($c); $c.Dispose() }
    }
    $null = $p.Text.Focus()
}

function Select-GuiPicker($p) {
    # 選んでいる候補を決める。複数の欄では、候補を選んでいなくても打った名前をそのまま加える。何も決めなければ $false
    $value = ''
    if ($p.List.SelectedIndex -ge 0 -and $p.List.SelectedIndex -lt $p.Shown.Count) { $value = $p.Shown[$p.List.SelectedIndex].value }
    elseif ($p.Multi) { $value = $p.Text.Text.Trim() }
    if (-not $value) { return $false }
    if ($p.Multi) {
        Add-GuiPickerValue $p $value
        Set-GuiPickerText $p ''
        Update-GuiPicker $p
        return $true
    }
    Set-GuiPickerText $p $value
    Hide-GuiPicker $p
    if ($p.OnPick) { Invoke-GuiWhenIdle $p.OnPick }
    return $true
}

function Invoke-GuiPickerKey($p, $e) {
    switch ($e.KeyCode) {
        'Down' { if ($p.List.Visible) { $p.List.SelectedIndex = [Math]::Min($p.List.SelectedIndex + 1, $p.List.Items.Count - 1); $e.SuppressKeyPress = $true } }
        'Up' { if ($p.List.Visible) { $p.List.SelectedIndex = [Math]::Max($p.List.SelectedIndex - 1, 0); $e.SuppressKeyPress = $true } }
        'Escape' { if ($p.List.Visible) { Hide-GuiPicker $p; $e.SuppressKeyPress = $true } }
        'Back' {
            if ($p.Multi -and $p.Text.Text.Length -eq 0 -and $p.Values.Count -gt 0) {
                Remove-GuiPickerValue $p $p.Values[$p.Values.Count - 1]
                $e.SuppressKeyPress = $true
            }
        }
        'Enter' {
            $e.SuppressKeyPress = $true
            if (-not (Select-GuiPicker $p) -and $p.OnSubmit) { Invoke-GuiWhenIdle $p.OnSubmit }
        }
    }
}

function Get-GuiPickedName($p) {
    # 複数の欄: 並べた名前に、まだ決めずに打ってある名前（「,」区切りも）を足す
    $typed = @($p.Text.Text -split '[,、]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    return , @(@($p.Values) + @($typed | Where-Object { -not $p.Values.Contains($_) }))
}

# 候補の出どころ。予定表の一覧は Outlook に追加してあるもの、差出人は絞り込みのタブで読んだメールから
$script:navCalendars = @()
# 最後に一覧を読みにいった時刻（読めなかったときも入れる。応答しない Outlook を何度も待たない）
$script:navReadAt = $null

function Initialize-GuiCalendarList([switch]$Refresh) {
    # 追加してある予定表の一覧を読む。ふだんは 1 回だけ。Refresh なら、前回から 1 分たっていれば読み直す
    # （画面を開いたあとに Outlook で追加した予定表も候補に出す）。読めなくても前の候補を残す
    if ($script:guiBusy) { return }
    if ($null -ne $script:navReadAt -and -not ($Refresh -and ([datetime]::Now - $script:navReadAt).TotalSeconds -ge 60)) { return }
    $script:navReadAt = [datetime]::Now
    $list = Invoke-GuiAction 'Get-OlkitCalendarList' @{}
    if ($list -and -not $list.error) { $script:navCalendars = @($list.items) }
}

function Get-GuiCalendarCandidate {
    foreach ($c in $script:navCalendars) {
        $same = @($script:navCalendars | Where-Object { $_.name -eq $c.name }).Count
        [pscustomobject]@{ label = "$($c.name)　（$($c.group)）"; value = $(if ($same -gt 1) { $c.key } else { $c.name }); search = "$($c.group)`t$($c.name)" }
    }
}

function Get-GuiSenderName {
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($m in $script:indexItems) { if ($m.from -and $seen.Add($m.from)) { $m.from } }
}

function Get-GuiPersonCandidate {
    # 相手: 追加してある予定表の人と、最近メールをやりとりした人。会議室のグループは除く
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($c in $script:navCalendars) {
        if (-not $c.room -and $seen.Add($c.name)) { [pscustomobject]@{ label = "$($c.name)　（$($c.group)）"; value = $c.name; search = "$($c.group)`t$($c.name)" } }
    }
    foreach ($name in (Get-GuiSenderName)) {
        if ($seen.Add($name)) { [pscustomobject]@{ label = "$name　（最近のメール）"; value = $name; search = $name } }
    }
}

function Get-GuiRoomCandidate {
    # 会議室: 追加してある予定表の会議室のグループを先に、ほかの予定表をあとに
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($c in @($script:navCalendars | Where-Object { $_.room }) + @($script:navCalendars | Where-Object { -not $_.room })) {
        if ($seen.Add($c.name)) { [pscustomobject]@{ label = "$($c.name)　（$($c.group)）"; value = $c.name; search = "$($c.group)`t$($c.name)" } }
    }
}

function Get-GuiSenderCandidate {
    foreach ($name in (Get-GuiSenderName)) { [pscustomobject]@{ label = $name; value = $name; search = $name } }
}

# フォルダの欄は日本語の名前で見せ、olkit のキーワードに直して渡す。ほかの文字（「受信トレイ/案件A」など）はそのまま
$script:guiFolderNames = [ordered]@{ 'すべてのフォルダ' = 'all'; '受信トレイ' = 'inbox'; '送信済み' = 'sent'; '下書き' = 'drafts'; '削除済み' = 'deleted' }

function New-GuiFolderBox([string[]]$keys, [string]$selected, [int]$width) {
    $box = New-Object Windows.Forms.ComboBox
    $box.Width = $width; $box.Margin = '2,4,6,0'
    foreach ($label in $script:guiFolderNames.Keys) { if ($script:guiFolderNames[$label] -in $keys) { [void]$box.Items.Add($label) } }
    $box.Text = @($script:guiFolderNames.Keys | Where-Object { $script:guiFolderNames[$_] -eq $selected })[0]
    return $box
}

function Get-GuiFolder($box) {
    $text = $box.Text.Trim()
    if ($script:guiFolderNames.Contains($text)) { return $script:guiFolderNames[$text] }
    return $text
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
# エラーやお知らせを出す帯（Show-GuiMessage）
$messageBar = New-Object Windows.Forms.Panel
$messageBar.Dock = 'Bottom'; $messageBar.Height = 30; $messageBar.Visible = $false; $messageBar.Padding = '8,4,4,4'
$messageLabel = New-Object Windows.Forms.Label
$messageLabel.Dock = 'Fill'; $messageLabel.TextAlign = 'MiddleLeft'; $messageLabel.AutoEllipsis = $true
$messageClose = New-Object Windows.Forms.Button
$messageClose.Text = '×'; $messageClose.Dock = 'Right'; $messageClose.Width = 30; $messageClose.FlatStyle = 'Flat'; $messageClose.FlatAppearance.BorderSize = 0
$messageClose.Add_Click({ Hide-GuiMessage })
$messageBar.Controls.Add($messageLabel)
$messageBar.Controls.Add($messageClose)
$form.Controls.Add($messageBar)
$form.Controls.Add($statusBar)
# Esc は、Outlook を待っている間は中止に使う（KeyPreview で各欄より先に受け取る）
$form.KeyPreview = $true
$form.Add_KeyDown({ if ($script:guiBusy -and $_.KeyCode -eq 'Escape') { $script:guiCancel = $true; $_.SuppressKeyPress = $true } })
$form.Add_FormClosing({
        $script:guiClosing = $true
        $script:guiCancel = $true
        $guiPendingTimer.Stop()
        Save-GuiSetting
    })

# ---- メール ----
# 開くと過去何日分かの件名・差出人・フォルダを読み込み、打つたびに手元で絞る。
# 条件で探す・返事待ち・会話・本文の検索の結果も同じ一覧に出し、Esc で読み込んだ一覧に戻る。
# Outlook に触れるのは、読み込み・本文の表示・探すときだけ。
$script:indexItems = @()
$script:baseItems = @()
$script:shown = @()
$script:lastText = ''
$script:baseIsIndex = $true
$script:baseLabel = ''

$findTab = New-Object Windows.Forms.TabPage('メール')
$findDays = New-GuiNumber 1 3650 90
$findFolder = New-GuiFolderBox @('all', 'inbox', 'sent') 'all' 130
$findLoad = New-GuiButton '読み込み直す' { Invoke-FindLoad }
$findBodySearch = New-GuiButton '本文も Outlook で探す' { Invoke-FindBodySearch }
$findCondToggle = New-GuiButton '条件で探す ▼' { Switch-MailCondition }
$findOpen = New-GuiButton 'Outlook で開く' { Open-FindSelected }
$mailThread = New-GuiButton '会話' { Invoke-MailThread }
$mailWaiting = New-GuiButton '返事待ち' { Invoke-MailWaiting }
$mailSave = New-GuiButton '添付を保存' { Save-MailAttachment }
$findStatus = New-GuiLabel ''
$findBar = New-GuiBar @(
    @((New-GuiPair '読み込む期間: 過去' $findDays '日分'), (New-GuiPair 'フォルダ' $findFolder), $findLoad, $findBodySearch, $findCondToggle),
    @($findOpen, $mailThread, $mailWaiting, $mailSave, $findStatus)
)

# 条件で探す（「条件で探す ▼」で開く）
$mailQuery = New-GuiText 200 '' '含む語（空白で AND）'
$mailFrom = New-GuiPicker $findTab 160 '打つと候補' $false { Get-GuiSenderCandidate }
$mailFolder = New-GuiFolderBox @('inbox', 'sent', 'drafts', 'deleted', 'all') 'inbox' 140
$mailAttachment = New-GuiText 120
$mailSince = New-GuiDate $true
$mailBody = New-Object Windows.Forms.CheckBox
$mailBody.Text = '本文も探す'; $mailBody.AutoSize = $true; $mailBody.Margin = '6,6,2,0'
$mailUnread = New-Object Windows.Forms.CheckBox
$mailUnread.Text = '未読'; $mailUnread.AutoSize = $true; $mailUnread.Margin = '6,6,2,0'
$mailFlagged = New-Object Windows.Forms.CheckBox
$mailFlagged.Text = 'フラグ付き'; $mailFlagged.AutoSize = $true; $mailFlagged.Margin = '6,6,2,0'
$mailSearch = New-GuiButton '探す' { Invoke-MailSearch }
$mailBar = New-GuiBar @(
    @((New-GuiPair '件名' $mailQuery), (New-GuiPair '差出人' $mailFrom.Panel), (New-GuiPair 'フォルダ' $mailFolder)),
    @((New-GuiPair '添付の名前' $mailAttachment), (New-GuiPair '受信日' $mailSince '以降'), $mailBody, $mailUnread, $mailFlagged, $mailSearch)
)
$mailBar.Visible = $false
$mailBar.BackColor = [Drawing.SystemColors]::ControlLight

$findText = New-Object Windows.Forms.TextBox
$findText.Dock = 'Top'; $findText.Font = New-Object Drawing.Font('Yu Gothic UI', 12)
Set-GuiCue $findText '読み込んだメールを、件名・差出人・フォルダの語でその場で絞る'
$findHint = New-Object Windows.Forms.Label
$findHint.Dock = 'Top'; $findHint.Height = 22; $findHint.Padding = '6,4,6,0'; $findHint.ForeColor = [Drawing.SystemColors]::GrayText
$findHint.Text = '打つとその場で絞る。空白で区切ると AND、-語 で除外、"…" で空白を含む語。↑↓ で選ぶ、Enter で Outlook で開く、Ctrl+Enter で本文も探す、Esc で消す'
$findList = New-GuiList @(@('受信', 130), @('差出人', 150), @('件名', 480), @('フォルダ・メモ', 140))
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
$findTab.Controls.Add($mailBar)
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
    $what = if ($script:baseIsIndex) { '読み込んだ一覧' } else { "$($script:baseLabel)（Esc で読み込んだ一覧に戻る）" }
    $findStatus.Text = "$($script:shown.Count) / $($script:baseItems.Count) 件  $what"
}

function Set-FindBase([object[]]$items, [bool]$isIndex, [string]$label = '') {
    $script:baseItems = $items
    $script:baseIsIndex = $isIndex
    $script:baseLabel = $label
    $script:lastText = ''
    $script:shown = @()
    Update-FindList
}

function ConvertTo-GuiMailRow($m, [string]$received, [string]$from, [string]$note) {
    # 探した結果・返事待ち・会話を、読み込んだ一覧と同じ形にする（手元で絞れるよう key も付ける）
    $unread = $m.PSObject.Properties['unread'] -and $m.unread
    if (-not $received) { $received = [string]$m.received }
    if (-not $from) { $from = [string]$m.from }
    if (-not $note -and $m.PSObject.Properties['folder']) { $note = [string]$m.folder }
    return [pscustomobject]@{
        id = [string]$m.id; received = $received; from = $from; subject = [string]$m.subject; unread = $unread; folder = $note
        key = ConvertTo-OlkitSearchKey "$($m.subject)`t$from`t$note"
    }
}

function Show-FindResult([object[]]$rows, [string]$label) {
    # 結果の語で絞り込みの欄が邪魔をしないよう、欄を空けて全部見せる
    $findText.Text = ''
    Set-FindBase $rows $false $label
    if ($rows.Count -gt 0) { Select-FindRow 0 }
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

function Show-FindPreview([string]$id) {
    $mail = Invoke-GuiAction 'Get-OlkitMail' @{ Id = $id }
    if (-not $mail) { return }
    $head = @("件名: $($mail.subject)", "差出人: $($mail.from)", "受信: $($mail.received)")
    if ($mail.to) { $head += "宛先: $($mail.to)" }
    if ($mail.cc) { $head += "CC: $($mail.cc)" }
    if ($mail.attachments.Count -gt 0) { $head += "添付: $($mail.attachments -join ', ')" }
    $findPreview.Text = (($head + @('', $mail.body)) -join "`r`n") -replace "(?<!`r)`n", "`r`n"
}

# 矢印で続けて動かしている間は本文を読まず、止まってから読む。ほかの読み込みの途中なら、終わるまで待つ
$previewTimer = New-Object Windows.Forms.Timer
$previewTimer.Interval = 350
$previewTimer.Add_Tick({
        if ($script:guiBusy) { return }
        $previewTimer.Stop()
        $id = Get-FindSelectedId
        if ($id) { Show-FindPreview $id }
    })
$findList.Add_SelectedIndexChanged({ $previewTimer.Stop(); if ($findList.SelectedIndices.Count -gt 0) { $previewTimer.Start() } })

function Invoke-FindLoad {
    $findStatus.Text = '読み込み中…'
    [Windows.Forms.Application]::DoEvents()
    $index = Invoke-GuiAction 'Get-OlkitMailIndex' @{ Days = [int]$findDays.Value; Folder = (Get-GuiFolder $findFolder) } 300
    if (-not $index) { $findStatus.Text = '読み込めませんでした。「読み込み直す」でやり直せます。'; return }
    $script:indexItems = @($index.items)
    Set-FindBase $script:indexItems $true
    if ($index.more) { $findStatus.Text += '（上限で止めました。日数を減らしてください）' }
    $null = $findText.Focus()
}

function Invoke-FindBodySearch {
    $text = $findText.Text.Trim()
    if (-not $text) { Show-GuiMessage '本文で探す語を、上の欄に打ってください。' 'info'; return }
    $found = Invoke-GuiAction 'Find-OlkitMail' @{
        Query = $text; Body = $true; Folder = (Get-GuiFolder $findFolder); Since = [datetime]::Today.AddDays(-[int]$findDays.Value); Limit = 500
    } 300
    if (-not $found) { return }
    Show-FindResult @($found.items | ForEach-Object { ConvertTo-GuiMailRow $_ }) "「$text」を本文も探した結果"
}

$script:mailConditionOpen = $false
function Switch-MailCondition {
    # Visible は画面を見せる前は常に $false を返すので、開いているかは自分で持つ
    $script:mailConditionOpen = -not $script:mailConditionOpen
    $mailBar.Visible = $script:mailConditionOpen
    $findCondToggle.Text = if ($script:mailConditionOpen) { '条件を閉じる ▲' } else { '条件で探す ▼' }
    if ($script:mailConditionOpen) { $null = $mailQuery.Focus() }
}

function Invoke-MailSearch {
    $arguments = @{
        Query = $mailQuery.Text; From = $mailFrom.Text.Text.Trim(); Folder = (Get-GuiFolder $mailFolder); Body = $mailBody.Checked
        Flagged = $mailFlagged.Checked; Unread = $mailUnread.Checked; Attachment = $mailAttachment.Text; Limit = 500
    }
    if ($mailSince.Checked) { $arguments.Since = $mailSince.Value.Date }
    $found = Invoke-GuiAction 'Find-OlkitMail' $arguments
    if (-not $found) { return }
    $more = if ($found.more) { '。ほかにもあります。条件で絞ってください' } else { '' }
    Show-FindResult @($found.items | ForEach-Object { ConvertTo-GuiMailRow $_ }) "条件で探した結果（$($found.folder)$more）"
}

function Invoke-MailWaiting {
    $folder = if ((Get-GuiFolder $findFolder) -eq 'all') { 'all' } else { 'inbox' }
    $waiting = Invoke-GuiAction 'Find-OlkitAwaitingReply' @{ Days = 14; Folder = $folder; Limit = 200 }
    if (-not $waiting) { return }
    $rows = @($waiting.items | ForEach-Object { ConvertTo-GuiMailRow $_ $_.sent '（送った）' "$($_.days) 日待ち" })
    Show-FindResult $rows "返事が来ていないメール（$($waiting.since) 以降に送ったもの）"
}

function Invoke-MailThread {
    $id = Get-FindSelectedId
    if (-not $id) { Show-GuiMessage '会話を見るメールを、一覧で選んでください。' 'info'; return }
    $thread = Invoke-GuiAction 'Get-OlkitThread' @{ Id = $id }
    if (-not $thread) { return }
    $rows = @($thread.items | ForEach-Object { ConvertTo-GuiMailRow $_ '' '' $(if ($_.current) { '← 選んでいたメール' } else { '' }) })
    Show-FindResult $rows "会話「$($thread.topic)」（古い順）"
}

function Save-MailAttachment {
    $id = Get-FindSelectedId
    if (-not $id) { Show-GuiMessage '添付を保存するメールを、一覧で選んでください。' 'info'; return }
    $dialog = New-Object Windows.Forms.FolderBrowserDialog
    $dialog.Description = '添付の保存先'
    if ($dialog.ShowDialog($form) -ne 'OK') { return }
    $saved = Invoke-GuiAction 'Save-OlkitAttachment' @{ Id = $id; SaveTo = $dialog.SelectedPath }
    if ($saved) { Show-GuiMessage "保存しました: $($saved.saved -join '、')" 'info' }
}

function Open-FindSelected {
    $id = Get-FindSelectedId
    if (-not $id -and $script:shown.Count -gt 0) { $id = [string]$script:shown[0].id }
    if ($id) { $null = Invoke-GuiAction 'Open-OlkitItem' @{ Id = $id } }
}
$findList.Add_DoubleClick({ Invoke-GuiWhenIdle { Open-FindSelected } })

$findText.Add_KeyDown({
        $current = if ($findList.SelectedIndices.Count -gt 0) { $findList.SelectedIndices[0] } else { -1 }
        switch ($_.KeyCode) {
            'Down' { Select-FindRow ($current + 1); $_.Handled = $true }
            'Up' { Select-FindRow ($current - 1); $_.Handled = $true }
            'PageDown' { Select-FindRow ($current + 20); $_.Handled = $true }
            'PageUp' { Select-FindRow ($current - 20); $_.Handled = $true }
            'Enter' {
                $_.SuppressKeyPress = $true
                if ($_.Control) { Invoke-GuiWhenIdle { Invoke-FindBodySearch } } else { Invoke-GuiWhenIdle { Open-FindSelected } }
            }
            'Escape' {
                $_.SuppressKeyPress = $true
                if ($script:guiBusy) { return }
                if ($findText.Text) { $findText.Text = '' }
                elseif (-not $script:baseIsIndex) { Set-FindBase $script:indexItems $true }
            }
        }
    })
foreach ($box in @($mailQuery, $mailAttachment)) {
    $box.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; Invoke-GuiWhenIdle { Invoke-MailSearch } } })
}
$mailFrom.OnPick = { Invoke-MailSearch }
$mailFrom.OnSubmit = { Invoke-MailSearch }

# ---- 予定 ----
$calTab = New-Object Windows.Forms.TabPage('予定')
# から・まで は、チェックを入れたときだけ効く。外すと、語で探すときは 1 年前から、見るだけなら今日から、1 年先まで
# （終わりのない繰り返しの予定があるので、無限にはできない）
$calFrom = New-GuiDate $true
$calUntil = New-GuiDate $true
$calQuery = New-GuiText 180 '' '含む語（空白で AND）'
$calWho = New-GuiPicker $calTab 220 '自分（打つと候補）' $false { Get-GuiCalendarCandidate }
$calShow = New-GuiButton '表示' { Invoke-CalendarShow }
$calToday = New-GuiButton '今日だけ' { Invoke-CalendarToday }
$calOpen = New-GuiButton 'Outlook で開く' { Open-CalendarSelected }
$calBar = New-GuiBar @(
    @((New-GuiPair '予定表' $calWho.Panel), (New-GuiPair '件名・場所' $calQuery), $calShow),
    @((New-GuiPair 'から' $calFrom), (New-GuiPair 'まで' $calUntil), $calToday, $calOpen)
)
$calList = New-GuiList @(@('日付', 110), @('時刻', 110), @('件名', 320), @('場所', 160), @('状態', 200))
# 選んだ予定の中身（主催・出席者・本文）を下に出す
$calText = New-Object Windows.Forms.TextBox
$calText.Multiline = $true; $calText.ReadOnly = $true; $calText.ScrollBars = 'Vertical'; $calText.Dock = 'Fill'
$calText.BackColor = [Drawing.SystemColors]::Window
$calSplit = New-Object Windows.Forms.SplitContainer
$calSplit.Dock = 'Fill'; $calSplit.Orientation = 'Horizontal'
$calSplit.Panel1.Controls.Add($calList)
$calSplit.Panel2.Controls.Add($calText)
$calTab.Controls.Add($calSplit)
$calTab.Controls.Add($calBar)
$tabs.TabPages.Add($calTab)
$calWho.OnPick = { Invoke-CalendarShow }
$calWho.OnSubmit = { Invoke-CalendarShow }

function Get-GuiCalendarRange([datetime]$today) {
    # 画面の から・まで を、予定を読む期間にする。まで はその日の終わりまで含める。
    # 語がなければ今日から読む。予定は古い順に上限まで読むので、過去から読むと多い人では今日に届かない
    $since = if ($calFrom.Checked) { $calFrom.Value.Date } elseif ($calQuery.Text.Trim()) { $today.AddYears(-1) } else { $today }
    $until = if ($calUntil.Checked) { $calUntil.Value.Date.AddDays(1) } else { $today.AddYears(1) }
    return [pscustomobject]@{ Since = $since; Until = $until }
}

function Invoke-CalendarFirstLoad {
    # 予定のタブを初めて開いたとき: 候補の予定表の一覧を読んでから、予定を出す
    Initialize-GuiCalendarList
    Invoke-CalendarShow
}

function Invoke-CalendarShow([datetime]$today = [datetime]::Today) {
    $range = Get-GuiCalendarRange $today
    if ($range.Until -le $range.Since) {
        Show-GuiMessage '「まで」を「から」より後の日にしてください。'
        return
    }
    $found = Invoke-GuiAction 'Find-OlkitEvent' @{
        Since = $range.Since; Until = $range.Until; Who = $calWho.Text.Text.Trim(); Query = $calQuery.Text.Trim(); Limit = 1000
    }
    if (-not $found) { return }
    $calText.Text = ''
    $calList.BeginUpdate()
    $calList.Items.Clear()
    $hide = -not $found.mine
    $upcoming = -1
    foreach ($e in $found.items) {
        $when = if ($e.allDay) { '終日' } else { "$($e.start.Substring(11))-$($e.end.Substring(11))" }
        $subject = if ($e.private -and $hide) { '（非公開）' } else { $e.subject }
        $state = @(if ($e.response) { $e.response }) + @($e.busy) + @(if ($e.recurring) { '繰り返し' }) + @(if ($e.overlaps) { '重なり' })
        if ($upcoming -lt 0 -and [datetime]$e.end -gt $today) { $upcoming = $calList.Items.Count }
        Add-GuiRow $calList @($e.start.Substring(0, 10), $when, $subject, $e.location, ($state -join '・')) $e.id
    }
    $calList.EndUpdate()
    # 過去の予定も並ぶので、今日以降の最初の予定を選んで見える位置に出す
    if ($upcoming -lt 0) { $upcoming = $calList.Items.Count - 1 }
    if ($upcoming -ge 0) {
        $calList.Items[$upcoming].Selected = $true
        $calList.Items[$upcoming].EnsureVisible()
    }
    $more = if ($found.more) { '（ほかにもあります。語か、から・まで で絞ってください）' } else { '' }
    $form.Text = "$title - $($found.owner)の予定 $($found.items.Count) 件$more"
}

function Invoke-CalendarToday {
    $calFrom.Value = [datetime]::Today; $calFrom.Checked = $true
    $calUntil.Value = [datetime]::Today; $calUntil.Checked = $true
    $calQuery.Text = ''
    Invoke-CalendarShow
}

function Format-GuiEventDetail($e) {
    $start = [datetime]$e.start
    $end = [datetime]$e.end
    $when = if ($e.allDay) { "$($start.ToString('M/d（ddd）', $ja)) 終日" }
    elseif ($end.Date -eq $start.Date) { "$($start.ToString('M/d（ddd） HH:mm', $ja))-$($end.ToString('HH:mm'))" }
    else { "$($start.ToString('M/d（ddd） HH:mm', $ja)) 〜 $($end.ToString('M/d（ddd） HH:mm', $ja))" }
    $lines = @("件名: $($e.subject)", "日時: $when")
    if ($e.recurring) { $lines += '繰り返し: 日時は元の予定（最初の回）のもの。各回の日時は上の一覧で見る' }
    if ($e.location) { $lines += "場所: $($e.location)" }
    if ($e.canceled) { $lines += '状態: 中止' } elseif ($e.response) { $lines += "自分の返事: $($e.response)" }
    if ($e.organizer) { $lines += "主催: $($e.organizer)" }
    if ($e.required) { $lines += "出席者: $($e.required)" }
    if ($e.optional) { $lines += "任意の出席者: $($e.optional)" }
    if ($e.attachments.Count -gt 0) { $lines += "添付: $($e.attachments -join ', ')" }
    if ($e.body.Trim()) { $lines += @('', $e.body.TrimEnd()) }
    return ($lines -join "`r`n") -replace "(?<!`r)`n", "`r`n"
}

function Show-CalendarDetail([string]$id) {
    $entry = Invoke-GuiAction 'Get-OlkitEntry' @{ Id = $id }
    if ($entry) { $calText.Text = Format-GuiEventDetail $entry }
}

# 矢印で続けて動かしている間は読まず、止まってから読む
$calPreviewTimer = New-Object Windows.Forms.Timer
$calPreviewTimer.Interval = 350
$calPreviewTimer.Add_Tick({
        if ($script:guiBusy) { return }
        $calPreviewTimer.Stop()
        $id = Get-GuiSelectedId $calList
        if ($id) { Show-CalendarDetail $id }
    })
$calList.Add_SelectedIndexChanged({ $calPreviewTimer.Stop(); if ($calList.SelectedItems.Count -gt 0) { $calPreviewTimer.Start() } })

$calQuery.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; Invoke-GuiWhenIdle { Invoke-CalendarShow } } })
# 予定のタブを初めて開いたときに読み込む
$script:calLoaded = $false
$tabs.Add_SelectedIndexChanged({
        if ($tabs.SelectedTab -eq $calTab -and -not $script:calLoaded) {
            $script:calLoaded = $true
            Invoke-GuiWhenIdle { Invoke-CalendarFirstLoad }
        } elseif ($tabs.SelectedTab -eq $calTab -or $tabs.SelectedTab -eq $freeTab) {
            # 名前の欄のあるタブに来たら、候補の一覧を読み直す（前回から 1 分たっていれば）
            Invoke-GuiWhenIdle { Initialize-GuiCalendarList -Refresh }
        }
    })
function Open-CalendarSelected {
    $id = Get-GuiSelectedId $calList
    if ($id) { $null = Invoke-GuiAction 'Open-OlkitItem' @{ Id = $id } }
}
$calList.Add_DoubleClick({ Invoke-GuiWhenIdle { Open-CalendarSelected } })

# ---- 空き時間 ----
$freeTab = New-Object Windows.Forms.TabPage('空き時間')
$freeNames = New-GuiPicker $freeTab 200 '名前を打って Enter で追加' $true { Get-GuiPersonCandidate }
$freeMinutes = New-GuiNumber 15 480 60 15
$freeDate = New-GuiDate $false
$freeDays = New-GuiNumber 1 31 5
$freeBetween = New-GuiText 90 '09:00-18:00'
$freeLunch = New-Object Windows.Forms.CheckBox
$freeLunch.Text = '昼休みを除く'; $freeLunch.AutoSize = $true; $freeLunch.Margin = '6,6,2,0'
$freeTentative = New-Object Windows.Forms.CheckBox
$freeTentative.Text = '仮の予定は空きとみなす'; $freeTentative.AutoSize = $true; $freeTentative.Margin = '6,6,2,0'
$freeFind = New-GuiButton '空いている時間を探す' { Invoke-FreeFind }
$freeBar = New-GuiBar @(
    @((New-GuiPair '相手' $freeNames.Panel)),
    @((New-GuiPair '長さ' $freeMinutes '分以上'), (New-GuiPair '期間' $freeDate 'から'), (New-GuiPair '' $freeDays '日間'), (New-GuiPair '時間帯' $freeBetween)),
    @($freeLunch, $freeTentative, $freeFind)
)
$freeList = New-GuiList @(@('日付', 130), @('時間', 160), @('長さ', 100))
$freeNote = New-Object Windows.Forms.Label
$freeNote.Dock = 'Bottom'; $freeNote.AutoSize = $false; $freeNote.Height = 40; $freeNote.Padding = '6,4,6,4'
$roomNames = New-GuiPicker $freeTab 200 '名前を打って Enter で追加' $true { Get-GuiRoomCandidate }
$roomDate = New-GuiDate $false
$roomTime = New-GuiText 60 '14:00'
$roomMinutes = New-GuiNumber 15 480 60 15
$roomFind = New-GuiButton '空いている部屋を探す' { Invoke-RoomFind }
$roomBar = New-GuiBar @(
    @((New-GuiPair '会議室' $roomNames.Panel)),
    @((New-GuiPair '日時' $roomDate), (New-GuiPair '' $roomTime 'から'), (New-GuiPair '長さ' $roomMinutes '分'), $roomFind)
)
$roomBar.BackColor = [Drawing.SystemColors]::ControlLight
$freeTab.Controls.Add($freeList)
$freeTab.Controls.Add($freeNote)
$freeTab.Controls.Add($roomBar)
$freeTab.Controls.Add($freeBar)

function Invoke-RoomFind {
    $names = Get-GuiPickedName $roomNames
    if ($names.Count -eq 0) { Show-GuiMessage '会議室の名前を入れてください。' 'info'; return }
    $time = [timespan]::Zero
    if (-not [timespan]::TryParse($roomTime.Text, [ref]$time)) { Show-GuiMessage '時刻は 14:00 の形で入れてください。'; return }
    $result = Invoke-GuiAction 'Find-OlkitFreeRoom' @{ Names = $names; At = $roomDate.Value.Date.Add($time); Minutes = [int]$roomMinutes.Value }
    if (-not $result) { return }
    $busyRooms = @($result.rooms | Where-Object { -not $_.free } | ForEach-Object { "$($_.name)（$($_.status)）" })
    $freeText = if ($result.free.Count -gt 0) { $result.free -join '、' } else { 'なし' }
    $freeNote.Text = "$($result.start)-$($result.end.Substring(11)) に空いている部屋: $freeText" + $(if ($busyRooms.Count -gt 0) { "。空いていない: $($busyRooms -join '、')" } else { '' })
}
$tabs.TabPages.Add($freeTab)
$freeNames.OnSubmit = { Invoke-FreeFind }
$roomNames.OnSubmit = { Invoke-RoomFind }

function Invoke-FreeFind {
    $names = Get-GuiPickedName $freeNames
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
}

# ---- 画面の設定を覚える ----
# 覚えるのは画面の設定だけ（フォルダ・日数・時間帯・ウィンドウの大きさなど）。メールや予定の中身・人の名前は書かない
if (-not $SettingsPath -and -not $Namespace -and $env:LOCALAPPDATA) {
    $SettingsPath = Join-Path $env:LOCALAPPDATA 'outlook-kit\settings.json'
}

function Set-GuiNumberValue($box, $value) {
    if ($null -eq $value) { return }
    $box.Value = [Math]::Max($box.Minimum, [Math]::Min($box.Maximum, [decimal]$value))
}

function Read-GuiSetting {
    if (-not $SettingsPath -or -not (Test-Path -LiteralPath $SettingsPath)) { return }
    try {
        $s = Get-Content -LiteralPath $SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
    } catch {
        return  # 壊れていたら既定のまま使う（次に閉じるときに書き直す）
    }
    $has = { param($name) $null -ne $s.PSObject.Properties[$name] }
    if (& $has 'width') { $form.Width = [Math]::Max(700, [int]$s.width); $form.Height = [Math]::Max(500, [int]$s.height) }
    if ((& $has 'maximized') -and $s.maximized) { $form.WindowState = 'Maximized' }
    if (& $has 'findDays') { Set-GuiNumberValue $findDays $s.findDays }
    if (& $has 'findFolder') { $findFolder.Text = [string]$s.findFolder }
    if (& $has 'mailFolder') { $mailFolder.Text = [string]$s.mailFolder }
    if (& $has 'freeMinutes') { Set-GuiNumberValue $freeMinutes $s.freeMinutes }
    if (& $has 'freeDays') { Set-GuiNumberValue $freeDays $s.freeDays }
    if (& $has 'freeBetween') { $freeBetween.Text = [string]$s.freeBetween }
    if (& $has 'freeLunch') { $freeLunch.Checked = [bool]$s.freeLunch }
    if (& $has 'freeTentative') { $freeTentative.Checked = [bool]$s.freeTentative }
    if (& $has 'roomMinutes') { Set-GuiNumberValue $roomMinutes $s.roomMinutes }
    if (& $has 'findSplit') { $script:savedFindSplit = [int]$s.findSplit }
    if (& $has 'calSplit') { $script:savedCalSplit = [int]$s.calSplit }
}

function Save-GuiSetting {
    if (-not $SettingsPath) { return }
    $bounds = if ($form.WindowState -eq 'Normal') { $form.Bounds } else { $form.RestoreBounds }
    $s = [ordered]@{
        width = $bounds.Width; height = $bounds.Height; maximized = $form.WindowState -eq 'Maximized'
        findDays = [int]$findDays.Value; findFolder = $findFolder.Text; mailFolder = $mailFolder.Text
        freeMinutes = [int]$freeMinutes.Value; freeDays = [int]$freeDays.Value; freeBetween = $freeBetween.Text
        freeLunch = $freeLunch.Checked; freeTentative = $freeTentative.Checked; roomMinutes = [int]$roomMinutes.Value
        findSplit = $findSplit.SplitterDistance; calSplit = $calSplit.SplitterDistance
    }
    try {
        $dir = Split-Path -Parent $SettingsPath
        if (-not (Test-Path -LiteralPath $dir)) { $null = New-Item -ItemType Directory -Path $dir }
        # 途中で落ちても前の設定が壊れないよう、別の名前に書いてから置き換える
        $temp = "$SettingsPath.tmp"
        [IO.File]::WriteAllText($temp, ($s | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
        Move-Item -LiteralPath $temp -Destination $SettingsPath -Force
    } catch {
        # 覚えられなくても画面は閉じる
        $null = $_
    }
}

$script:savedFindSplit = 300
$script:savedCalSplit = 330
Read-GuiSetting

if ($NoShow) {
    # テストが部品を触れるよう、閉じずに戻る
    Write-Output 'built'
    return
}
# 分割の位置は、画面の大きさが決まってからでないと設定できない
$form.Add_Shown({
        # 覚えていた位置が今の大きさに収まらなければ、既定のままにする
        try { $findSplit.SplitterDistance = $script:savedFindSplit } catch { $null = $_ }
        try { $calSplit.SplitterDistance = $script:savedCalSplit } catch { $null = $_ }
        # 行は折り返さないので、いちばん長い行が収まる幅より狭くしない
        $widest = 0
        foreach ($bar in @($findBar, $mailBar, $calBar, $freeBar, $roomBar)) { $widest = [Math]::Max($widest, $bar.GetPreferredSize([Drawing.Size]::Empty).Width) }
        $form.MinimumSize = [Drawing.Size]::new([Math]::Min($widest + 40, [Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Width), 480)
        $form.Activate()
        # 開いたらすぐ読み込み、絞り込みの欄で打てるようにする
        $null = $findText.Focus()
        Invoke-FindLoad
        # 名前の欄の候補に使う、追加してある予定表の一覧も読んでおく
        Initialize-GuiCalendarList
    })
[void]$form.ShowDialog()
# 応答しない Outlook を待っていたスレッドが残っていても、画面を閉じたらプロセスごと終える
[Environment]::Exit(0)
