# Claude через сетевой диск — окно чата для ПК без интернета.
# Вопрос -> inbox\<id>.ask.json, ответ <- outbox\<id>.answer.json (отвечает ПК с Claude, relay.py).
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$inbox = Join-Path $root 'inbox'; $outbox = Join-Path $root 'outbox'; $filesDir = Join-Path $root 'files'
foreach ($d in $inbox, $outbox, $filesDir) { if (-not (Test-Path $d)) { New-Item -ItemType Directory $d | Out-Null } }
$local = Join-Path $env:LOCALAPPDATA 'TolubayClaude'
if (-not (Test-Path $local)) { New-Item -ItemType Directory $local | Out-Null }
$histFile = Join-Path $local 'history.txt'; $convFile = Join-Path $local 'conv.txt'; $pendFile = Join-Path $local 'pending.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)

function NewId { (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + $env:COMPUTERNAME + '-' + ([guid]::NewGuid().ToString('N').Substring(0, 6)) }
if (Test-Path $convFile) { $script:conv = [IO.File]::ReadAllText($convFile).Trim() } else { $script:conv = '' }
if (-not $script:conv) { $script:conv = NewId; [IO.File]::WriteAllText($convFile, $script:conv) }
$script:pending = ''; if (Test-Path $pendFile) { $script:pending = [IO.File]::ReadAllText($pendFile).Trim() }
$script:attach = @()

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Claude Code (рабочий ПК)'; $form.Size = New-Object System.Drawing.Size(820, 680)
$form.StartPosition = 'CenterScreen'; $form.Font = New-Object System.Drawing.Font('Segoe UI', 10)

$hist = New-Object System.Windows.Forms.RichTextBox
$hist.ReadOnly = $true; $hist.BackColor = [System.Drawing.Color]::White; $hist.Dock = 'Fill'
$hist.Font = New-Object System.Drawing.Font('Segoe UI', 10.5)

$bottom = New-Object System.Windows.Forms.Panel; $bottom.Size = New-Object System.Drawing.Size($form.ClientSize.Width, 150); $bottom.Dock = 'Bottom'
$box = New-Object System.Windows.Forms.TextBox
$box.Multiline = $true; $box.ScrollBars = 'Vertical'; $box.Location = '8,8'; $box.Size = '650,100'
$box.Anchor = 'Top,Left,Right,Bottom'
$send = New-Object System.Windows.Forms.Button; $send.Text = 'Отправить'; $send.Location = '668,8'; $send.Size = '128,40'; $send.Anchor = 'Top,Right'
$att = New-Object System.Windows.Forms.Button; $att.Text = 'Файл…'; $att.Location = '668,54'; $att.Size = '128,26'; $att.Anchor = 'Top,Right'
$new = New-Object System.Windows.Forms.Button; $new.Text = 'Новый разговор'; $new.Location = '668,84'; $new.Size = '128,26'; $new.Anchor = 'Top,Right'
$stop = New-Object System.Windows.Forms.Button; $stop.Text = 'Стоп'; $stop.Location = '668,114'; $stop.Size = '128,26'; $stop.Anchor = 'Top,Right'; $stop.Enabled = $false
$status = New-Object System.Windows.Forms.Label; $status.Location = '8,116'; $status.Size = '650,26'; $status.Anchor = 'Left,Right,Bottom'
$status.ForeColor = [System.Drawing.Color]::DimGray
$bottom.Controls.AddRange(@($box, $send, $att, $new, $stop, $status))
$script:progShown = 0
$form.Controls.Add($hist); $form.Controls.Add($bottom)

function AddHist($who, $text, $color) {
    $hist.SelectionStart = $hist.TextLength
    $hist.SelectionColor = $color
    $hist.SelectionFont = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $hist.AppendText($who + "`r`n")
    $hist.SelectionColor = [System.Drawing.Color]::Black
    $hist.SelectionFont = New-Object System.Drawing.Font('Segoe UI', 10.5)
    $hist.AppendText(($text -replace "`r?`n", "`r`n") + "`r`n`r`n")
    $hist.ScrollToCaret()
    [IO.File]::AppendAllText($histFile, "### $who`r`n$text`r`n`r`n", $utf8)
}

function LoadHist {
    if (-not (Test-Path $histFile)) { return }
    $raw = [IO.File]::ReadAllText($histFile, $utf8)
    foreach ($part in ($raw -split '(?m)^### ')) {
        if (-not $part.Trim()) { continue }
        $nl = $part.IndexOf("`n"); if ($nl -lt 0) { continue }
        $who = $part.Substring(0, $nl).Trim(); $text = $part.Substring($nl + 1).TrimEnd()
        $color = if ($who -eq 'Вы') { [System.Drawing.Color]::SteelBlue } else { [System.Drawing.Color]::DarkOrange }
        $hist.SelectionColor = $color
        $hist.SelectionFont = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
        $hist.AppendText($who + "`r`n")
        $hist.SelectionColor = [System.Drawing.Color]::Black
        $hist.SelectionFont = New-Object System.Drawing.Font('Segoe UI', 10.5)
        $hist.AppendText($text + "`r`n`r`n")
    }
    $hist.ScrollToCaret()
}

function SetBusy($busy) { $send.Enabled = -not $busy; $att.Enabled = -not $busy; $new.Enabled = -not $busy; $stop.Enabled = $busy }

function AddStep($line) {
    $hist.SelectionStart = $hist.TextLength
    $hist.SelectionColor = [System.Drawing.Color]::Gray
    $hist.SelectionFont = New-Object System.Drawing.Font('Segoe UI', 9)
    $hist.AppendText($line + "`r`n")
    $hist.ScrollToCaret()
}

$stop.Add_Click({
    if ($script:pending) { [IO.File]::WriteAllText((Join-Path $inbox "$($script:pending).cancel"), 'stop'); $stop.Enabled = $false }
})

$send.Add_Click({
    $text = $box.Text.Trim()
    if (-not $text) { return }
    $id = NewId
    $names = @()
    if ($script:attach.Count) {
        $dst = Join-Path $filesDir $id; New-Item -ItemType Directory $dst | Out-Null
        foreach ($f in $script:attach) { Copy-Item -LiteralPath $f -Destination $dst; $names += [IO.Path]::GetFileName($f) }
    }
    $req = @{ id = $id; conv = $script:conv; text = $text; files = $names; pc = $env:COMPUTERNAME; user = $env:USERNAME }
    $tmp = Join-Path $inbox "$id.tmp"
    [IO.File]::WriteAllText($tmp, ($req | ConvertTo-Json), $utf8)
    Move-Item -LiteralPath $tmp -Destination (Join-Path $inbox "$id.ask.json")
    $shown = $text; if ($names.Count) { $shown += "`n[файлы: " + ($names -join ', ') + "]" }
    AddHist 'Вы' $shown ([System.Drawing.Color]::SteelBlue)
    $box.Clear(); $script:attach = @()
    $script:pending = $id; [IO.File]::WriteAllText($pendFile, $id); $script:progShown = 0
    SetBusy $true
})

$att.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog; $dlg.Multiselect = $true
    if ($dlg.ShowDialog() -eq 'OK') { $script:attach += $dlg.FileNames }
})

$new.Add_Click({
    $script:conv = NewId; [IO.File]::WriteAllText($convFile, $script:conv)
    $hist.Clear()
    if (Test-Path $histFile) { Move-Item $histFile (Join-Path $local ('history-' + (Get-Date -Format 'yyyy-MM-dd_HH-mm') + '.txt')) }
    $script:attach = @()
})

$box.Add_KeyDown({ if ($_.KeyCode -eq 'Enter' -and $_.Control) { $send.PerformClick(); $_.SuppressKeyPress = $true } })

$timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 2000
$timer.Add_Tick({
    $online = $false
    try {
        $h = [IO.File]::ReadAllText((Join-Path $root 'host.json'), $utf8) | ConvertFrom-Json
        $age = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() - [double]$h.time
        $online = $age -lt 60
    } catch {}
    if ($script:pending) {
        $prog = Join-Path $outbox "$($script:pending).progress.txt"
        if (Test-Path $prog) {
            try {
                $lines = [IO.File]::ReadAllLines($prog, $utf8)
                for ($i = $script:progShown; $i -lt $lines.Count; $i++) { AddStep $lines[$i] }
                $script:progShown = $lines.Count
            } catch {}
        }
        $ans = Join-Path $outbox "$($script:pending).answer.json"
        if (Test-Path $ans) {
            try {
                $a = [IO.File]::ReadAllText($ans, $utf8) | ConvertFrom-Json
                if ($a.error) { AddHist 'Ошибка' $a.error ([System.Drawing.Color]::Firebrick) }
                else { AddHist 'Claude' $a.text ([System.Drawing.Color]::DarkOrange) }
                $script:pending = ''; Remove-Item $pendFile -ErrorAction SilentlyContinue
                SetBusy $false
            } catch {}
        }
    }
    $files = if ($script:attach.Count) { '   Прикреплено файлов: ' + $script:attach.Count } else { '' }
    if ($script:pending) {
        if (Test-Path (Join-Path $inbox "$($script:pending).work.json")) { $status.Text = 'Claude работает…' + $files }
        elseif ($online) { $status.Text = 'Задание отправлено, ждём очереди…' + $files }
        else { $status.Text = 'Задание ждёт: рабочий ПК сейчас не на связи (начнёт, когда его включат).' + $files }
    } else {
        $status.Text = $(if ($online) { 'Рабочий ПК на связи. Ctrl+Enter — отправить.' } else { 'Рабочий ПК не на связи — задание можно отправить, выполнится позже.' }) + $files
    }
})

LoadHist
if ($script:pending) { SetBusy $true }
$timer.Start()
$form.Add_Shown({ $box.Focus() })
[void]$form.ShowDialog()
