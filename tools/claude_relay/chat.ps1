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

# чтение файлов с R:, не мешая рабочему ПК их перезаписывать (FileShare ReadWrite+Delete)
function ReadShared($path) {
    $fs = New-Object System.IO.FileStream($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]'ReadWrite, Delete')
    try { $sr = New-Object System.IO.StreamReader($fs, $utf8); $sr.ReadToEnd() } finally { $fs.Dispose() }
}

function NewId { (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + $env:COMPUTERNAME + '-' + ([guid]::NewGuid().ToString('N').Substring(0, 6)) }
if (Test-Path $convFile) { $script:conv = [IO.File]::ReadAllText($convFile).Trim() } else { $script:conv = '' }
if (-not $script:conv) { $script:conv = NewId; [IO.File]::WriteAllText($convFile, $script:conv) }
$script:pending = ''; if (Test-Path $pendFile) { $script:pending = [IO.File]::ReadAllText($pendFile).Trim() }
$script:attach = @(); $script:shownFiles = @()

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Claude Code (рабочий ПК)'; $form.Size = New-Object System.Drawing.Size(820, 680)
$form.StartPosition = 'CenterScreen'; $form.Font = New-Object System.Drawing.Font('Segoe UI', 10)

# лента переписки — HTML (встроенный браузер Windows), чтобы показывать картинки
$hist = New-Object System.Windows.Forms.WebBrowser
$hist.Dock = 'Fill'; $hist.IsWebBrowserContextMenuEnabled = $false; $hist.WebBrowserShortcutsEnabled = $true
$hist.ScriptErrorsSuppressed = $true
$script:ready = $false; $script:links = New-Object System.Collections.ArrayList
$hist.DocumentText = @"
<!DOCTYPE html><html><head><meta charset="utf-8"><meta http-equiv="X-UA-Compatible" content="IE=edge"><style>
body { font-family: 'Segoe UI', sans-serif; font-size: 14px; margin: 8px 10px; background: #fff; color: #111; }
.who { font-weight: bold; margin-top: 12px; }
.Вы { color: #4682b4; } .Claude { color: #e07b00; } .Ошибка { color: #b22222; }
.txt { white-space: pre-wrap; word-wrap: break-word; }
.step { color: #888; font-size: 12px; white-space: pre-wrap; word-wrap: break-word; }
img { max-width: 100%; border: 1px solid #ccc; margin: 4px 0; cursor: pointer; }
a { color: #1a5fb4; }
</style></head><body></body></html>
"@
$hist.Add_DocumentCompleted({ if (-not $script:ready) { $script:ready = $true; LoadHist } })
$hist.Add_Navigating({
    if (-not $script:ready) { return }
    $_.Cancel = $true
    $m = [regex]::Match($_.Url.ToString(), 'open/(\d+)')
    if ($m.Success) { $f = $script:links[[int]$m.Groups[1].Value]; if (Test-Path -LiteralPath $f) { Start-Process -FilePath $f } }
})
$bottom = New-Object System.Windows.Forms.Panel; $bottom.Size = New-Object System.Drawing.Size($form.ClientSize.Width, 164); $bottom.Dock = 'Bottom'
$box = New-Object System.Windows.Forms.TextBox
$box.Multiline = $true; $box.ScrollBars = 'Vertical'; $box.Location = '8,8'; $box.Size = '650,118'
$box.Anchor = 'Top,Left,Right,Bottom'
$send = New-Object System.Windows.Forms.Button; $send.Text = 'Отправить'; $send.Location = '668,8'; $send.Size = '128,32'; $send.Anchor = 'Top,Right'
$att = New-Object System.Windows.Forms.Button; $att.Text = 'Файл…'; $att.Location = '668,44'; $att.Size = '128,26'; $att.Anchor = 'Top,Right'
$chats = New-Object System.Windows.Forms.Button; $chats.Text = 'Чаты…'; $chats.Location = '668,72'; $chats.Size = '128,26'; $chats.Anchor = 'Top,Right'
$new = New-Object System.Windows.Forms.Button; $new.Text = 'Новый разговор'; $new.Location = '668,100'; $new.Size = '128,26'; $new.Anchor = 'Top,Right'
$stop = New-Object System.Windows.Forms.Button; $stop.Text = 'Стоп'; $stop.Location = '668,128'; $stop.Size = '128,26'; $stop.Anchor = 'Top,Right'; $stop.Enabled = $false
$status = New-Object System.Windows.Forms.Label; $status.Location = '8,132'; $status.Size = '420,26'; $status.Anchor = 'Left,Right,Bottom'
# модель и усилие для заданий (запоминаются на этом ПК)
$modelBox = New-Object System.Windows.Forms.ComboBox; $modelBox.DropDownStyle = 'DropDownList'
$modelBox.Location = '434,129'; $modelBox.Size = '112,26'; $modelBox.Anchor = 'Right,Bottom'
[void]$modelBox.Items.AddRange(@('Модель', 'opus', 'sonnet', 'haiku'))
$effortBox = New-Object System.Windows.Forms.ComboBox; $effortBox.DropDownStyle = 'DropDownList'
$effortBox.Location = '550,129'; $effortBox.Size = '108,26'; $effortBox.Anchor = 'Right,Bottom'
[void]$effortBox.Items.AddRange(@('Усилие', 'low', 'medium', 'high', 'xhigh', 'max'))
$prefFile = Join-Path $local 'prefs.txt'
$pref = if (Test-Path $prefFile) { @([IO.File]::ReadAllText($prefFile).Split('|')) } else { @('', '') }
$modelBox.SelectedIndex = [Math]::Max(0, $modelBox.Items.IndexOf($pref[0]))
$effortBox.SelectedIndex = [Math]::Max(0, $effortBox.Items.IndexOf($(if ($pref.Count -gt 1) { $pref[1] } else { '' })))
function Opt($cb) { if ($cb.SelectedIndex -gt 0) { [string]$cb.SelectedItem } else { '' } }
$savePref = { [IO.File]::WriteAllText($prefFile, (Opt $modelBox) + '|' + (Opt $effortBox)) }
$modelBox.Add_SelectedIndexChanged($savePref); $effortBox.Add_SelectedIndexChanged($savePref)
$status.ForeColor = [System.Drawing.Color]::DimGray
$bottom.Controls.AddRange(@($box, $send, $att, $chats, $new, $stop, $status, $modelBox, $effortBox))
$script:progShown = 0
$form.Controls.Add($hist); $form.Controls.Add($bottom)

function Enc($s) { [System.Net.WebUtility]::HtmlEncode([string]$s) }

function Put($html) {
    if (-not $script:ready) { return }
    $el = $hist.Document.CreateElement('div'); $el.InnerHtml = $html
    [void]$hist.Document.Body.AppendChild($el)
    $el.ScrollIntoView($false)
}

function FileHtml($path) {
    $i = $script:links.Add($path); $name = Enc ([IO.Path]::GetFileName($path))
    $ext = [IO.Path]::GetExtension($path).ToLower()
    if (@('.png', '.jpg', '.jpeg', '.gif', '.bmp') -contains $ext -and (Test-Path -LiteralPath $path) -and (Get-Item -LiteralPath $path).Length -lt 8MB) {
        $mime = if ($ext -eq '.png') { 'image/png' } elseif ($ext -eq '.gif') { 'image/gif' } elseif ($ext -eq '.bmp') { 'image/bmp' } else { 'image/jpeg' }
        $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($path))
        return "<a href=`"http://open/$i`" title=`"$name — открыть целиком`"><img src=`"data:$mime;base64,$b64`"></a>"
    }
    return "<div>&#128206; <a href=`"http://open/$i`">$name</a></div>"
}

function ShowEntry($who, $text) {
    if ($who -eq 'Файл') { Put (FileHtml $text.Trim()) }
    else { Put "<div class=`"who $who`">$(Enc $who)</div><div class=`"txt`">$(Enc $text)</div>" }
}

function AddHist($who, $text) {
    ShowEntry $who $text
    [IO.File]::AppendAllText($histFile, "### $who`r`n$text`r`n`r`n", $utf8)
}

function LoadHist {
    if (-not (Test-Path $histFile)) { return }
    $raw = [IO.File]::ReadAllText($histFile, $utf8)
    foreach ($part in ($raw -split '(?m)^### (?=(?:Вы|Claude|Ошибка|Файл)\r?$)')) {
        if (-not $part.Trim()) { continue }
        $nl = $part.IndexOf("`n"); if ($nl -lt 0) { continue }
        ShowEntry $part.Substring(0, $nl).Trim() $part.Substring($nl + 1).TrimEnd()
    }
}

function AddStep($line) { Put "<div class=`"step`">$(Enc $line)</div>" }

# картинки и файлы, которые Claude положил для задания (outbox\<id>-files)
function ShowNewFiles {
    $d = Join-Path $outbox "$($script:pending)-files"
    if (-not (Test-Path $d)) { return }
    foreach ($f in Get-ChildItem -LiteralPath $d -File | Sort-Object LastWriteTime) {
        if ($script:shownFiles -contains $f.FullName) { continue }
        if ((Get-Date) - $f.LastWriteTime -lt [TimeSpan]::FromSeconds(2)) { continue }  # ещё пишется
        $script:shownFiles += $f.FullName
        AddHist 'Файл' $f.FullName
    }
}

function SetBusy($busy) { $send.Enabled = -not $busy; $att.Enabled = -not $busy; $new.Enabled = -not $busy; $chats.Enabled = -not $busy; $stop.Enabled = $busy }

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
    $req = @{ id = $id; conv = $script:conv; text = $text; files = $names; pc = $env:COMPUTERNAME; user = $env:USERNAME; model = (Opt $modelBox); effort = (Opt $effortBox) }
    $tmp = Join-Path $inbox "$id.tmp"
    [IO.File]::WriteAllText($tmp, ($req | ConvertTo-Json), $utf8)
    Move-Item -LiteralPath $tmp -Destination (Join-Path $inbox "$id.ask.json")
    $shown = $text; if ($names.Count) { $shown += "`n[файлы: " + ($names -join ', ') + "]" }
    AddHist 'Вы' $shown
    $box.Clear(); $script:attach = @()
    $script:pending = $id; [IO.File]::WriteAllText($pendFile, $id); $script:progShown = 0; $script:shownFiles = @()
    SetBusy $true
})

$att.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog; $dlg.Multiselect = $true
    if ($dlg.ShowDialog() -eq 'OK') { $script:attach += $dlg.FileNames }
})

function StartConv($conv) {
    $script:conv = $conv; [IO.File]::WriteAllText($convFile, $conv)
    if ($script:ready) { $hist.Document.Body.InnerHtml = '' }; $script:links.Clear()
    if (Test-Path $histFile) { Move-Item $histFile (Join-Path $local ('history-' + (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss') + '.txt')) }
    $script:attach = @()
}

$new.Add_Click({ StartConv (NewId) })

$chats.Add_Click({
    $ix = Join-Path $root 'chats\index.json'
    if (-not (Test-Path $ix)) { [System.Windows.Forms.MessageBox]::Show('Список чатов ещё не готов — рабочий ПК выкладывает его раз в минуту.') | Out-Null; return }
    $list = @((ReadShared $ix) | ConvertFrom-Json | ForEach-Object { $_ })
    $dlg = New-Object System.Windows.Forms.Form; $dlg.Text = 'Чаты рабочего ПК'; $dlg.Size = New-Object System.Drawing.Size(640, 480)
    $dlg.StartPosition = 'CenterParent'; $dlg.Font = $form.Font
    $lb = New-Object System.Windows.Forms.ListBox; $lb.Dock = 'Fill'; $lb.IntegralHeight = $false
    foreach ($c in $list) {
        $when = [DateTimeOffset]::FromUnixTimeSeconds([long]$c.time).LocalDateTime.ToString('dd.MM HH:mm')
        [void]$lb.Items.Add("$when   $($c.title)")
    }
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = 'Открыть'; $ok.Dock = 'Bottom'; $ok.Height = 34
    $ok.Add_Click({ if ($lb.SelectedIndex -ge 0) { $dlg.DialogResult = 'OK' } })
    $lb.Add_DoubleClick({ if ($lb.SelectedIndex -ge 0) { $dlg.DialogResult = 'OK' } })
    $dlg.Controls.Add($lb); $dlg.Controls.Add($ok)
    if ($dlg.ShowDialog($form) -ne 'OK') { return }
    $c = $list[$lb.SelectedIndex]
    StartConv ('s:' + $c.id)
    $txt = Join-Path $root "chats\$($c.id).txt"
    if (Test-Path $txt) { [IO.File]::WriteAllText($histFile, (ReadShared $txt), $utf8) }
    LoadHist
    AddStep "(открыт чат «$($c.title)» — пишите, Claude продолжит с этим контекстом)"
})

$box.Add_KeyDown({ if ($_.KeyCode -eq 'Enter' -and $_.Control) { $send.PerformClick(); $_.SuppressKeyPress = $true } })

$timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 2000
$timer.Add_Tick({
    $online = $false; $limit = ''
    try {
        $h = (ReadShared (Join-Path $root 'host.json')) | ConvertFrom-Json
        $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        $online = ($now - [double]$h.time) -lt 60
        if ($h.limit_until -and [double]$h.limit_until -gt $now) {
            $limit = [DateTimeOffset]::FromUnixTimeSeconds([long]$h.limit_until).LocalDateTime.ToString('HH:mm')
        }
    } catch {}
    if ($script:pending) {
        $prog = Join-Path $outbox "$($script:pending).progress.txt"
        if (Test-Path $prog) {
            try {
                $lines = @((ReadShared $prog) -split "`r?`n" | Where-Object { $_ -ne '' })
                for ($i = $script:progShown; $i -lt $lines.Count; $i++) { AddStep $lines[$i] }
                $script:progShown = $lines.Count
            } catch {}
        }
        ShowNewFiles
        $ans = Join-Path $outbox "$($script:pending).answer.json"
        if (Test-Path $ans) {
            try {
                $a = (ReadShared $ans) | ConvertFrom-Json
                ShowNewFiles
                if ($a.error) { AddHist 'Ошибка' $a.error } else { AddHist 'Claude' $a.text }
                $script:pending = ''; Remove-Item $pendFile -ErrorAction SilentlyContinue
                SetBusy $false
            } catch {}
        }
    }
    $files = if ($script:attach.Count) { '   Прикреплено файлов: ' + $script:attach.Count } else { '' }
    if ($limit) {
        $status.Text = "Лимит Claude исчерпан — задания продолжатся сами около $limit." + $files
    } elseif ($script:pending) {
        if (Test-Path (Join-Path $inbox "$($script:pending).work.json")) { $status.Text = 'Claude работает…' + $files }
        elseif ($online) { $status.Text = 'Задание отправлено, ждём очереди…' + $files }
        else { $status.Text = 'Задание ждёт: рабочий ПК сейчас не на связи (начнёт, когда его включат).' + $files }
    } else {
        $status.Text = $(if ($online) { 'Рабочий ПК на связи. Ctrl+Enter — отправить.' } else { 'Рабочий ПК не на связи — задание можно отправить, выполнится позже.' }) + $files
    }
})

if ($script:pending) { SetBusy $true }
$timer.Start()
$form.Add_Shown({ $box.Focus() })
[void]$form.ShowDialog()
