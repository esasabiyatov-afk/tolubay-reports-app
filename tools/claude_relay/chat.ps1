# Claude через сетевой диск — окно чата для ПК без интернета.
# Вопрос -> inbox\<id>.ask.json, ответ <- outbox\<id>.answer.json (отвечает ПК с Claude, relay.py).
# Задания можно отправлять подряд — они встают в очередь и выполняются по одному.
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
public static class Flash {
    [StructLayout(LayoutKind.Sequential)] struct FLASHWINFO { public uint cbSize; public IntPtr hwnd; public uint dwFlags; public uint uCount; public uint dwTimeout; }
    [DllImport("user32.dll")] static extern bool FlashWindowEx(ref FLASHWINFO fi);
    // мигать на панели задач, пока окно не откроют (звука на этих ПК нет)
    public static void Until(IntPtr h) { var f = new FLASHWINFO(); f.cbSize = (uint)Marshal.SizeOf(f); f.hwnd = h; f.dwFlags = 3 | 12; FlashWindowEx(ref f); }
}
'@

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$inbox = Join-Path $root 'inbox'; $outbox = Join-Path $root 'outbox'; $filesDir = Join-Path $root 'files'
foreach ($d in $inbox, $outbox, $filesDir) { if (-not (Test-Path $d)) { New-Item -ItemType Directory $d | Out-Null } }
$local = Join-Path $env:LOCALAPPDATA 'TolubayClaude'
if (-not (Test-Path $local)) { New-Item -ItemType Directory $local | Out-Null }
$histFile = Join-Path $local 'history.txt'; $convFile = Join-Path $local 'conv.txt'; $pendFile = Join-Path $local 'pending.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
$title = 'Claude Code (рабочий ПК)'

# помощник: Claude с рабочего ПК выполняет команды на этом ПК (remote_agent.py); сам включается и при входе в Windows
try {
    $pyw = Join-Path (Split-Path -Parent $root) 'runtime\pythonw.exe'; $agent = Join-Path $root 'remote_agent.py'
    $lnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'Tolubay helper.lnk'
    if ((Test-Path $agent) -and -not (Test-Path $lnk)) {
        $ws = New-Object -ComObject WScript.Shell; $sc = $ws.CreateShortcut($lnk)
        $sc.TargetPath = $pyw; $sc.Arguments = "`"$agent`""; $sc.WorkingDirectory = $root; $sc.Save()
    }
    $tc = New-Object System.Net.Sockets.TcpClient
    try { $tc.Connect('127.0.0.1', 8796); $up = $true } catch { $up = $false } finally { $tc.Close() }
    if (-not $up -and (Test-Path $agent)) { Start-Process -FilePath $pyw -ArgumentList "`"$agent`"" -WorkingDirectory $root }
} catch { }

# чтение файлов с R:, не мешая рабочему ПК их перезаписывать (FileShare ReadWrite+Delete)
function ReadShared($path) {
    $fs = New-Object System.IO.FileStream($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]'ReadWrite, Delete')
    try { $sr = New-Object System.IO.StreamReader($fs, $utf8); $sr.ReadToEnd() } finally { $fs.Dispose() }
}

# время в секундах с 1970 — без DateTimeOffset.FromUnixTimeSeconds (его нет в .NET 4.5 на Windows 8.1)
$epoch = New-Object DateTime(1970, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)
function UnixNow { ([DateTime]::UtcNow - $epoch).TotalSeconds }
function FromUnix($s) { $epoch.AddSeconds([double]$s).ToLocalTime() }

function NewId { (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + $env:COMPUTERNAME + '-' + ([guid]::NewGuid().ToString('N').Substring(0, 6)) }
if (Test-Path $convFile) { $script:conv = [IO.File]::ReadAllText($convFile).Trim() } else { $script:conv = '' }
if (-not $script:conv) { $script:conv = NewId; [IO.File]::WriteAllText($convFile, $script:conv) }

# очередь заданий: строки «id<TAB>начало текста»; первое — выполняется (или ждёт), остальные ждут
$script:queue = New-Object System.Collections.ArrayList
if (Test-Path $pendFile) {
    foreach ($l in [IO.File]::ReadAllLines($pendFile, $utf8)) { if ($l.Trim()) { [void]$script:queue.Add($l) } }
}
function QId($i) { ($script:queue[$i] -split "`t", 2)[0] }
function QText($i) { $p = $script:queue[$i] -split "`t", 2; if ($p.Count -gt 1) { $p[1] } else { '' } }
function SaveQueue { [IO.File]::WriteAllLines($pendFile, [string[]]$script:queue.ToArray(), $utf8) }
function Current { if ($script:queue.Count) { QId 0 } else { '' } }
$script:attach = New-Object System.Collections.ArrayList; $script:shownFiles = @(); $script:progShown = 0

$form = New-Object System.Windows.Forms.Form
$form.Text = $title; $form.Size = New-Object System.Drawing.Size(820, 680)
$form.StartPosition = 'CenterScreen'; $form.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$form.Add_Activated({ $form.Text = $title })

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
.file { margin: 4px 0; } .save { font-size: 12px; margin-left: 8px; }
img { max-width: 100%; border: 1px solid #ccc; margin: 4px 0; cursor: pointer; display: block; }
a { color: #1a5fb4; }
</style></head><body></body></html>
"@
$hist.Add_DocumentCompleted({ if (-not $script:ready) { $script:ready = $true; LoadHist } })
$hist.Add_Navigating({
    if (-not $script:ready) { return }
    $_.Cancel = $true
    $m = [regex]::Match($_.Url.ToString(), '(open|save)/(\d+)')
    if (-not $m.Success) { return }
    $f = $script:links[[int]$m.Groups[2].Value]
    if (-not (Test-Path -LiteralPath $f)) {
        [System.Windows.Forms.MessageBox]::Show('Файла уже нет (рабочий ПК хранит их 7 дней).') | Out-Null; return
    }
    if ($m.Groups[1].Value -eq 'open') { Start-Process -FilePath $f; return }
    # «сохранить к себе»
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.FileName = [IO.Path]::GetFileName($f); $dlg.Filter = 'Все файлы|*.*'
    if ($dlg.ShowDialog($form) -eq 'OK') { Copy-Item -LiteralPath $f -Destination $dlg.FileName -Force }
})

$bottom = New-Object System.Windows.Forms.Panel; $bottom.Size = New-Object System.Drawing.Size($form.ClientSize.Width, 164); $bottom.Dock = 'Bottom'
$box = New-Object System.Windows.Forms.TextBox
$box.Multiline = $true; $box.ScrollBars = 'Vertical'; $box.Location = '8,8'; $box.Size = '650,100'
$box.Anchor = 'Top,Left,Right,Bottom'
$send = New-Object System.Windows.Forms.Button; $send.Text = 'Отправить'; $send.Location = '668,8'; $send.Size = '128,32'; $send.Anchor = 'Top,Right'
$att = New-Object System.Windows.Forms.Button; $att.Text = 'Файл…'; $att.Location = '668,44'; $att.Size = '128,26'; $att.Anchor = 'Top,Right'
$chats = New-Object System.Windows.Forms.Button; $chats.Text = 'Чаты…'; $chats.Location = '668,72'; $chats.Size = '128,26'; $chats.Anchor = 'Top,Right'
$new = New-Object System.Windows.Forms.Button; $new.Text = 'Новый разговор'; $new.Location = '668,100'; $new.Size = '128,26'; $new.Anchor = 'Top,Right'
$stop = New-Object System.Windows.Forms.Button; $stop.Text = 'Стоп'; $stop.Location = '668,128'; $stop.Size = '128,26'; $stop.Anchor = 'Top,Right'; $stop.Enabled = $false
# строка под полем: очередь (слева) и вложения (справа) — щелчок открывает/убирает
$queueLink = New-Object System.Windows.Forms.LinkLabel; $queueLink.Location = '8,111'; $queueLink.Size = '320,20'; $queueLink.Anchor = 'Left,Bottom'
$attLink = New-Object System.Windows.Forms.LinkLabel; $attLink.Location = '334,111'; $attLink.Size = '324,20'; $attLink.Anchor = 'Left,Right,Bottom'
$attLink.TextAlign = 'TopRight'
$status = New-Object System.Windows.Forms.Label; $status.Location = '8,134'; $status.Size = '420,24'; $status.Anchor = 'Left,Right,Bottom'
$status.ForeColor = [System.Drawing.Color]::DimGray
# модель и усилие для заданий (запоминаются на этом ПК)
$modelBox = New-Object System.Windows.Forms.ComboBox; $modelBox.DropDownStyle = 'DropDownList'
$modelBox.Location = '434,131'; $modelBox.Size = '112,26'; $modelBox.Anchor = 'Right,Bottom'
[void]$modelBox.Items.AddRange(@('Модель', 'opus', 'sonnet', 'haiku'))
$effortBox = New-Object System.Windows.Forms.ComboBox; $effortBox.DropDownStyle = 'DropDownList'
$effortBox.Location = '550,131'; $effortBox.Size = '108,26'; $effortBox.Anchor = 'Right,Bottom'
[void]$effortBox.Items.AddRange(@('Усилие', 'low', 'medium', 'high', 'xhigh', 'max'))
$prefFile = Join-Path $local 'prefs.txt'
$pref = if (Test-Path $prefFile) { @([IO.File]::ReadAllText($prefFile).Split('|')) } else { @('', '') }
$modelBox.SelectedIndex = [Math]::Max(0, $modelBox.Items.IndexOf($pref[0]))
$effortBox.SelectedIndex = [Math]::Max(0, $effortBox.Items.IndexOf($(if ($pref.Count -gt 1) { $pref[1] } else { '' })))
function Opt($cb) { if ($cb.SelectedIndex -gt 0) { [string]$cb.SelectedItem } else { '' } }
$savePref = { [IO.File]::WriteAllText($prefFile, (Opt $modelBox) + '|' + (Opt $effortBox)) }
$modelBox.Add_SelectedIndexChanged($savePref); $effortBox.Add_SelectedIndexChanged($savePref)
$bottom.Controls.AddRange(@($box, $send, $att, $chats, $new, $stop, $queueLink, $attLink, $status, $modelBox, $effortBox))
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
    $save = "<a class=`"save`" href=`"http://save/$i`">сохранить к себе…</a>"
    if (@('.png', '.jpg', '.jpeg', '.gif', '.bmp') -contains $ext -and (Test-Path -LiteralPath $path) -and (Get-Item -LiteralPath $path).Length -lt 8MB) {
        $mime = if ($ext -eq '.png') { 'image/png' } elseif ($ext -eq '.gif') { 'image/gif' } elseif ($ext -eq '.bmp') { 'image/bmp' } else { 'image/jpeg' }
        $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($path))
        return "<div class=`"file`"><a href=`"http://open/$i`" title=`"$name — открыть целиком`"><img src=`"data:$mime;base64,$b64`"></a>$save</div>"
    }
    return "<div class=`"file`">&#128206; <a href=`"http://open/$i`">$name</a>$save</div>"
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

# картинки и файлы, которые Claude положил для текущего задания (outbox\<id>-files)
function ShowNewFiles {
    $d = Join-Path $outbox "$(Current)-files"
    if (-not (Current) -or -not (Test-Path $d)) { return }
    foreach ($f in Get-ChildItem -LiteralPath $d -File | Sort-Object LastWriteTime) {
        if ($script:shownFiles -contains $f.FullName) { continue }
        if ((Get-Date) - $f.LastWriteTime -lt [TimeSpan]::FromSeconds(2)) { continue }  # ещё пишется
        $script:shownFiles += $f.FullName
        AddHist 'Файл' $f.FullName
    }
}

# пока есть задания в очереди — разговор не переключаем; «Отправить» работает всегда (встаёт в очередь)
function UpdateButtons {
    $busy = $script:queue.Count -gt 0
    $new.Enabled = -not $busy; $chats.Enabled = -not $busy; $stop.Enabled = $busy
    $waiting = $script:queue.Count - 1
    $queueLink.Text = if ($waiting -gt 0) { "В очереди ещё заданий: $waiting — посмотреть/убрать" } else { '' }
    $names = @($script:attach | ForEach-Object { [IO.Path]::GetFileName($_) })
    $attLink.Text = if ($names.Count) { 'Вложения: ' + ($names -join ', ') + ' — убрать' } else { '' }
}

function AddAttach($path) { if (-not $script:attach.Contains($path)) { [void]$script:attach.Add($path) }; UpdateButtons }

$attLink.Add_LinkClicked({ $script:attach.Clear(); UpdateButtons })

$queueLink.Add_LinkClicked({
    $dlg = New-Object System.Windows.Forms.Form; $dlg.Text = 'Очередь заданий'; $dlg.Size = New-Object System.Drawing.Size(560, 360)
    $dlg.StartPosition = 'CenterParent'; $dlg.Font = $form.Font
    $lb = New-Object System.Windows.Forms.ListBox; $lb.Dock = 'Fill'; $lb.IntegralHeight = $false
    for ($i = 1; $i -lt $script:queue.Count; $i++) { [void]$lb.Items.Add("$i.  $(QText $i)") }
    $rm = New-Object System.Windows.Forms.Button; $rm.Text = 'Убрать выбранное из очереди'; $rm.Dock = 'Bottom'; $rm.Height = 34
    $rm.Add_Click({
        $k = $lb.SelectedIndex + 1
        if ($k -lt 1) { return }
        $ask = Join-Path $inbox "$(QId $k).ask.json"
        try { Remove-Item -LiteralPath $ask -ErrorAction Stop } catch {
            [System.Windows.Forms.MessageBox]::Show('Это задание уже начато — его можно остановить кнопкой «Стоп».') | Out-Null; return
        }
        AddStep "(убрано из очереди: $(QText $k))"
        $script:queue.RemoveAt($k); SaveQueue; $lb.Items.RemoveAt($k - 1); UpdateButtons
    })
    $dlg.Controls.Add($lb); $dlg.Controls.Add($rm)
    [void]$dlg.ShowDialog($form)
})

$stop.Add_Click({
    if (Current) { [IO.File]::WriteAllText((Join-Path $inbox "$(Current).cancel"), 'stop'); $stop.Enabled = $false }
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
    if ($script:queue.Count) { $shown += "`n(в очереди — начнётся после текущего задания)" }
    AddHist 'Вы' $shown
    $box.Clear(); $script:attach.Clear()
    if (-not $script:queue.Count) { $script:progShown = 0; $script:shownFiles = @() }
    $one = $text -replace '\s+', ' '; [void]$script:queue.Add("$id`t" + $one.Substring(0, [Math]::Min(80, $one.Length)))
    SaveQueue; UpdateButtons
})

$att.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog; $dlg.Multiselect = $true
    if ($dlg.ShowDialog() -eq 'OK') { foreach ($f in $dlg.FileNames) { AddAttach $f } }
})

# Ctrl+V: снимок экрана (Win+Shift+S) или скопированные в Проводнике файлы — сразу во вложения
$box.Add_KeyDown({
    if ($_.KeyCode -eq 'Enter' -and $_.Control) { $send.PerformClick(); $_.SuppressKeyPress = $true; return }
    if ($_.KeyCode -eq 'V' -and $_.Control) {
        if ([System.Windows.Forms.Clipboard]::ContainsImage()) {
            $png = Join-Path $local ('снимок-' + (Get-Date -Format 'HH-mm-ss') + '.png')
            [System.Windows.Forms.Clipboard]::GetImage().Save($png, [System.Drawing.Imaging.ImageFormat]::Png)
            AddAttach $png; $_.SuppressKeyPress = $true
        } elseif ([System.Windows.Forms.Clipboard]::ContainsFileDropList()) {
            foreach ($f in [System.Windows.Forms.Clipboard]::GetFileDropList()) { if (Test-Path -LiteralPath $f -PathType Leaf) { AddAttach $f } }
            $_.SuppressKeyPress = $true
        }
    }
})

function StartConv($conv) {
    $script:conv = $conv; [IO.File]::WriteAllText($convFile, $conv)
    if ($script:ready) { $hist.Document.Body.InnerHtml = '' }; $script:links.Clear()
    if (Test-Path $histFile) { Move-Item $histFile (Join-Path $local ('history-' + (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss') + '.txt')) }
    $script:attach.Clear(); UpdateButtons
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
        $when = (FromUnix $c.time).ToString('dd.MM HH:mm')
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

$timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 2000
$timer.Add_Tick({
    # окно открылось как запасное (новое сломалось) — сказать в ленте один раз
    if ($global:ChatBroken -and $script:ready) { Put "<div class=`"who Ошибка`">Окно чата</div><div class=`"txt`">$(Enc $global:ChatBroken)</div>"; $global:ChatBroken = '' }
    # предупреждение сторожа рабочего ПК (новая версия «почтальона» упала — работает запасная)
    $warn = ''
    try {
        $n = (ReadShared (Join-Path $root 'notice.json')) | ConvertFrom-Json
        $warn = [string]$n.text
        if ($warn -and $script:ready -and [string]$n.time -ne $script:noticeSeen) {
            $script:noticeSeen = [string]$n.time; [IO.File]::WriteAllText($seenFile, $script:noticeSeen)
            Put "<div class=`"who Ошибка`">Рабочий ПК</div><div class=`"txt`">$(Enc $warn)</div>"
        }
    } catch {}
    $online = $false; $limit = ''
    try {
        $h = (ReadShared (Join-Path $root 'host.json')) | ConvertFrom-Json
        $now = UnixNow
        $online = ($now - [double]$h.time) -lt 60
        if ($h.limit_until -and [double]$h.limit_until -gt $now) {
            $limit = (FromUnix $h.limit_until).ToString('HH:mm')
        }
    } catch {}
    # текущее задание: ход работы, файлы, ответ; готово — следующее в очереди
    while (Current) {
        $cur = Current
        $prog = Join-Path $outbox "$cur.progress.txt"
        if (Test-Path $prog) {
            try {
                $lines = @((ReadShared $prog) -split "`r?`n" | Where-Object { $_ -ne '' })
                for ($i = $script:progShown; $i -lt $lines.Count; $i++) { AddStep $lines[$i] }
                $script:progShown = $lines.Count
            } catch {}
        }
        ShowNewFiles
        $ans = Join-Path $outbox "$cur.answer.json"
        if (-not (Test-Path $ans)) { break }
        try { $a = (ReadShared $ans) | ConvertFrom-Json } catch { break }
        ShowNewFiles
        if ($a.error) { AddHist 'Ошибка' $a.error } else { AddHist 'Claude' $a.text }
        $script:queue.RemoveAt(0); SaveQueue
        $script:progShown = 0; $script:shownFiles = @()
        if (-not $form.ContainsFocus) { $form.Text = 'ГОТОВО — ' + $title; [Flash]::Until($form.Handle) }
    }
    UpdateButtons
    if ($limit) {
        $status.Text = "Лимит Claude исчерпан — задания продолжатся сами около $limit."
    } elseif ($warn -and -not (Current)) {
        $status.Text = 'Работает запасная версия «почтальона» — подробности в ленте.'
    } elseif (Current) {
        if (Test-Path (Join-Path $inbox "$(Current).work.json")) { $status.Text = 'Claude работает…' }
        elseif ($online) { $status.Text = 'Задание отправлено, ждём очереди…' }
        else { $status.Text = 'Задание ждёт: рабочий ПК сейчас не на связи (начнёт, когда его включат).' }
    } else {
        $status.Text = if ($online) { 'На связи. Ctrl+Enter — отправить, Ctrl+V — снимок.' } else { 'Рабочий ПК не на связи — задание можно отправить, выполнится позже.' }
    }
})

$seenFile = Join-Path $local 'notice-seen.txt'
$script:noticeSeen = if (Test-Path $seenFile) { [IO.File]::ReadAllText($seenFile).Trim() } else { '' }
UpdateButtons
$timer.Start()
$form.Add_Shown({ $global:ChatShownOk = $true; $box.Focus() })  # окно открылось — запуск chat-start.ps1 сочтёт его рабочим
[void]$form.ShowDialog()
