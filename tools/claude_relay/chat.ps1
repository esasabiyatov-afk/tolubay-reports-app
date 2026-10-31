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
.step { color: #888; font-size: .85em; white-space: pre-wrap; word-wrap: break-word; }
.file { margin: 4px 0; } .save { font-size: .85em; margin-left: 8px; }
img { max-width: 100%; border: 1px solid #ccc; margin: 4px 0; cursor: pointer; display: block; }
a { color: #1a5fb4; }
#qbtn { position: absolute; display: none; background: #fff; border: 1px solid #aaa; padding: 3px 10px; font-size: 13px; }
</style>
<script>
// выделили текст в ленте — рядом кнопка «Ответить» (цитата уходит в поле ввода)
function getSel() {
  try {  // через копию выделенного: innerText сохраняет переносы между абзацами (String(selection) в IE — нет)
    var sel = window.getSelection(); if (!sel.rangeCount) return '';
    var d = document.createElement('div'); d.appendChild(sel.getRangeAt(0).cloneContents());
    var q = d.querySelectorAll('#qbtn'); for (var i = 0; i < q.length; i++) q[i].parentNode.removeChild(q[i]);
    d.style.position = 'absolute'; d.style.left = '-9999px'; document.body.appendChild(d);
    var s = d.innerText; document.body.removeChild(d);
    return (s || String(sel)).replace(/\r/g, '').replace(/\n{3,}/g, '\n\n');
  } catch (e) { return ''; }
}
function getQuote() {
  document.getElementById('qbtn').style.display = 'none';
  var s = getSel(); return s.replace(/\s+/g, '') ? s : (window.qsel || '');
}
document.onmouseup = function (ev) {
  ev = ev || window.event;
  var t = ev.target || ev.srcElement, x = ev.clientX, y = ev.clientY;
  if (t && t.parentNode && t.parentNode.id == 'qbtn') return;
  setTimeout(function () {
    var s = getSel(), b = document.getElementById('qbtn');
    if (s.replace(/\s+/g, '')) {
      window.qsel = s;
      var sc = document.documentElement.scrollTop || document.body.scrollTop;
      b.style.left = Math.max(0, Math.min(x + 4, document.body.clientWidth - 230)) + 'px';
      b.style.top = (y + sc + 14) + 'px'; b.style.display = 'block';
    } else { b.style.display = 'none'; }
  }, 10);
};
</script></head><body><div id="feed"></div>
<div id="qbtn"><a href="http://quote/0">&#8618; Ответить на выделенное</a></div></body></html>
"@
$hist.Add_DocumentCompleted({ if (-not $script:ready) { $script:ready = $true; ApplyFont; LoadHist } })

# цитата выделенного текста — в поле ввода, как «ответить» в Claude
function Quote {
    $q = [string]$hist.Document.InvokeScript('getQuote')
    if (-not $q.Trim()) { return }
    $lines = ($q.Trim() -split "\r?\n" | ForEach-Object { '> ' + $_ }) -join "`r`n"
    $pre = if ($box.Text.Trim()) { $box.Text.TrimEnd() + "`r`n`r`n" } else { '' }
    $box.Text = $pre + $lines + "`r`n`r`n"; $box.SelectionStart = $box.Text.Length; $box.Focus()
}
$menu = New-Object System.Windows.Forms.ContextMenuStrip
[void]$menu.Items.Add('Копировать', $null, { [void]$hist.Document.ExecCommand('Copy', $false, $null) })
[void]$menu.Items.Add('Ответить на выделенное', $null, { Quote })
$hist.ContextMenuStrip = $menu
$hist.Add_Navigating({
    if (-not $script:ready) { return }
    $_.Cancel = $true
    $m = [regex]::Match($_.Url.ToString(), '(open|save|quote)/(\d+)')
    if (-not $m.Success) { return }
    if ($m.Groups[1].Value -eq 'quote') { Quote; return }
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
$status = New-Object System.Windows.Forms.Label; $status.Location = '8,134'; $status.Size = '650,24'; $status.Anchor = 'Left,Right,Bottom'
$status.ForeColor = [System.Drawing.Color]::DimGray
$bottom.Controls.AddRange(@($box, $send, $att, $chats, $new, $stop, $queueLink, $attLink, $status))

# верхняя панель, как в Claude: модель, усилие, «Сжать чат» и размер чата, шрифт, расход лимита
$top = New-Object System.Windows.Forms.FlowLayoutPanel; $top.Dock = 'Top'; $top.AutoSize = $true
$top.AutoSizeMode = 'GrowAndShrink'; $top.WrapContents = $true; $top.Padding = '4,4,4,2'
function Combo($w, $items, $values) {
    $cb = New-Object System.Windows.Forms.ComboBox; $cb.DropDownStyle = 'DropDownList'; $cb.Width = $w
    [void]$cb.Items.AddRange($items); $cb.Tag = $values; $cb
}
$modelBox = Combo 230 @('Модель: обычная', 'Opus 5.5 — самая умная', 'Sonnet 5.5 — быстрее и экономнее', 'Haiku 4.5 — самая экономная') @('', 'opus', 'sonnet', 'haiku')
$effortBox = Combo 190 @('Усилие: обычное', 'низкое (low)', 'среднее (medium)', 'высокое (high)', 'очень высокое (xhigh)', 'максимум (max)') @('', 'low', 'medium', 'high', 'xhigh', 'max')
$compact = New-Object System.Windows.Forms.Button; $compact.Text = 'Сжать чат'; $compact.AutoSize = $true
$ctxLabel = New-Object System.Windows.Forms.Label; $ctxLabel.AutoSize = $true; $ctxLabel.Margin = '3,7,10,0'
$fontBtn = New-Object System.Windows.Forms.Button; $fontBtn.Text = 'Шрифт…'; $fontBtn.AutoSize = $true
$usage = New-Object System.Windows.Forms.Label; $usage.AutoSize = $true; $usage.Margin = '6,7,3,0'
$tips = New-Object System.Windows.Forms.ToolTip
$tips.SetToolTip($compact, 'Claude кратко перескажет разговор сам себе: суть останется, а каждое следующее сообщение станет дешевле для лимита.')
$tips.SetToolTip($usage, 'Сколько лимита подписки Claude уже потрачено (как /usage в Claude Code).')
$top.Controls.AddRange(@($modelBox, $effortBox, $compact, $ctxLabel, $fontBtn, $usage))
$form.Controls.Add($hist); $form.Controls.Add($bottom); $form.Controls.Add($top)

# настройки этого ПК: модель|усилие|шрифт|размер
$prefFile = Join-Path $local 'prefs.txt'
$pref = if (Test-Path $prefFile) { @([IO.File]::ReadAllText($prefFile).Split('|')) } else { @() }
function PrefAt($i) { if ($pref.Count -gt $i) { $pref[$i] } else { '' } }
$modelBox.SelectedIndex = [Math]::Max(0, [array]::IndexOf($modelBox.Tag, (PrefAt 0)))
$effortBox.SelectedIndex = [Math]::Max(0, [array]::IndexOf($effortBox.Tag, (PrefAt 1)))
$script:font = $form.Font
try { if (PrefAt 2) { $script:font = New-Object System.Drawing.Font((PrefAt 2), [single](PrefAt 3)) } } catch {}
function Opt($cb) { [string]$cb.Tag[[Math]::Max(0, $cb.SelectedIndex)] }
function SavePref { [IO.File]::WriteAllText($prefFile, ((Opt $modelBox), (Opt $effortBox), $script:font.Name, [string]$script:font.SizeInPoints) -join '|') }
$modelBox.Add_SelectedIndexChanged({ SavePref }); $effortBox.Add_SelectedIndexChanged({ SavePref })

# шрифт ленты и поля ввода
function ApplyFont {
    $box.Font = $script:font
    if ($script:ready) { $hist.Document.Body.Style = "font-family: '$($script:font.Name)', sans-serif; font-size: $($script:font.SizeInPoints)pt" }
}
$fontBtn.Add_Click({
    $fd = New-Object System.Windows.Forms.FontDialog; $fd.Font = $script:font; $fd.ShowEffects = $false
    $fd.MinSize = 8; $fd.MaxSize = 28
    if ($fd.ShowDialog($form) -eq 'OK') { $script:font = $fd.Font; ApplyFont; SavePref }
})

function Enc($s) { [System.Net.WebUtility]::HtmlEncode([string]$s) }

function Put($html) {
    if (-not $script:ready) { return }
    $el = $hist.Document.CreateElement('div'); $el.InnerHtml = $html
    [void]$hist.Document.GetElementById('feed').AppendChild($el)
    $el.ScrollIntoView($false)
}

function FileHtml($path) {
    $i = $script:links.Add($path); $name = Enc ([IO.Path]::GetFileName($path))
    $ext = [IO.Path]::GetExtension($path).ToLower()
    $save = "<a class=`"save`" href=`"http://save/$i`">сохранить к себе…</a>"
    if (@('.png', '.jpg', '.jpeg', '.gif', '.bmp') -contains $ext -and (Test-Path -LiteralPath $path) -and (Get-Item -LiteralPath $path).Length -lt 8MB) {
        $mime = if ($ext -eq '.png') { 'image/png' } elseif ($ext -eq '.gif') { 'image/gif' } elseif ($ext -eq '.bmp') { 'image/bmp' } else { 'image/jpeg' }
        # картинку ещё дописывают/копируют (файл занят) — пара повторов, иначе просто ссылка, без окна ошибки
        $bytes = $null
        for ($try = 0; $try -lt 5 -and -not $bytes; $try++) {
            try {
                $fs = New-Object IO.FileStream($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
                try { $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms); $bytes = $ms.ToArray() } finally { $fs.Dispose() }
            } catch { $bytes = $null; Start-Sleep -Milliseconds 400 }
        }
        if ($bytes) {
            $b64 = [Convert]::ToBase64String($bytes)
            return "<div class=`"file`"><a href=`"http://open/$i`" title=`"$name — открыть целиком`"><img src=`"data:$mime;base64,$b64`"></a>$save</div>"
        }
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
function ShowNewFiles([switch]$All) {
    $d = Join-Path $outbox "$(Current)-files"
    if (-not (Current) -or -not (Test-Path $d)) { return }
    foreach ($f in Get-ChildItem -LiteralPath $d -File | Sort-Object LastWriteTime) {
        if ($script:shownFiles -contains $f.FullName) { continue }
        # ещё пишется — пропускаем до следующего раза; время файла ставит сервер, а часы этого ПК могут отставать
        # (на 03 — на 6,5 мин, 22.10.2026: файлы «из будущего» не показывались совсем), поэтому с ответом — все
        $age = ((Get-Date) - $f.LastWriteTime).TotalSeconds
        if (-not $All -and $age -ge 0 -and $age -lt 2) { continue }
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
    $attLink.Text = if ($names.Count) { "Вложения ($($names.Count)): " + ($names -join ', ') + ' — посмотреть/убрать' } else { '' }
    $tips.SetToolTip($attLink, ($script:attach -join "`n"))
}

function AddAttach($path) { if (-not $script:attach.Contains($path)) { [void]$script:attach.Add($path) }; UpdateButtons }

# вложения: список с просмотром, открыть / убрать одно / убрать все
$attLink.Add_LinkClicked({
    $dlg = New-Object System.Windows.Forms.Form; $dlg.Text = 'Вложения'; $dlg.Size = New-Object System.Drawing.Size(700, 460)
    $dlg.StartPosition = 'CenterParent'; $dlg.Font = $form.Font
    $lb = New-Object System.Windows.Forms.ListBox; $lb.Dock = 'Left'; $lb.Width = 260; $lb.IntegralHeight = $false
    foreach ($f in $script:attach) { [void]$lb.Items.Add([IO.Path]::GetFileName($f)) }
    $pic = New-Object System.Windows.Forms.PictureBox; $pic.Dock = 'Fill'; $pic.SizeMode = 'Zoom'
    $info = New-Object System.Windows.Forms.Label; $info.Dock = 'Fill'; $info.TextAlign = 'MiddleCenter'
    $btns = New-Object System.Windows.Forms.FlowLayoutPanel; $btns.Dock = 'Bottom'; $btns.Height = 40
    $open = New-Object System.Windows.Forms.Button; $open.Text = 'Открыть'; $open.AutoSize = $true
    $rm1 = New-Object System.Windows.Forms.Button; $rm1.Text = 'Убрать это'; $rm1.AutoSize = $true
    $rmAll = New-Object System.Windows.Forms.Button; $rmAll.Text = 'Убрать все'; $rmAll.AutoSize = $true
    $btns.Controls.AddRange(@($open, $rm1, $rmAll))
    $lb.Add_SelectedIndexChanged({
        if ($pic.Image) { $pic.Image.Dispose(); $pic.Image = $null }
        $info.Text = ''; $pic.Visible = $false
        if ($lb.SelectedIndex -lt 0) { return }
        $f = $script:attach[$lb.SelectedIndex]
        try { $pic.Image = [System.Drawing.Image]::FromStream((New-Object IO.MemoryStream(, [IO.File]::ReadAllBytes($f)))); $pic.Visible = $true }
        catch { $info.Text = "$([IO.Path]::GetFileName($f))`n$f`n$([Math]::Ceiling((Get-Item -LiteralPath $f).Length / 1KB)) КБ" }
    })
    $open.Add_Click({ if ($lb.SelectedIndex -ge 0) { Start-Process -FilePath $script:attach[$lb.SelectedIndex] } })
    $rm1.Add_Click({ $k = $lb.SelectedIndex; if ($k -ge 0) { $script:attach.RemoveAt($k); $lb.Items.RemoveAt($k); UpdateButtons } })
    $rmAll.Add_Click({ $script:attach.Clear(); UpdateButtons; $dlg.Close() })
    $dlg.Controls.AddRange(@($pic, $info, $lb, $btns))
    if ($lb.Items.Count) { $lb.SelectedIndex = 0 }
    [void]$dlg.ShowDialog($form)
    if ($pic.Image) { $pic.Image.Dispose() }
})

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

function SendTask($text, $shown) {
    $id = NewId
    $names = @(); $copies = @()
    if ($script:attach.Count) {
        $dst = Join-Path $filesDir $id; New-Item -ItemType Directory $dst | Out-Null
        foreach ($f in $script:attach) { Copy-Item -LiteralPath $f -Destination $dst; $names += [IO.Path]::GetFileName($f); $copies += Join-Path $dst ([IO.Path]::GetFileName($f)) }
    }
    $req = @{ id = $id; conv = $script:conv; text = $text; files = $names; pc = $env:COMPUTERNAME; user = $env:USERNAME; model = (Opt $modelBox); effort = (Opt $effortBox) }
    $tmp = Join-Path $inbox "$id.tmp"
    [IO.File]::WriteAllText($tmp, ($req | ConvertTo-Json), $utf8)
    Move-Item -LiteralPath $tmp -Destination (Join-Path $inbox "$id.ask.json")
    if ($script:queue.Count) { $shown += "`n(в очереди — начнётся после текущего задания)" }
    AddHist 'Вы' $shown
    foreach ($c in $copies) { AddHist 'Файл' $c }  # вложения видно в ленте (картинки — целиком)
    $script:attach.Clear()
    if (-not $script:queue.Count) { $script:progShown = 0; $script:shownFiles = @() }
    $one = $shown -replace '\s+', ' '; [void]$script:queue.Add("$id`t" + $one.Substring(0, [Math]::Min(80, $one.Length)))
    SaveQueue; UpdateButtons
}

$send.Add_Click({
    $text = $box.Text.Trim()
    if (-not $text) { return }
    SendTask $text $text; $box.Clear()
})

$compact.Add_Click({
    $keep = @($script:attach); $script:attach.Clear()  # вложения ждут обычного сообщения
    SendTask '/compact' '(сжать чат)'
    foreach ($f in $keep) { [void]$script:attach.Add($f) }; UpdateButtons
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
    if ($script:ready) { $hist.Document.GetElementById('feed').InnerHtml = '' }; $script:links.Clear()
    if (Test-Path $histFile) { Move-Item $histFile (Join-Path $local ('history-' + (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss') + '.txt')) }
    $script:attach.Clear(); UpdateButtons
}

$new.Add_Click({ StartConv (NewId) })

$chats.Add_Click({
    $ix = Join-Path $root 'chats\index.json'
    if (-not (Test-Path $ix)) { [System.Windows.Forms.MessageBox]::Show('Список чатов ещё не готов — рабочий ПК выкладывает его раз в минуту.') | Out-Null; return }
    $list = New-Object System.Collections.ArrayList
    foreach ($c in @((ReadShared $ix) | ConvertFrom-Json | ForEach-Object { $_ })) { [void]$list.Add($c) }
    $dlg = New-Object System.Windows.Forms.Form; $dlg.Text = 'Чаты рабочего ПК'; $dlg.Size = New-Object System.Drawing.Size(640, 480)
    $dlg.StartPosition = 'CenterParent'; $dlg.Font = $form.Font
    $lb = New-Object System.Windows.Forms.ListBox; $lb.Dock = 'Fill'; $lb.IntegralHeight = $false
    foreach ($c in $list) {
        $when = (FromUnix $c.time).ToString('dd.MM HH:mm')
        [void]$lb.Items.Add("$when   $($c.title)")
    }
    $btns = New-Object System.Windows.Forms.FlowLayoutPanel; $btns.Dock = 'Bottom'; $btns.Height = 40
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = 'Открыть'; $ok.AutoSize = $true
    $del = New-Object System.Windows.Forms.Button; $del.Text = 'Удалить из списка'; $del.AutoSize = $true
    $btns.Controls.AddRange(@($ok, $del))
    $ok.Add_Click({ if ($lb.SelectedIndex -ge 0) { $dlg.DialogResult = 'OK' } })
    $lb.Add_DoubleClick({ if ($lb.SelectedIndex -ge 0) { $dlg.DialogResult = 'OK' } })
    $del.Add_Click({
        $k = $lb.SelectedIndex; if ($k -lt 0) { return }
        $c = $list[$k]
        if ([System.Windows.Forms.MessageBox]::Show($dlg, "Удалить чат «$($c.title)» из списка?", 'Чаты', 'YesNo') -ne 'Yes') { return }
        $req = @{ chat = $c.id; title = $c.title }
        $tmp = Join-Path $inbox "$(NewId).tmp"; [IO.File]::WriteAllText($tmp, ($req | ConvertTo-Json), $utf8)
        Move-Item -LiteralPath $tmp -Destination ($tmp -replace '\.tmp$', '.delchat.json')
        if ($script:conv -eq "s:$($c.id)") { StartConv (NewId) }
        $list.RemoveAt($k); $lb.Items.RemoveAt($k)
    })
    $dlg.Controls.Add($lb); $dlg.Controls.Add($btns)
    if ($dlg.ShowDialog($form) -ne 'OK') { return }
    $c = $list[$lb.SelectedIndex]
    StartConv ('s:' + $c.id)
    $txt = Join-Path $root "chats\$($c.id).txt"
    if (Test-Path $txt) { [IO.File]::WriteAllText($histFile, (ReadShared $txt), $utf8) }
    LoadHist
    AddStep "(открыт чат «$($c.title)» — пишите, Claude продолжит с этим контекстом)"
})

# расход лимита подписки и размер текущего чата (рабочий ПК пишет их в host.json)
function ShowUsage($h) {
    $u = $h.usage; $txt = ''; $max = 0
    if ($u -and $u.t) {
        $parts = @()
        if ($null -ne $u.s) { $parts += "5 ч — $([Math]::Round([double]$u.s))% (сброс в $((FromUnix $u.sr).ToString('HH:mm')))"; $max = [Math]::Max($max, [double]$u.s) }
        if ($null -ne $u.w) { $parts += "неделя — $([Math]::Round([double]$u.w))% (сброс $((FromUnix $u.wr).ToString('dd.MM в HH:mm')))"; $max = [Math]::Max($max, [double]$u.w) }
        $txt = 'Лимит: ' + ($parts -join ', ')
        if ((UnixNow) - [double]$u.t -gt 1800) { $txt += " — на $((FromUnix $u.t).ToString('HH:mm'))" }
    }
    $usage.Text = $txt
    $usage.ForeColor = if ($max -ge 90) { [System.Drawing.Color]::Firebrick } elseif ($max -ge 75) { [System.Drawing.Color]::DarkOrange } else { [System.Drawing.Color]::DimGray }
    $ctx = 0
    if ($h.ctx) { $p = $h.ctx.PSObject.Properties[$script:conv]; if ($p) { $ctx = [double]$p.Value } }
    $ctxLabel.Text = if ($ctx) { "чат ~$([Math]::Round($ctx / 1000)) тыс. токенов" } else { '' }
    $ctxLabel.ForeColor = if ($ctx -gt 80000) { [System.Drawing.Color]::DarkOrange } else { [System.Drawing.Color]::DimGray }
}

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
        ShowUsage $h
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
        ShowNewFiles -All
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
        $status.Text = if ($online) { 'На связи. Ctrl+Enter — отправить, Ctrl+V — снимок, выделите текст в ленте — «Ответить».' } else { 'Рабочий ПК не на связи — задание можно отправить, выполнится позже.' }
    }
})

$seenFile = Join-Path $local 'notice-seen.txt'
$script:noticeSeen = if (Test-Path $seenFile) { [IO.File]::ReadAllText($seenFile).Trim() } else { '' }
UpdateButtons
$timer.Start()
$form.Add_Shown({ $global:ChatShownOk = $true; $box.Focus() })  # окно открылось — запуск chat-start.ps1 сочтёт его рабочим
[void]$form.ShowDialog()
