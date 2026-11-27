# Выход в интернет для Claude — настройка на ПК С ИНТЕРНЕТОМ (этот ПК выходит в интернет к Anthropic за ОВО).
# Запуск: двойной щелчок по NET_EXIT.bat. Выбери общую папку -> Проверить -> Запустить.
# Рядом должны лежать net_worker.py и net_tunnel.py (с R: или скопированы сюда).
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$root   = Split-Path -Parent $MyInvocation.MyCommand.Path
$worker = Join-Path $root 'net_worker.py'
$tunnel = Join-Path $root 'net_tunnel.py'
$port   = 8088
$cfgDir = Join-Path $env:LOCALAPPDATA 'TolubayNetExit'
if (-not (Test-Path $cfgDir)) { New-Item -ItemType Directory $cfgDir | Out-Null }
$cfgFile = Join-Path $cfgDir 'net-exit.json'

$saved = $null
if (Test-Path $cfgFile) { try { $saved = Get-Content $cfgFile -Raw -Encoding UTF8 | ConvertFrom-Json } catch { } }

function Find-Python {
    $cand = @()
    $cand += (Join-Path (Split-Path -Parent (Split-Path -Parent $root)) 'runtime\pythonw.exe')  # боевой runtime рядом
    $cand += 'R:\Отчеты Правлению\УБУиО\Актпас\Tolubay-Passive\runtime\pythonw.exe'
    $cand += 'R:\Банк\Управление депозитных операций\Отдел вкладных операций\Tolubay-Passive\runtime\pythonw.exe'
    foreach ($c in $cand) { if (Test-Path $c) { return $c } }
    foreach ($exe in 'pythonw.exe','python.exe') {
        try { $w = (& where.exe $exe 2>$null | Select-Object -First 1) } catch { $w = $null }
        if ($w) { return [string]$w }
    }
    return ''
}

$py0 = if ($saved -and $saved.python -and (Test-Path $saved.python)) { [string]$saved.python } else { Find-Python }
$ex0 = if ($saved -and $saved.exchange) { [string]$saved.exchange } else { '' }

# ---------- окно ----------
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Выход в интернет для Claude (этот ПК)'
$form.StartPosition = 'CenterScreen'
$form.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$form.ClientSize = New-Object System.Drawing.Size(660, 560)
$form.FormBorderStyle = 'FixedDialog'; $form.MaximizeBox = $false

function Lbl($text, $x, $y, $w) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, $y); $l.AutoSize = $true
    $form.Controls.Add($l); return $l
}
Lbl 'Общая папка обмена (её видят и ЭТОТ ПК, и ОВО):' 12 14 | Out-Null
$txtFolder = New-Object System.Windows.Forms.TextBox
$txtFolder.Location = '12,38'; $txtFolder.Size = '520,26'; $txtFolder.Text = $ex0
$form.Controls.Add($txtFolder)
$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Text = 'Обзор…'; $btnBrowse.Location = '540,37'; $btnBrowse.Size = '108,28'
$form.Controls.Add($btnBrowse)

Lbl 'Python (нашёлся сам; можно выбрать свой):' 12 74 | Out-Null
$txtPy = New-Object System.Windows.Forms.TextBox
$txtPy.Location = '12,98'; $txtPy.Size = '520,26'; $txtPy.Text = $py0
$form.Controls.Add($txtPy)
$btnPy = New-Object System.Windows.Forms.Button
$btnPy.Text = 'Другой…'; $btnPy.Location = '540,97'; $btnPy.Size = '108,28'
$form.Controls.Add($btnPy)

Lbl 'Адрес ОВО (имя или IP):' 12 138 | Out-Null
$txtHost = New-Object System.Windows.Forms.TextBox
$txtHost.Location = '190,134'; $txtHost.Size = '230,26'
$txtHost.Text = if ($saved -and $saved.ovo) { [string]$saved.ovo } else { 'OVO-MAIL' }
$form.Controls.Add($txtHost)
$btnNet = New-Object System.Windows.Forms.Button
$btnNet.Text = 'Проверить сеть'; $btnNet.Location = '430,133'; $btnNet.Size = '218,28'
$form.Controls.Add($btnNet)

$btnCheck = New-Object System.Windows.Forms.Button
$btnCheck.Text = 'Проверить'; $btnCheck.Location = '12,174'; $btnCheck.Size = '140,30'
$form.Controls.Add($btnCheck)
$chkAuto = New-Object System.Windows.Forms.CheckBox
$chkAuto.Text = 'запускать при входе в Windows'; $chkAuto.Location = '170,178'; $chkAuto.AutoSize = $true; $chkAuto.Checked = $true
$form.Controls.Add($chkAuto)

$txtStatus = New-Object System.Windows.Forms.TextBox
$txtStatus.Location = '12,212'; $txtStatus.Size = '636,150'; $txtStatus.Multiline = $true; $txtStatus.ReadOnly = $true
$txtStatus.ScrollBars = 'Vertical'; $txtStatus.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($txtStatus)

$lblOvo = New-Object System.Windows.Forms.TextBox
$lblOvo.Location = '12,370'; $lblOvo.Size = '636,110'; $lblOvo.Multiline = $true; $lblOvo.ReadOnly = $true
$lblOvo.ScrollBars = 'Vertical'; $lblOvo.BackColor = [System.Drawing.Color]'#F4F4F4'
$form.Controls.Add($lblOvo)

$btnOvo = New-Object System.Windows.Forms.Button
$btnOvo.Text = 'Записать настройку для ОВО…'; $btnOvo.Location = '12,488'; $btnOvo.Size = '260,30'
$form.Controls.Add($btnOvo)
$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = 'Запустить'; $btnRun.Location = '430,488'; $btnRun.Size = '120,34'
$form.Controls.Add($btnRun)
$btnClose = New-Object System.Windows.Forms.Button
$btnClose.Text = 'Закрыть'; $btnClose.Location = '558,488'; $btnClose.Size = '90,34'
$form.Controls.Add($btnClose)

function JsonText($path) {
    '{ "on": true, "exchange": "' + ($path -replace '\\','\\') + '", "port": ' + $port + ' }'
}
function UpdateOvoHint {
    $f = $txtFolder.Text
    if (-not $f) { $lblOvo.Text = ''; return }
    $warn = ''
    if ($f -match '^[A-Za-z]:') {
        $drv = $f.Substring(0,1).ToUpper()
        if ($drv -ne 'R') { $warn = "`r`nВНИМАНИЕ: диск $drv`: — локальный для этого ПК, ОВО его так не увидит. Лучше папка на R: или сетевой путь \\сервер\…, одинаковый на обоих ПК." }
    }
    $lblOvo.Text = "Этот же путь укажи на ОВО. Положи файл net-out.json рядом с relay.py или в claude-chat:`r`n" + (JsonText $f) + $warn
}

$btnBrowse.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.Description = 'Общая папка обмена (видят этот ПК и ОВО)'
    if ($txtFolder.Text) { $d.SelectedPath = $txtFolder.Text }
    if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtFolder.Text = $d.SelectedPath; UpdateOvoHint }
})
$btnPy.Add_Click({
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Filter = 'pythonw.exe;python.exe|pythonw.exe;python.exe|Все файлы|*.*'
    if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtPy.Text = $d.FileName }
})


# ---------- проверка сети: виден ли сервер R: и ОВО (сам, при открытии окна) ----------
function Port445($h) {
    $c = New-Object System.Net.Sockets.TcpClient
    try {
        $ar = $c.BeginConnect($h, 445, $null, $null)
        if ($ar.AsyncWaitHandle.WaitOne(3000) -and $c.Connected) { $c.EndConnect($ar); return $true }
        return $false
    } catch { return $false } finally { $c.Close() }
}
function NetShares($h) {
    $list = @()
    try {
        foreach ($line in (& net.exe view "\\$h" 2>$null)) {
            if ($line -match '^(\S.*?)\s{2,}(Disk|Диск)\b') { $list += $matches[1].Trim() }
        }
    } catch { }
    return ,$list
}
function NetCheck {
    $m = @(); $rOk = $false; $oOk = $false
    $srv = '192.168.0.55'; $r = '\\192.168.0.55\Server'
    if (Port445 $srv) {
        if (Test-Path $r) { $rOk = $true; $m += "Сервер R: ($r) — ВИДЕН." }
        else { $m += "Сервер R: — в сети есть, но не пускает (нужен логин/права к серверу)." }
    } else { $m += 'Сервер R: — с этого ПК не виден.' }
    $h = $txtHost.Text.Trim()
    if ($h) {
        $ip = $null
        try { $ip = ([System.Net.Dns]::GetHostAddresses($h) | Where-Object { $_.AddressFamily -eq 'InterNetwork' } | Select-Object -First 1).IPAddressToString } catch { }
        $name = if ($ip -and $ip -ne $h) { "$h = $ip" } else { $h }
        if (Port445 $h) {
            $oOk = $true
            $sh = NetShares $h
            if ($sh.Count -gt 0) {
                $m += "ОВО ($name) — В ОДНОЙ СЕТИ. Общие папки на нём: " + (($sh | ForEach-Object { "\\$h\$_" }) -join ', ')
                if (-not $txtFolder.Text -and $sh.Count -eq 1) { $txtFolder.Text = "\\$h\$($sh[0])" }
            } else {
                $m += "ОВО ($name) — В ОДНОЙ СЕТИ, но общих папок не видно. Расшарь на ОВО папку (свойства папки → Доступ) и нажми «Проверить сеть» ещё раз."
            }
        } elseif ($ip) {
            $m += "ОВО ($name) — имя находится, но к папкам не пускает (на ОВО выключен общий доступ или брандмауэр)."
        } else {
            $m += "ОВО ($h) — не найден в сети. Попробуй вписать IP ОВО (на ОВО: cmd → ipconfig → IPv4)."
        }
    }
    if ($rOk) { $m += 'ИТОГ: годится. Общую папку бери на R: (путь одинаковый на обоих ПК).' }
    elseif ($oOk) { $m += 'ИТОГ: годится. Общая папка — расшаренная папка на ОВО (\\ОВО\папка). На ОВО в net-out.json — её путь на самом ОВО (C:\...).' }
    else { $m += 'ИТОГ: этот ПК не встречается ни с R:, ни с ОВО — выходом быть не может. Нужен ПК в банковской сети.' }
    return ,$m
}
$btnNet.Add_Click({ $txtStatus.Text = ((NetCheck) -join "`r`n"); UpdateOvoHint })
$form.Add_Shown({ $form.Refresh(); $txtStatus.Text = 'Проверяю сеть…'; $form.Refresh(); $txtStatus.Text = ((NetCheck) -join "`r`n"); UpdateOvoHint })

function DoCheck {
    $m = @(); $ok = $true
    if (Test-Path $worker) { $m += 'net_worker.py — есть' } else { $m += 'НЕТ net_worker.py рядом со скриптом'; $ok = $false }
    if (Test-Path $tunnel) { $m += 'net_tunnel.py — есть' } else { $m += 'НЕТ net_tunnel.py рядом со скриптом'; $ok = $false }
    if ($txtPy.Text -and (Test-Path $txtPy.Text)) { $m += "python — $($txtPy.Text)" } else { $m += 'python не найден — нажми [Другой…]'; $ok = $false }
    $f = $txtFolder.Text
    if (-not $f) { $m += 'не выбрана папка обмена'; $ok = $false }
    elseif (-not (Test-Path $f)) {
        try { New-Item -ItemType Directory $f -Force | Out-Null; $m += "папка создана: $f" } catch { $m += "папку нельзя создать: $f"; $ok = $false }
    }
    if ($f -and (Test-Path $f)) {
        $t = Join-Path $f ('_w' + ([guid]::NewGuid().ToString('N').Substring(0,6)) + '.tmp')
        try { Set-Content -Path $t -Value 'x' -Encoding ASCII -ErrorAction Stop; Remove-Item $t -Force; $m += 'в папку можно писать' }
        catch { $m += 'в папку НЕЛЬЗЯ писать — нет прав'; $ok = $false }
    }
    try {
        Invoke-WebRequest -Uri 'https://api.anthropic.com/' -Method Head -TimeoutSec 10 -UseBasicParsing | Out-Null
        $m += 'интернет к Anthropic — есть'
    } catch {
        $msg = $_.Exception.Message
        if ($msg -match '40[0-9]|Unauthorized|Bad Request|Forbidden|Method Not Allowed') { $m += 'интернет к Anthropic — есть' }
        else { $m += "интернет к Anthropic — ПРОВЕРЬ: $msg" }
    }
    $m += ''; $m += (NetCheck)
    $txtStatus.Text = ($m -join "`r`n")
    UpdateOvoHint
    return $ok
}
$btnCheck.Add_Click({ DoCheck | Out-Null })

function Autostart-Lnk { Join-Path ([Environment]::GetFolderPath('Startup')) 'Claude интернет-выход.lnk' }
function Autostart-Bat { Join-Path ([Environment]::GetFolderPath('Startup')) 'Claude-internet-exit.bat' }
function Set-Autostart {
    $argline = '-X utf8 "{0}" "{1}"' -f $worker, $txtFolder.Text
    try {
        $ws = New-Object -ComObject WScript.Shell; $sc = $ws.CreateShortcut((Autostart-Lnk))
        $sc.TargetPath = $txtPy.Text; $sc.Arguments = $argline; $sc.WorkingDirectory = $root; $sc.Save()
        return 'ярлык'
    } catch {
        try {  # запасной вариант, если антивирус не даёт делать ярлык
            Set-Content -Path (Autostart-Bat) -Value ('start "" "' + $txtPy.Text + '" ' + $argline) -Encoding OEM
            return 'bat'
        } catch { return '' }
    }
}
function Remove-Autostart {
    Remove-Item (Autostart-Lnk) -ErrorAction SilentlyContinue
    Remove-Item (Autostart-Bat) -ErrorAction SilentlyContinue
}

$btnRun.Add_Click({
    if (-not (DoCheck)) { [System.Windows.Forms.MessageBox]::Show('Сначала исправь отмеченное в проверке.','Проверка') | Out-Null; return }
    $cfg = @{ python = $txtPy.Text; exchange = $txtFolder.Text; port = $port; ovo = $txtHost.Text } | ConvertTo-Json
    Set-Content -Path $cfgFile -Value $cfg -Encoding UTF8
    $argline = '-X utf8 "{0}" "{1}"' -f $worker, $txtFolder.Text
    Start-Process -FilePath $txtPy.Text -ArgumentList $argline -WorkingDirectory $root
    $auto = ''
    if ($chkAuto.Checked) { $r = Set-Autostart; $auto = if ($r) { "`r`nАвтозапуск включён ($r)." } else { "`r`nАвтозапуск включить НЕ удалось — запускай вручную." } }
    else { Remove-Autostart }
    $txtStatus.Text = "ЗАПУЩЕНО. Этот ПК теперь выходит в интернет за ОВО." + $auto +
        "`r`nОкна у выхода нет. Журнал: " + (Join-Path $txtFolder.Text 'net-exit.log') +
        "`r`nНе выключай этот ПК, пока нужен Claude (или оставь автозапуск)."
})

$btnOvo.Add_Click({
    if (-not $txtFolder.Text) { [System.Windows.Forms.MessageBox]::Show('Сначала выбери папку обмена.') | Out-Null; return }
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.Description = 'Папка claude-chat на ОВО (или папка с relay.py) — если этот ПК видит R:'
    if ($d.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    $dest = Join-Path $d.SelectedPath 'net-out.json'
    try {
        Set-Content -Path $dest -Value (JsonText $txtFolder.Text) -Encoding UTF8 -ErrorAction Stop
        [System.Windows.Forms.MessageBox]::Show("Записано: $dest`r`nrelay на ОВО подхватит сам.",'Готово') | Out-Null
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Не удалось записать (нет прав/не видно R:). Создай net-out.json на ОВО вручную — текст показан внизу окна.",'Не вышло') | Out-Null
    }
})

$btnClose.Add_Click({ $form.Close() })
UpdateOvoHint
[void]$form.ShowDialog()
