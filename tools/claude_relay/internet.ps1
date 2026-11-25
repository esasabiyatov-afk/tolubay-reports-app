# Интернет через сетевой диск: запустить скрытый прокси (если ещё не запущен), добавить его
# в автозагрузку этого ПК и открыть отдельный Chrome, настроенный на 127.0.0.1:8080.
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$pyw = Join-Path (Split-Path -Parent $root) 'runtime\pythonw.exe'
$proxy = Join-Path $root 'net_proxy.py'

function ProxyUp {
    $c = New-Object System.Net.Sockets.TcpClient
    try { $c.Connect('127.0.0.1', 8080); $true } catch { $false } finally { $c.Close() }
}

# автозагрузка: прокси сам включается при входе в Windows (окна нет)
$lnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'Tolubay internet.lnk'
if (-not (Test-Path $lnk)) {
    $w = New-Object -ComObject WScript.Shell; $s = $w.CreateShortcut($lnk)
    $s.TargetPath = $pyw; $s.Arguments = "`"$proxy`""; $s.WorkingDirectory = $root; $s.Save()
}

if (-not (ProxyUp)) {
    Start-Process -FilePath $pyw -ArgumentList "`"$proxy`"" -WorkingDirectory $root
    for ($i = 0; $i -lt 30 -and -not (ProxyUp); $i++) { Start-Sleep -Milliseconds 300 }
}

$chrome = @("$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
            "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
            "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $chrome) {
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show('Не найден Google Chrome на этом компьютере.') | Out-Null
    return
}
$chromeArgs = @('--proxy-server=127.0.0.1:8080', "--user-data-dir=`"$env:LOCALAPPDATA\ChromeInternetR`"")
# без драйвера видеокарты (03: «Базовый видеоадаптер») ускорение даёт чёрный экран на claude.ai — рисовать процессором
if (Get-WmiObject Win32_VideoController | Where-Object { $_.PNPDeviceID -like 'ROOT\BasicDisplay*' -or $_.Name -match 'Базовый видеоадаптер|Basic Display' }) {
    $chromeArgs += '--disable-gpu'
}
# дополнение «Звук на телефон» (кнопка 📱 на YouTube): копия с R: на этот ПК
$ext = Join-Path $root 'phone_sound_ext'
if (Test-Path $ext) {
    $local = Join-Path $env:LOCALAPPDATA 'TolubayPhoneSound'
    New-Item -ItemType Directory -Force $local | Out-Null
    Copy-Item (Join-Path $ext '*') $local -Force
    $chromeArgs += "--load-extension=`"$local`""
}
# адрес в параметре (WHATSAPP.bat) — открыть его отдельным окном-приложением
if ($args.Count -gt 0) { $chromeArgs += "--app=$($args[0])" }
Start-Process -FilePath $chrome -ArgumentList $chromeArgs
