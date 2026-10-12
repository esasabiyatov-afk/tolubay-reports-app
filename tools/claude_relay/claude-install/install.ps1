# Установка Claude Code на ПК без интернета. Интернет — через «раздатчик» по диску R: (net_proxy, 127.0.0.1:8080).
# Программа скачивается прямо на этот ПК (на R: места нет: папка «Отчеты Правлению» ограничена 20 ГБ) и сверяется
# с контрольной суммой с официального сайта. Прокси задаётся ТОЛЬКО для Claude Code (в его ярлыке), не для всей
# Windows: программа отчётов и АБС идут как раньше.
Add-Type -AssemblyName System.Windows.Forms
function Say($t) { [System.Windows.Forms.MessageBox]::Show($t, 'Установка Claude Code') | Out-Null }

$VERSION = '2.1.296'   # версия и сумма взяты 12.10.2026 из downloads.claude.ai/claude-code-releases (manifest.json)
$SHA256 = '76de74f7694a5bdc03378a5f837c9e132827bf004c98c276bc4e9094ff06769a'
$URL = "https://downloads.claude.ai/claude-code-releases/$VERSION/win32-x64/claude.exe"

$kit = Split-Path -Parent $MyInvocation.MyCommand.Path          # ...\claude-chat\claude-install
$chat = Split-Path -Parent $kit                                   # ...\claude-chat
$dest = Join-Path $env:LOCALAPPDATA 'ClaudeCode'
$exe = Join-Path $dest 'claude.exe'
$tmp = Join-Path $dest 'claude-download.exe'

function ProxyUp {
    $c = New-Object System.Net.Sockets.TcpClient
    try { $c.Connect('127.0.0.1', 8080); $true } catch { $false } finally { $c.Close() }
}
function Good($f) { (Test-Path -LiteralPath $f) -and ((Get-FileHash -LiteralPath $f -Algorithm SHA256).Hash.ToLower() -eq $SHA256) }

if (-not [Environment]::Is64BitOperatingSystem) { Say 'На этом ПК 32-битная Windows — Claude Code на ней не работает.'; return }
New-Item -ItemType Directory -Force $dest | Out-Null

if (-not (Good $exe)) {
    if (-not (ProxyUp)) {  # включить интернет через R:, если ещё не включён
        Start-Process -FilePath (Join-Path (Split-Path -Parent $chat) 'runtime\pythonw.exe') -ArgumentList ('"' + (Join-Path $chat 'net_proxy.py') + '"') -WorkingDirectory $chat
        for ($i = 0; $i -lt 30 -and -not (ProxyUp); $i++) { Start-Sleep -Milliseconds 500 }
    }
    Say "Сейчас скачается Claude Code (около 250 МБ) через рабочий ПК. Это займёт несколько минут.`r`nНажмите ОК и подождите — по окончании появится сообщение."
    $ok = $false
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $wc = New-Object System.Net.WebClient
        $wc.Proxy = New-Object System.Net.WebProxy('http://127.0.0.1:8080')
        $wc.DownloadFile($URL, $tmp)
        $ok = Good $tmp
    } catch { $ok = $false }
    if (-not $ok) {
        # старая Windows может не договориться с сайтом о шифровании — тогда качает Chrome (он умеет)
        $dl = Join-Path $env:USERPROFILE 'Downloads'
        $chrome = @("$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
                    "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
        if (-not $chrome) { Say 'Скачать не получилось, а Chrome не найден.'; return }
        $since = Get-Date
        Start-Process -FilePath $chrome -ArgumentList '--proxy-server=127.0.0.1:8080', "--user-data-dir=`"$env:LOCALAPPDATA\ChromeInternetR`"", $URL
        Say "Скачивание идёт через Chrome — если Chrome спросит, разрешите сохранить файл claude.exe.`r`nНажмите ОК: установка продолжится сама, как только файл скачается (до 30 минут)."
        for ($i = 0; $i -lt 360 -and -not $ok; $i++) {
            Start-Sleep 5
            foreach ($f in Get-ChildItem -LiteralPath $dl -Filter 'claude*.exe' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -gt $since }) {
                if ($f.Length -ge 200MB -and (Good $f.FullName)) { Move-Item -LiteralPath $f.FullName -Destination $tmp -Force; $ok = $true; break }
            }
        }
    }
    if (-not $ok) { Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue; Say 'Скачать Claude Code не получилось (или файл повреждён). Проверьте, что рабочий ПК включён, и запустите INSTALL.bat ещё раз.'; return }
    Move-Item -LiteralPath $tmp -Destination $exe -Force
}

# запуск: включить «раздатчик» (если не включён) и открыть Claude Code с прокси только для него
$start = @"
`$chat = '$chat'
`$c = New-Object System.Net.Sockets.TcpClient
try { `$c.Connect('127.0.0.1', 8080); `$up = `$true } catch { `$up = `$false } finally { `$c.Close() }
if (-not `$up) {
    Start-Process -FilePath (Join-Path (Split-Path -Parent `$chat) 'runtime\pythonw.exe') -ArgumentList ('"' + (Join-Path `$chat 'net_proxy.py') + '"') -WorkingDirectory `$chat
    Start-Sleep 3
}
`$env:HTTPS_PROXY = 'http://127.0.0.1:8080'; `$env:HTTP_PROXY = 'http://127.0.0.1:8080'
# внутренние адреса (АБС, сервер, портал Нацбанка) — напрямую, не через рабочий ПК
`$env:NO_PROXY = 'localhost,127.0.0.1,.tolubay.kg,tolubay.kg,192.168.0.55,172.16.224.14'
`$env:PATH = '$dest;' + `$env:PATH
Write-Host 'Claude Code. Интернет идёт через рабочий ПК (диск R:). Вход: /login — ссылку откройте в Chrome из CHROME.bat.'
& '$exe'
"@
[IO.File]::WriteAllText((Join-Path $dest 'claude-start.ps1'), $start, (New-Object System.Text.UTF8Encoding($true)))

# ярлык на рабочем столе
$lnk = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Claude Code.lnk'
$w = New-Object -ComObject WScript.Shell; $s = $w.CreateShortcut($lnk)
$s.TargetPath = (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe')
$s.Arguments = "-NoExit -NoProfile -ExecutionPolicy Bypass -File `"$dest\claude-start.ps1`""
$s.WorkingDirectory = $env:USERPROFILE; $s.IconLocation = $exe; $s.Save()

# пробный запуск: тянет ли Windows этого ПК программу
$out = & $exe --version 2>&1 | Out-String
$ver = [Environment]::OSVersion.Version
if ($LASTEXITCODE -eq 0 -and $out -match 'Claude Code') {
    Say ("Claude Code установлен: $($out.Trim()). На рабочем столе — ярлык «Claude Code».`r`n`r`n" +
         "Первый запуск: в окне наберите /login, ссылку для входа откройте в Chrome из CHROME.bat, код вставьте в окно.")
} else {
    Say ("Программа скачана, но на этой Windows ($ver) не запустилась.`r`nКод выхода: $LASTEXITCODE`r`n$out")
}
