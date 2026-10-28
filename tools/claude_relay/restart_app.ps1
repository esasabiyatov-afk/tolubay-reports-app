# Приложение на ПК осталось на старой версии после выкладки — перезапустить его самому (правило заказчика 28.10.2026:
# «при обновлениях перезапускай сам», не просить его). Запуск с ОВО через помощника:
#   remote.py --pc UBUIO_03_BO --timeout 120 -f tools\claude_relay\restart_app.ps1
# Обычно не нужно: приложение перезапускается само (auto_update). Не трогает идущую работу (запрос моложе 15 мин —
# перезапустится само, когда закончит) и запомненное «Пополнение после перехода дня». PowerShell 4 (Win 8.1).
$ErrorActionPreference = 'Stop'
$stuck = 15 * 60  # с: самый долгий обычный запрос — /api/nbkr-auto ~4 мин; дольше 15 мин — завис

function Api($port, $path) {
    $wc = New-Object Net.WebClient
    $wc.Proxy = $null
    $wc.Encoding = [Text.Encoding]::UTF8
    $wc.Headers['Content-Type'] = 'application/json'
    $wc.UploadString("http://127.0.0.1:$port$path", '{}') | ConvertFrom-Json
}
function PortOf($id) {  # слушающий порт процесса (внешний адрес 0.0.0.0:0 — без слов, netstat бывает по-русски)
    $m = netstat -ano | Select-String "^\s*TCP\s+127\.0\.0\.1:(\d+)\s+0\.0\.0\.0:0\s+\S+\s+$id\s*$" | Select-Object -First 1
    if ($m) { $m.Matches[0].Groups[1].Value }
}
function AppProcs {
    @(Get-WmiObject Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" |
        Where-Object { $_.CommandLine -like '*Tolubay-Passive*tolubay_reports_app.py*' })
}

$procs = AppProcs
if (-not $procs) { "$env:COMPUTERNAME — приложение не запущено, перезапускать нечего (при запуске будет новая версия)"; return }
foreach ($p in $procs) {
    if (-not ($p.CommandLine -match '^\s*"([^"]+)"\s+(.*"([^"]+)\\tolubay_reports_app\.py".*)$')) { "не разобрал команду: $($p.CommandLine)"; continue }
    $exe, $rest, $app = $Matches[1], $Matches[2], $Matches[3]
    # версия — как app_version(): самое позднее время изменения программы и src\automation_hub\*.py, *.ps1
    $files = @(Get-Item "$app\tolubay_reports_app.py") + @(Get-ChildItem -Path "$app\src\automation_hub\*" -Include '*.py', '*.ps1')
    $epoch = [datetime]'1970-01-01'
    $newest = ($files | ForEach-Object { ($_.LastWriteTimeUtc - $epoch).TotalSeconds } | Measure-Object -Maximum).Maximum
    $port = PortOf $p.ProcessId
    if (-not $port) { "$env:COMPUTERNAME — pid $($p.ProcessId) не слушает порт (ещё запускается?), не трогаю"; continue }
    $ver = [double](Api $port '/api/ping').version
    if ([math]::Abs($ver - $newest) -lt 1) { "$env:COMPUTERNAME — уже новая версия (pid $($p.ProcessId), порт $port)"; continue }
    $jobs = @((Api $port '/api/progress').jobs)
    $live = @($jobs | Where-Object { $_.elapsed -lt $stuck })
    if ($live) { "$env:COMPUTERNAME — старая версия, идёт работа: " + (($live | ForEach-Object { "$($_.route) $([int]$_.elapsed) с" }) -join ', ') + " — перезапустится само, когда закончит"; continue }
    $mn = Join-Path $env:LOCALAPPDATA 'Tolubay\mn-auto.json'
    if ((Test-Path $mn) -and ((Get-Content $mn -Raw -Encoding UTF8) -match '"topup"\s*:\s*[1-9]')) { "$env:COMPUTERNAME — запомнено пополнение после перехода дня, не трогаю"; continue }
    $hung = ($jobs | ForEach-Object { "$($_.route) $([int]$_.elapsed) с" }) -join ', '
    $p.Terminate() | Out-Null
    Start-Sleep -Seconds 2
    # как auto_update: без новой вкладки; открытая страница увидит новую версию и перезагрузится сама
    $argLine = ($rest -replace '\s--no-browser\b', '' -replace '\s--restarted\b', '').Trim() + ' --no-browser --restarted'
    Start-Process -FilePath $exe -ArgumentList $argLine -WorkingDirectory (Split-Path $app) | Out-Null
    $ok = $null
    for ($i = 0; $i -lt 30 -and -not $ok; $i++) {
        Start-Sleep -Seconds 1
        foreach ($n in AppProcs) {
            $np = PortOf $n.ProcessId
            if ($np) { try { if ([math]::Abs([double](Api $np '/api/ping').version - $newest) -lt 1) { $ok = "pid $($n.ProcessId), порт $np" } } catch { } }
        }
    }
    $was = if ($hung) { " (висело: $hung)" } else { '' }
    if ($ok) { "$env:COMPUTERNAME — перезапущено на новую версию$was, $ok" } else { "$env:COMPUTERNAME — старое закрыто$was, новое за 30 с не ответило — проверить" }
}
