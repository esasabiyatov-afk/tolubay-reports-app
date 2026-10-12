# Автозапуск Remote Control на рабочем ПК: ставит/снимает ярлык в «Автозагрузке» и запускает держатель rc_launcher.py.
# Установить (по умолчанию):   powershell -ExecutionPolicy Bypass -File rc-setup.ps1
# Снять автозапуск:            powershell -ExecutionPolicy Bypass -File rc-setup.ps1 -Uninstall
# Держатель поднимает `claude remote-control` и перезапускает его, если он выпал. Первый запуск claude
# (принять «доверять папке» и вход) сделать один раз руками — см. CLAUDE.md, раздел Remote Control.
param([switch]$Uninstall)

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$pyw = Join-Path (Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $root))) 'Python_portable\pythonw.exe'
$launcher = Join-Path $root 'rc_launcher.py'
$lnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'Tolubay Remote Control.lnk'

function Stop-Launcher {
    Get-CimInstance Win32_Process -Filter "Name='pythonw.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.CommandLine -like '*rc_launcher.py*' } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}

if ($Uninstall) {
    if (Test-Path $lnk) { Remove-Item $lnk -Force }
    Stop-Launcher
    Write-Host 'Автозапуск Remote Control снят. Держатель остановлен.'
    return
}

if (-not (Test-Path $pyw))      { Write-Host "Не найден pythonw: $pyw"; return }
if (-not (Test-Path $launcher)) { Write-Host "Не найден rc_launcher.py: $launcher"; return }
if (-not (Get-Command claude -ErrorAction SilentlyContinue)) {
    Write-Host 'claude CLI не найден в PATH — сначала установите Claude Code на этом ПК.'; return
}

# ярлык в «Автозагрузку» (запуск после входа в Windows, скрыто)
$ws = New-Object -ComObject WScript.Shell
$sc = $ws.CreateShortcut($lnk)
$sc.TargetPath = $pyw
$sc.Arguments = "-X utf8 `"$launcher`""
$sc.WorkingDirectory = $root
$sc.Save()
Write-Host "Ярлык в «Автозагрузке» создан: $lnk"

# запустить держатель сейчас, если ещё не запущен
$running = Get-CimInstance Win32_Process -Filter "Name='pythonw.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -like '*rc_launcher.py*' }
if ($running) {
    Write-Host 'Держатель уже запущен.'
} else {
    Start-Process -FilePath $pyw -ArgumentList "-X utf8 `"$launcher`"" -WorkingDirectory $root
    Write-Host 'Держатель запущен. Рабочий ПК должен появиться на claude.ai/code через несколько секунд.'
}
