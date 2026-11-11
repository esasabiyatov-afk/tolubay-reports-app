# Обновление рабочей копии на сервере из собранного выпуска (tools\build_release.ps1 → release\Tolubay-Passive).
# Заменяются только файлы программы; данные пользователей (логин, настройки, шаблоны, журнал, резервные копии) не трогаются,
# ничего не удаляется. Запуск:  powershell -ExecutionPolicy Bypass -File tools\deploy.ps1
# Копии — в tools\copies.txt: Актпас и ОВО (физикам нет записи в Актпас — заказчик 10.11.2026 скопировал программу к ним).
# Настройки между копиями сводит tools\copies_sync.py.
param([string[]]$Targets = @(Get-Content -LiteralPath (Join-Path $PSScriptRoot 'copies.txt') -Encoding UTF8 |
                             Where-Object { $_.Trim() -and -not $_.StartsWith('#') } | ForEach-Object { $_.Trim() }))
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$source = Join-Path $repo 'release\Tolubay-Passive'
if (-not (Test-Path -LiteralPath $source)) { throw "Нет сборки $source — сначала tools\build_release.ps1" }
foreach ($Target in $Targets) {
New-Item -ItemType Directory -Force -Path $Target | Out-Null
$keepFiles = '.env', 'passive-settings.json', 'statements-templates.json', 'templates.json', 'topup-cashiers.json', 'payments-bik.json', 'ovo-settings.json', 'forecast-settings.json', 'app.log', 'app.log.1'
$keepDirs = (Join-Path $Target 'app\passive-work'), (Join-Path $Target 'app\passive-test'), (Join-Path $Target 'app\ready-reports')
# /E — с подпапками, без удаления лишнего; /XF и /XD — данные пользователей; /R /W — занятый файл повторить пару раз
# tolubay_reports_app.py — последним: по нему ПК видят новую версию; 02.11.2026 03 перезапустился, когда он уже лёг, а
# src\automation_hub ещё нет, — и остался со старым pssi.py («no attribute 'page_view'»)
robocopy $source $Target /E /XF @keepFiles tolubay_reports_app.py /XD @keepDirs /R:2 /W:3 /NP /NDL /NFL /NJH /NJS
$code = $LASTEXITCODE
if ($code -lt 8) {
    robocopy $source $Target /E /XF @keepFiles /XD @keepDirs /R:2 /W:3 /NP /NDL /NFL /NJH /NJS
    $code = $LASTEXITCODE
}
if ($code -ge 8) { throw "Не все файлы обновлены (robocopy код $code): возможно, программа запущена из этой папки — закройте её у всех и повторите" }
"Обновлено: $Target (robocopy код $code)"
}
