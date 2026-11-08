# Сборка портативного выпуска «Tolubay — Пассив» для Windows 8.1+ (без установленного Python и без интернета).
# Запуск:  powershell -ExecutionPolicy Bypass -File tools\build_release.ps1
# Нужно в build-cache\: python-3.11.9-embed-win32.zip и vc_redist.x86.exe (VC++ 2015, содержит UCRT для Windows 8.1).
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$cache = Join-Path $repo 'build-cache'
$out = Join-Path $repo 'release\Tolubay-Passive'
$sitePackages = Join-Path $env:USERPROFILE 'Documents\Python_portable\Lib\site-packages'

if (Test-Path $out) { Remove-Item -LiteralPath $out -Recurse -Force }
New-Item -ItemType Directory -Force "$out\runtime", "$out\app", "$out\install" | Out-Null

# 1. Python 3.11 (32 бита: работает и на 32-, и на 64-битной Windows 8.1)
Expand-Archive -LiteralPath (Join-Path $cache 'python-3.11.9-embed-win32.zip') -DestinationPath "$out\runtime"
$pth = Get-ChildItem "$out\runtime" -Filter 'python*._pth' | Select-Object -First 1
Add-Content -LiteralPath $pth.FullName -Value 'Lib\site-packages' -Encoding Ascii
foreach ($package in 'openpyxl', 'et_xmlfile', 'xlrd') {
    Copy-Item -LiteralPath (Join-Path $sitePackages $package) -Destination "$out\runtime\Lib\site-packages\$package" -Recurse
}
# PyMuPDF (PDF для вкладки «Выписки»): готовая 32-битная сборка из build-cache — wheel это zip, распаковываем как есть
Add-Type -AssemblyName System.IO.Compression.FileSystem
$wheel = Get-ChildItem $cache -Filter 'pymupdf-*-win32.whl' | Sort-Object Name | Select-Object -Last 1
[IO.Compression.ZipFile]::ExtractToDirectory($wheel.FullName, "$out\runtime\Lib\site-packages")
# запасная PyMuPDF 1.22.5 (модуль fitz) отдельно — для Windows 8.1, где новая падает (0xC0000409); её выбирает помощник
$legacy = Get-ChildItem $cache -Filter 'PyMuPDF-1.22.*-cp311-cp311-win32.whl' | Select-Object -Last 1
[IO.Compression.ZipFile]::ExtractToDirectory($legacy.FullName, "$out\runtime\Lib\pdf-legacy")
Get-ChildItem "$out\runtime\Lib" -Recurse -Directory -Filter '__pycache__' | Remove-Item -Recurse -Force
# в исходной папке библиотеки помечены «скрытыми» — снимаем, иначе архив и Проводник их не видят
Get-ChildItem "$out\runtime\Lib" -Recurse -Force | ForEach-Object { $_.Attributes = $_.Attributes -band -bnot ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System) }

# 2. Приложение (без .env, шаблонов мемориального ордера и тестовых папок)
Copy-Item -LiteralPath (Join-Path $repo 'tolubay_reports_app.py') -Destination "$out\app\"
New-Item -ItemType Directory -Force "$out\app\src\automation_hub", "$out\app\specs", "$out\app\passive-templates" | Out-Null
Get-ChildItem (Join-Path $repo 'src\automation_hub') -File | Where-Object { $_.Extension -in '.py', '.ps1', '.pdf' } |
    Copy-Item -Destination "$out\app\src\automation_hub\"
Copy-Item -LiteralPath (Join-Path $repo 'specs\tolubay-report-forms.json') -Destination "$out\app\specs\"
Copy-Item -LiteralPath (Join-Path $repo 'passive-templates\вал.xlsx') -Destination "$out\app\passive-templates\"
# шаблоны «Форм Нацбанка» (форма 1 — уходит в АБС байт в байт, форма 2 — образец оформления)
New-Item -ItemType Directory -Force "$out\app\nbkr-forms-templates" | Out-Null
Get-ChildItem (Join-Path $repo 'nbkr-forms-templates') -Filter *.xlsx | Copy-Item -Destination "$out\app\nbkr-forms-templates\"
# встроенный шаблон вкладки «ОВО» (лист «шаблон» с именованными ячейками; свой можно выбрать в настройках вкладки)
New-Item -ItemType Directory -Force "$out\app\ovo-templates" | Out-Null
Get-ChildItem (Join-Path $repo 'ovo-templates') -Filter *.xlsx | Copy-Item -Destination "$out\app\ovo-templates\"  # шаблон ОВО и «РОБ СТАРК»
# образец шаблона «Прогноз» — сохранён самим Excel (пересохранённый Python-ом АБС не принимает)
New-Item -ItemType Directory -Force "$out\app\prognoz-templates" | Out-Null
Get-ChildItem (Join-Path $repo 'prognoz-templates') -Filter *.xlsx | Copy-Item -Destination "$out\app\prognoz-templates\"
$settings = Join-Path $repo 'passive-settings.json'
if (Test-Path $settings) { Copy-Item -LiteralPath $settings -Destination "$out\app\" }

$stTemplates = Join-Path $repo 'statements-templates.json'
if (Test-Path $stTemplates) { Copy-Item -LiteralPath $stTemplates -Destination "$out\app\" }

# 2б. Библиотеки Visual C++ для PyMuPDF (msvcp140.dll нет во встроенном Python, а на Windows 8.1 часто нет и в системе —
#     иначе «DLL not found»). Кладём рядом с python.exe 32-битные из SysWOW64 (VC++ 2015–2022, app-local).
foreach ($dll in 'msvcp140.dll', 'vcruntime140.dll') {
    $from = Join-Path $env:SystemRoot "SysWOW64\$dll"
    if (-not (Test-Path $from)) { throw "Нет $from — установите Visual C++ 2015–2022 x86 на этом ПК" }
    Copy-Item -LiteralPath $from -Destination "$out\runtime\$dll" -Force
}

# 3. Среда выполнения Microsoft (UCRT) — ставится сама при первом запуске, если её нет
Copy-Item -LiteralPath (Join-Path $cache 'vc_redist.x86.exe') -Destination "$out\install\"

# 4. Ярлыки запуска/остановки (только латиница: кириллица в .bat ломает cmd) и инструкция
$start = @'
@echo off
setlocal
set "ROOT=%~dp0"
if not exist "%SystemRoot%\System32\ucrtbase.dll" if not exist "%SystemRoot%\SysWOW64\ucrtbase.dll" (
    echo First start: installing Microsoft Visual C++ runtime, please confirm the request...
    "%ROOT%install\vc_redist.x86.exe" /install /passive /norestart
)
start "" "%ROOT%runtime\pythonw.exe" -X utf8 "%ROOT%app\tolubay_reports_app.py" --insecure --passive-only
'@
$stop = @'
@echo off
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*tolubay_reports_app.py*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"
'@
[IO.File]::WriteAllText("$out\START.bat", ($start -replace "`r?`n", "`r`n"), [Text.Encoding]::ASCII)
[IO.File]::WriteAllText("$out\STOP.bat", ($stop -replace "`r?`n", "`r`n"), [Text.Encoding]::ASCII)
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'README_release.txt') -Destination "$out\README.txt"

# 5. Проверка: все модули импортируются встроенным Python
$checkFile = Join-Path $env:TEMP 'tolubay_release_check.py'
$checkCode = "import sys`nsys.path.insert(0, r'$out\app\src')`nimport openpyxl, xlrd, pymupdf as fitz, automation_hub.passive_run, automation_hub.passive_safe, automation_hub.statements, automation_hub.nbkr_sign, automation_hub.nbkr_portal, automation_hub.nbkr_reports`nd = fitz.open(); d.new_page().insert_text((50, 50), 'ok'); assert d.tobytes()[:4] == b'%PDF'`nprint('modules OK', sys.version.split()[0])`n"
[IO.File]::WriteAllText($checkFile, $checkCode, [Text.UTF8Encoding]::new($false))
& "$out\runtime\python.exe" -X utf8 $checkFile
if ($LASTEXITCODE) { throw 'Проверка модулей не прошла' }
& "$out\runtime\python.exe" -X utf8 -m py_compile "$out\app\tolubay_reports_app.py"
if ($LASTEXITCODE) { throw 'Проверка приложения не прошла' }
Get-ChildItem "$out\app" -Recurse -Directory -Filter '__pycache__' | Remove-Item -Recurse -Force

# 6. Архив
$zip = Join-Path $repo 'release\Tolubay-Passive-portable.zip'
if (Test-Path $zip) { Remove-Item -LiteralPath $zip -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($out, $zip, [IO.Compression.CompressionLevel]::Optimal, $true)
"Готово: $zip ({0:N1} МБ)" -f ((Get-Item $zip).Length / 1MB)
