param(
    [Parameter(Mandatory = $true)][string]$Book,
    [Parameter(Mandatory = $true)][string]$Sheet,
    [string]$Pdf = '',      # сохранить лист в PDF
    [string]$Printer = '',  # или напечатать самим Excel — с параметрами страницы листа, как «Файл → Печать»
    [string]$OutFile = ''   # только для проверки: печать в файл
)
# Лист «Пассив» без окна: область печати, поля, ориентация и «вписать на 1 страницу» берутся из листа.
# Excel — только через InvokeMember (G/GA/Put/M), как в day_docs_xls.ps1: на неактивированном Office (GO-OKA 02.11.2026)
# обычный вызов PowerShell после отказа Excel (окно активации) до конца запуска пишет «нет метода …».
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8  # тексты ошибок по-русски, Python читает UTF-8
$CO = [System.__ComObject]
$BF = [Reflection.BindingFlags]
function Raw($o) { if ($o -is [Management.Automation.PSObject]) { return , $o.psobject.BaseObject } return , $o }
function G($o, [string]$n) { return , $CO.InvokeMember($n, $BF::GetProperty, $null, (Raw $o), $null) }
function ComArgs([object[]]$a) { for ($i = 0; $i -lt $a.Count; $i++) { $a[$i] = Raw $a[$i] }; return , $a }
function GA($o, [string]$n, [object[]]$a) { return , $CO.InvokeMember($n, $BF::GetProperty, $null, (Raw $o), (ComArgs $a)) }
function Put($o, [string]$n, $v) { [void]$CO.InvokeMember($n, $BF::SetProperty, $null, (Raw $o), @((Raw $v))) }
function M($o, [string]$n, [object[]]$a = @()) { return , $CO.InvokeMember($n, $BF::InvokeMethod, $null, (Raw $o), (ComArgs $a)) }
# окно активации: Excel отклоняет вызовы / отдаёт книгу без листов — ждём до 30 с (окно закрывает приложение)
function OpenBook([string]$path, [bool]$readOnly) {
    for ($i = 1; ; $i++) {
        try {
            $book = M (G $excel 'Workbooks') 'Open' @($path, 0, $readOnly)
            if ([int](G (G $book 'Worksheets') 'Count') -gt 0) { return , $book }
        } catch { if ($i -ge 30) { throw } }
        if ($i -ge 30) { throw 'Excel не открыл книгу: Office занят (окно активации?)' }
        try { foreach ($w in @(G $excel 'Workbooks')) { [void](M $w 'Close' @($false)) } } catch { }
        Start-Sleep -Seconds 1
    }
}
# вызов, который Excel отклонил, пока открыто окно активации, — повторяем (до ~10 с)
function Try10([scriptblock]$call) {
    # счётчик не $i: блок $call видит переменные Try10, а снаружи по $i перебираются листы
    for ($try = 1; ; $try++) { try { return , (& $call) } catch { if ($try -ge 20) { throw }; Start-Sleep -Milliseconds 500 } }
}

$excel = $null
$workbook = $null
$failed = $false
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$mine = @()
try {
    $excel = New-Object -ComObject Excel.Application
    $mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Where-Object { $before -notcontains $_ })
    Try10 { Put $excel 'Visible' $false }
    Try10 { Put $excel 'DisplayAlerts' $false }
    Try10 { Put $excel 'AutomationSecurity' 3 } # msoAutomationSecurityForceDisable
    $workbook = OpenBook $Book $true
    $ws = $null
    $sheets = Try10 { G $workbook 'Worksheets' }
    $count = [int](Try10 { G $sheets 'Count' })
    for ($i = 1; $i -le $count; $i++) {
        $s = Try10 { GA $sheets 'Item' @($i) }
        if (([string](Try10 { G $s 'Name' })).Trim() -eq $Sheet.Trim()) { $ws = $s }
    }
    if ($null -eq $ws) { throw "no sheet $Sheet" }
    $wsName = [string](Try10 { G $ws 'Name' })
    # Excel 2013 (03) без окна не берёт область печати из файла и печатает весь лист со служебными расчётами
    # мелко (16.10.2026) — ставим её заново из имени «Область печати» этого листа
    $names = Try10 { G $workbook 'Names' }
    $count = [int](Try10 { G $names 'Count' })
    for ($i = 1; $i -le $count; $i++) {
        $n = Try10 { M $names 'Item' @($i) }  # GetProperty Item у Names — «Member not found»
        if ([string](Try10 { G $n 'Name' }) -like '*!Print_Area') {
            try {
                $r = G $n 'RefersToRange'
                if ([string](G (G $r 'Worksheet') 'Name') -eq $wsName) { Try10 { Put (G $ws 'PageSetup') 'PrintArea' (G $r 'Address') } }
            } catch { }
        }
    }
    if ($Printer) {
        # Excel знает принтер как «Имя on NeXX:» (в русском 2013 — «Имя (NeXX:)») — порт из списка принтеров Windows
        $port = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -Name $Printer -ErrorAction SilentlyContinue).$Printer
        if (-not $port) { throw "Принтер «$Printer» не найден" }
        $port = ($port -split ',')[-1]
        $active = ''
        foreach ($name in @("$Printer on $port", "$Printer ($port)", "$Printer на $port")) {
            try { Put $excel 'ActivePrinter' $name } catch { }
            $active = [string](Try10 { G $excel 'ActivePrinter' })
            if ($active.StartsWith($Printer)) { break }
        }
        if (-not $active.StartsWith($Printer)) { throw "Excel не выбрал принтер «$Printer» ($active)" }
        'PRINTING'  # дальше Python не повторяет запуск — иначе лист может напечататься дважды
        $missing = [Type]::Missing
        if ($OutFile) { Try10 { [void](M $ws 'PrintOut' @($missing, $missing, 1, $false, $missing, $true, $true, $OutFile)) } }
        else { Try10 { [void](M $ws 'PrintOut') } }
    } else {
        Try10 { [void](M $ws 'ExportAsFixedFormat' @(0, $Pdf, 0, $false, $false)) } # xlTypePDF, стандартное качество, по области печати
    }
    'OK'
} catch {
    [Console]::Error.WriteLine($_.Exception.Message + ' (строка ' + $_.InvocationInfo.ScriptLineNumber + ')')
    $failed = $true  # PowerShell 4 с -File после ошибки в try/finally возвращал код 0
} finally {
    # Неактивированный Office (27.10.2026, OPO_04): Excel рвёт связь, Close падает и прячет настоящую ошибку
    try { if ($null -ne $workbook) { [void](M $workbook 'Close' @($false)) } } catch { }
    if ($null -ne $excel) { foreach ($i in 1..10) { try { [void](M $excel 'Quit'); break } catch { Start-Sleep -Milliseconds 500 } } }
    $excel = $null
    # свой Excel без окна, оставшийся после Quit, снимаем ДО сборки мусора: после окна активации
    # WaitForPendingFinalizers ждал его ~100 с (GO-OKA 02.11.2026)
    $alive = { @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $mine -contains $_.Id }) }
    foreach ($i in 1..6) { if (-not (& $alive)) { break }; Start-Sleep -Milliseconds 500 }
    foreach ($p in (& $alive)) { if ($p.MainWindowHandle -eq 0) { try { Stop-Process -Id $p.Id -Force } catch { } } }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
if ($failed) { exit 1 }
