param(
    [Parameter(Mandatory = $true)][string]$Book,   # копия книги, в которую пишем (не оригинал)
    [Parameter(Mandatory = $true)][string]$Plan    # JSON: sheet, template, cells[{a, v, b}]
)
# Пишет лист «Пассив» за день средствами самого Excel, чтобы книга сохранилась без потерь
# (настройки печати, цепочка формул и прочее остаются как были).
# Excel — только через InvokeMember (G/GA/Put/M), как в day_docs_xls.ps1: на неактивированном Office (GO-OKA 02.11.2026)
# обычный вызов PowerShell после отказа Excel (окно активации) до конца запуска пишет «нет метода …». Сбой до «OK» —
# код 1, Python запускает скрипт заново (книга — копия, сохраняется только в конце).
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$job = Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
$CO = [System.__ComObject]
$BF = [Reflection.BindingFlags]
function Raw($o) { if ($o -is [Management.Automation.PSObject]) { return , $o.psobject.BaseObject } return , $o }
function G($o, [string]$n) { return , $CO.InvokeMember($n, $BF::GetProperty, $null, (Raw $o), $null) }
function ComArgs([object[]]$a) { for ($i = 0; $i -lt $a.Count; $i++) { $a[$i] = Raw $a[$i] }; return , $a }
function GA($o, [string]$n, [object[]]$a) { return , $CO.InvokeMember($n, $BF::GetProperty, $null, (Raw $o), (ComArgs $a)) }
function Put($o, [string]$n, $v) { [void]$CO.InvokeMember($n, $BF::SetProperty, $null, (Raw $o), @((Raw $v))) }
function M($o, [string]$n, [object[]]$a = @()) { return , $CO.InvokeMember($n, $BF::InvokeMethod, $null, (Raw $o), (ComArgs $a)) }
# окно активации: Excel отклоняет вызовы / отдаёт книгу без листов — ждём до 30 с (окно закрывает приложение)
function OpenBook([string]$path) {
    for ($i = 1; ; $i++) {
        try {
            $book = M (G $excel 'Workbooks') 'Open' @($path, 0, $false)
            if ([int](G (G $book 'Worksheets') 'Count') -gt 0) { return , $book }
        } catch { if ($i -ge 30) { throw } }
        if ($i -ge 30) { throw 'Excel не открыл книгу: Office занят (окно активации?)' }
        try { foreach ($w in @(G $excel 'Workbooks')) { [void](M $w 'Close' @($false)) } } catch { }
        Start-Sleep -Seconds 1
    }
}
function SheetNamed($sheets, [string]$name, [bool]$trim) {
    $count = [int](G $sheets 'Count')
    for ($i = 1; $i -le $count; $i++) {
        $s = GA $sheets 'Item' @($i)
        $n = [string](G $s 'Name')
        if ($trim) { $n = $n.Trim() }
        if ($n -eq $name) { return , $s }
    }
    return $null
}

$excel = $null
$wb = $null
$failed = $false
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$mine = @()
try {
    $excel = New-Object -ComObject Excel.Application
    $mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Where-Object { $before -notcontains $_ })
    Put $excel 'Visible' $false
    Put $excel 'DisplayAlerts' $false
    Put $excel 'ScreenUpdating' $false
    Put $excel 'EnableEvents' $false
    $wb = OpenBook $Book
    $sheets = G $wb 'Worksheets'
    $ws = SheetNamed $sheets ([string]$job.sheet) $true
    if ($null -eq $ws) {
        $template = SheetNamed $sheets ([string]$job.template) $false
        if ($null -eq $template) { throw "В книге нет листа-образца «$($job.template)»" }
        $last = GA $sheets 'Item' @([int](G $sheets 'Count'))
        [void](M $template 'Copy' @([Type]::Missing, $last))
        $ws = GA $sheets 'Item' @([int](G $sheets 'Count'))
        Put $ws 'Name' ([string]$job.sheet)
    }
    foreach ($cell in $job.cells) {
        $range = GA $ws 'Range' @([string]$cell.a)
        if ($null -eq $cell.v) { [void](M $range 'ClearContents') }
        elseif ($cell.v -is [string]) { Put $range 'Value2' ([string]$cell.v) }
        else { Put $range 'Value2' ([double]$cell.v) }  # числа из JSON — всегда как double
        if ($null -ne $cell.b) { Put (G $range 'Font') 'Bold' ([bool]$cell.b) }
    }
    if ($job.widths) {  # колонки названий — по самому длинному названию
        foreach ($p in $job.widths.PSObject.Properties) { Put (GA $ws 'Columns' @([string]$p.Name)) 'ColumnWidth' ([double]$p.Value) }
    }
    if ($job.margin_cm) {  # печать: поля, по центру, вписать в 1 страницу (без принтера Excel может не дать — не мешает записи)
        try {
            $m = M $excel 'CentimetersToPoints' @([double]$job.margin_cm)
            $ps = G $ws 'PageSetup'
            if ($job.print_area) { Put $ps 'PrintArea' ([string]$job.print_area) }
            foreach ($side in 'LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin') { Put $ps $side $m }
            Put $ps 'HeaderMargin' 0; Put $ps 'FooterMargin' 0
            Put $ps 'CenterHorizontally' $true; Put $ps 'CenterVertically' $true
            Put $ps 'Zoom' $false; Put $ps 'FitToPagesWide' 1; Put $ps 'FitToPagesTall' 1
        } catch { }
    }
    [void](M $ws 'Activate')
    [void](M (GA $ws 'Range' @('A1')) 'Select')
    [void](M $wb 'Save')
    Write-Output "OK $(G $ws 'Name')"
} catch {
    [Console]::Error.WriteLine($_.Exception.Message + ' (строка ' + $_.InvocationInfo.ScriptLineNumber + ')')
    $failed = $true  # PowerShell 4 с -File после ошибки в try/finally возвращал код 0
} finally {
    try { if ($null -ne $wb) { [void](M $wb 'Close' @($false)) } } catch { }
    # Excel занят окном активации Office (0x800AC472) — ждём, книга уже сохранена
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
