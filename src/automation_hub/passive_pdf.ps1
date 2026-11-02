param(
    [Parameter(Mandatory = $true)][string]$Book,
    [Parameter(Mandatory = $true)][string]$Sheet,
    [string]$Pdf = '',      # сохранить лист в PDF
    [string]$Printer = '',  # или напечатать самим Excel — с параметрами страницы листа, как «Файл → Печать»
    [string]$OutFile = ''   # только для проверки: печать в файл
)
# Лист «Пассив» без окна: область печати, поля, ориентация и «вписать на 1 страницу» берутся из листа.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8  # тексты ошибок по-русски, Python читает UTF-8
$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
    $workbook = $excel.Workbooks.Open($Book, 0, $true)
    $ws = $null
    foreach ($s in @($workbook.Worksheets)) { if ($s.Name.Trim() -eq $Sheet.Trim()) { $ws = $s } }
    if ($null -eq $ws) { throw "no sheet $Sheet" }
    # Excel 2013 (03) без окна не берёт область печати из файла и печатает весь лист со служебными расчётами
    # мелко (16.10.2026) — ставим её заново из имени «Область печати» этого листа
    foreach ($n in @($workbook.Names)) {
        if ($n.Name -like '*!Print_Area') {
            try { if ($n.RefersToRange.Worksheet.Name -eq $ws.Name) { $ws.PageSetup.PrintArea = $n.RefersToRange.Address() } } catch { }
        }
    }
    if ($Printer) {
        # Excel знает принтер как «Имя on NeXX:» (в русском 2013 — «Имя (NeXX:)») — порт из списка принтеров Windows
        $port = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -Name $Printer -ErrorAction SilentlyContinue).$Printer
        if (-not $port) { throw "Принтер «$Printer» не найден" }
        $port = ($port -split ',')[-1]
        foreach ($name in @("$Printer on $port", "$Printer ($port)", "$Printer на $port")) {
            try { $excel.ActivePrinter = $name } catch { }
            if ($excel.ActivePrinter.StartsWith($Printer)) { break }
        }
        if (-not $excel.ActivePrinter.StartsWith($Printer)) { throw "Excel не выбрал принтер «$Printer» ($($excel.ActivePrinter))" }
        $missing = [Type]::Missing
        if ($OutFile) { $ws.PrintOut($missing, $missing, 1, $false, $missing, $true, $true, $OutFile) }
        else { $ws.PrintOut() }
    } else {
        $ws.ExportAsFixedFormat(0, $Pdf, 0, $false, $false) # xlTypePDF, стандартное качество, по области печати
    }
    'OK'
} finally {
    # Неактивированный Office (27.10.2026, OPO_04): Excel рвёт связь, Close падает и прячет настоящую ошибку
    try { if ($null -ne $workbook) { $workbook.Close($false) } } catch { }
    if ($null -ne $excel) { foreach ($i in 1..10) { try { $excel.Quit(); break } catch { Start-Sleep -Milliseconds 500 } } }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
