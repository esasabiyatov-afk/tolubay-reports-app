param(
    [Parameter(Mandatory = $true)][string]$Book,
    [Parameter(Mandatory = $true)][string]$Sheet,
    [string]$Pdf = '',      # сохранить лист в PDF
    [string]$Printer = '',  # или напечатать самим Excel — с параметрами страницы листа, как «Файл → Печать»
    [string]$OutFile = ''   # только для проверки: печать в файл
)
# Лист «Пассив» без окна: область печати, поля, ориентация и «вписать на 1 страницу» берутся из листа.
$ErrorActionPreference = 'Stop'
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
    if ($Printer) {
        # Excel знает принтер как «Имя on NeXX:» — порт берём из списка принтеров Windows пользователя
        $port = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -Name $Printer -ErrorAction SilentlyContinue).$Printer
        if (-not $port) { throw "Принтер «$Printer» не найден" }
        $active = "$Printer on $(($port -split ',')[-1])"
        $missing = [Type]::Missing
        if ($OutFile) { $ws.PrintOut($missing, $missing, 1, $false, $active, $true, $true, $OutFile) }
        else { $ws.PrintOut($missing, $missing, 1, $false, $active) }
    } else {
        $ws.ExportAsFixedFormat(0, $Pdf, 0, $false, $false) # xlTypePDF, стандартное качество, по области печати
    }
    'OK'
} finally {
    if ($null -ne $workbook) { $workbook.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
