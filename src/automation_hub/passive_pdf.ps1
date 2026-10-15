param(
    [Parameter(Mandatory = $true)][string]$Book,
    [Parameter(Mandatory = $true)][string]$Sheet,
    [Parameter(Mandatory = $true)][string]$Pdf
)
# Лист «Пассив» → PDF самим Excel, без окна: область печати и «вписать на 1 страницу» берутся из листа.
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
    $ws.ExportAsFixedFormat(0, $Pdf, 0, $false, $false) # xlTypePDF, стандартное качество, по области печати
    'OK'
} finally {
    if ($null -ne $workbook) { $workbook.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
