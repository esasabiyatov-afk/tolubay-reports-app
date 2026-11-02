param(
    [Parameter(Mandatory = $true)][string]$Book,   # копия книги, в которую пишем (не оригинал)
    [Parameter(Mandatory = $true)][string]$Plan    # JSON: sheet, template, cells[{a, v, b}]
)
# Пишет лист «Пассив» за день средствами самого Excel, чтобы книга сохранилась без потерь
# (настройки печати, цепочка формул и прочее остаются как были).
$ErrorActionPreference = 'Stop'
$job = Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
$excel = $null
$wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false
    $wb = $excel.Workbooks.Open($Book, 0, $false)
    $ws = $null
    foreach ($sheet in $wb.Worksheets) { if ($sheet.Name.Trim() -eq $job.sheet) { $ws = $sheet } }
    if ($null -eq $ws) {
        $template = $null
        foreach ($sheet in $wb.Worksheets) { if ($sheet.Name -eq $job.template) { $template = $sheet } }
        if ($null -eq $template) { throw "В книге нет листа-образца «$($job.template)»" }
        $last = $wb.Worksheets.Item($wb.Worksheets.Count)
        $template.Copy([Type]::Missing, $last)
        $ws = $wb.Worksheets.Item($wb.Worksheets.Count)
        $ws.Name = $job.sheet
    }
    foreach ($cell in $job.cells) {
        $range = $ws.Range($cell.a)
        if ($null -eq $cell.v) { [void]$range.ClearContents() }
        elseif ($cell.v -is [string]) { $range.Value2 = [string]$cell.v }
        else { $range.Value2 = [double]$cell.v }  # числа из JSON — всегда как double
        if ($null -ne $cell.b) { $range.Font.Bold = [bool]$cell.b }
    }
    if ($job.widths) {  # колонки названий — по самому длинному названию
        foreach ($p in $job.widths.PSObject.Properties) { $ws.Columns($p.Name).ColumnWidth = [double]$p.Value }
    }
    if ($job.margin_cm) {  # печать: поля, по центру, вписать в 1 страницу (без принтера Excel может не дать — не мешает записи)
        try {
            $m = $excel.CentimetersToPoints([double]$job.margin_cm)
            $ps = $ws.PageSetup
            if ($job.print_area) { $ps.PrintArea = [string]$job.print_area }
            $ps.LeftMargin = $m; $ps.RightMargin = $m; $ps.TopMargin = $m; $ps.BottomMargin = $m
            $ps.HeaderMargin = 0; $ps.FooterMargin = 0
            $ps.CenterHorizontally = $true; $ps.CenterVertically = $true
            $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = 1
        } catch { }
    }
    $ws.Activate()
    [void]$ws.Range('A1').Select()
    $wb.Save()
    Write-Output "OK $($ws.Name)"
}
finally {
    try { if ($null -ne $wb) { $wb.Close($false) } } catch { }
    if ($null -ne $excel) {
        # Excel занят окном активации Office (0x800AC472) — ждём, книга уже сохранена
        foreach ($i in 1..10) { try { $excel.Quit(); break } catch { Start-Sleep -Milliseconds 500 } }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
