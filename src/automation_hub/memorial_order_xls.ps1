param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$InputPath,
    [switch]$PrintAfterProcessing
)

$ErrorActionPreference = 'Stop'
$resolvedPath = (Resolve-Path -LiteralPath $InputPath).Path
$extension = [System.IO.Path]::GetExtension($resolvedPath).ToLowerInvariant()
if ($extension -notin '.xls', '.xlsx') {
    throw 'Memorial order must be an XLS or XLSX file'
}
$controllerLabel = -join [char[]](0x041A, 0x043E, 0x043D, 0x0442, 0x0440, 0x043E, 0x043B, 0x0435, 0x0440)
$executorLabel = -join [char[]](0x0418, 0x0441, 0x043F, 0x043E, 0x043B, 0x043D, 0x0438, 0x0442, 0x0435, 0x043B, 0x044C)
# Row heights are set exactly. Requested in pixels (96 dpi); Excel stores points (1 px = 0.75 pt).
# Executor row = 48 px, blank row between executor and controller = 60 px (less if otherwise an extra page).
$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
    $workbook = $excel.Workbooks.Open($resolvedPath, 0, $false)
    foreach ($sheet in @($workbook.Worksheets)) {
        $used = $sheet.UsedRange
        $firstCell = $sheet.Cells.Item($used.Row, $used.Column)
        $candidate = $used.Find($controllerLabel, $firstCell, -4163, 2, 1, 1, $false, $false, $false)
        $controller = $null
        if ($null -ne $candidate) {
            $firstAddress = $candidate.Address($false, $false)
            do {
                if (([string]$candidate.Text) -match ('^\s*' + [regex]::Escape($controllerLabel) + '\s*:')) {
                    $controller = $candidate
                    break
                }
                $candidate = $used.FindNext($candidate)
            } while ($null -ne $candidate -and $candidate.Address($false, $false) -ne $firstAddress)
        }
        if ($null -eq $controller) {
            throw "Controller label was not found on sheet '$($sheet.Name)'"
        }
        $executor = $null
        $candidate = $used.Find($executorLabel, $firstCell, -4163, 2, 1, 1, $false, $false, $false)
        if ($null -ne $candidate) {
            $firstAddress = $candidate.Address($false, $false)
            do {
                if (([string]$candidate.Text) -match ('^\s*' + [regex]::Escape($executorLabel) + '\s*:')) {
                    $executor = $candidate
                    break
                }
                $candidate = $used.FindNext($candidate)
            } while ($null -ne $candidate -and $candidate.Address($false, $false) -ne $firstAddress)
        }
        if ($null -eq $executor) {
            throw "Executor label was not found on sheet '$($sheet.Name)'"
        }
        $firstRowToClear = $controller.Row + 1
        $lastUsedRow = $used.Row + $used.Rows.Count - 1
        $lastUsedColumn = $used.Column + $used.Columns.Count - 1
        if ($firstRowToClear -le $lastUsedRow) {
            $sheet.Range(
                $sheet.Cells.Item($firstRowToClear, $used.Column),
                $sheet.Cells.Item($lastUsedRow, $lastUsedColumn)
            ).ClearContents() | Out-Null
        }
        $sheet.UsedRange.Rows.AutoFit() | Out-Null
        $sheet.Columns.Item(3).ColumnWidth = [double]$sheet.Columns.Item(3).ColumnWidth + 0.75
        $sheet.Columns.Item(6).ColumnWidth = [double]$sheet.Columns.Item(6).ColumnWidth + 0.75
        $sheet.PageSetup.Zoom = $false
        $sheet.PageSetup.FitToPagesWide = 1
        $sheet.PageSetup.FitToPagesTall = $false
        # In the ABS template "Итого" can be immediately above "Исполнитель:".
        # Preserve a normal blank line there by extending the signature row and
        # placing its text at the bottom.  Do not stretch a blank row above
        # "Итого", which would create space in the wrong place.
        $executor.VerticalAlignment = -4107 # xlVAlignBottom

        # Blank row between the two signatures.
        $signatureGapRows = @()
        for ($rowNumber = $executor.Row + 1; $rowNumber -lt $controller.Row; $rowNumber++) {
            $rowValues = $sheet.Range($sheet.Cells.Item($rowNumber, $used.Column), $sheet.Cells.Item($rowNumber, $lastUsedColumn)).Value2
            if (-not (@($rowValues) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })) {
                $signatureGapRows += $rowNumber
                break
            }
        }
        # If the signatures push "Controller" onto an extra page (customer 21.10.2026), shrink the gap
        # 60 -> 45 -> 30 -> 15 px, then the executor row 48 -> 36 -> 24 px; if even that is not enough,
        # 36/30 px and the whole sheet slightly smaller (fit to the page count without signatures).
        $place = {
            param([double]$executorPx, [double]$gapPx)
            $sheet.Rows.Item($executor.Row).RowHeight = $executorPx * 0.75
            foreach ($rowNumber in $signatureGapRows) { $sheet.Rows.Item($rowNumber).RowHeight = $gapPx * 0.75 }
        }
        # Without DisplayPageBreaks a hidden Excel reports 1 page for any sheet.
        # Print area ends at "Controller": blank formatted rows below were printed as an empty extra page.
        $sheet.DisplayPageBreaks = $true
        $pages = { [int]$sheet.PageSetup.Pages.Count }
        $sheet.PageSetup.PrintArea = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($executor.Row - 1, $lastUsedColumn)).Address()
        $least = & $pages
        $sheet.PageSetup.PrintArea = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($controller.Row, $lastUsedColumn)).Address()
        $fits = $false
        foreach ($size in @(@(48, 60), @(48, 45), @(48, 30), @(48, 15), @(36, 15), @(24, 15))) {
            & $place $size[0] $size[1]
            if ((& $pages) -le $least) { $fits = $true; break }
        }
        if (-not $fits) {
            & $place 36 30
            $sheet.PageSetup.FitToPagesTall = $least
        }
        $sheet.DisplayPageBreaks = $false
    }
    $workbook.Save() | Out-Null
    if ($PrintAfterProcessing) {
        $workbook.PrintOut()
    }
} finally {
    if ($null -ne $workbook) { $workbook.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
