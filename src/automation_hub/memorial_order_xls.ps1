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
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$mine = @()
try {
    $excel = New-Object -ComObject Excel.Application
    $mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Where-Object { $before -notcontains $_ })
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
    # Неактивированный Office (GO-OKA, 02.11.2026): пока открыт «Мастер активации», Excel занят, а обычный вызов
    # Workbooks.Open после отказа до конца запуска пишет «нет метода Open» — открываем через InvokeMember и ждём
    $CO = [System.__ComObject]; $BF = [Reflection.BindingFlags]
    for ($i = 1; ; $i++) {
        try {
            $books = $CO.InvokeMember('Workbooks', $BF::GetProperty, $null, $excel, $null)
            $workbook = $CO.InvokeMember('Open', $BF::InvokeMethod, $null, $books, @($resolvedPath, 0, $false))
            $sheets = $CO.InvokeMember('Worksheets', $BF::GetProperty, $null, $workbook, $null)
            if ([int]$CO.InvokeMember('Count', $BF::GetProperty, $null, $sheets, $null) -gt 0) { break }
        } catch { if ($i -ge 30) { throw } }
        if ($i -ge 30) { throw 'Excel did not open the workbook: Office is busy (activation window?)' }  # файл без BOM — текст ASCII
        Start-Sleep -Seconds 1
    }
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
        # Pages.Count after a zoom change can be stale; re-setting the same print area and reading the page breaks
        # makes Excel recount.
        $pages = { $sheet.PageSetup.PrintArea = $sheet.PageSetup.PrintArea; [void]$sheet.HPageBreaks.Count; [void]$sheet.VPageBreaks.Count; [int]$sheet.PageSetup.Pages.Count }
        $sheet.PageSetup.PrintArea = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($executor.Row - 1, $lastUsedColumn)).Address()
        $least = & $pages
        $sheet.PageSetup.PrintArea = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($controller.Row, $lastUsedColumn)).Address()
        $fits = $false
        foreach ($size in @(@(48, 60), @(48, 45), @(48, 30), @(48, 15), @(36, 15), @(24, 15))) {
            & $place $size[0] $size[1]
            if ((& $pages) -le $least) { $fits = $true; break }
        }
        if (-not $fits) {
            # The sheet slightly smaller, but not below 90% (customer 21.10.2026); otherwise the signatures
            # go to the next page together with the last 3 rows (a manual break works only with a numeric zoom).
            $area = $sheet.PageSetup.PrintArea
            $sheet.PageSetup.PrintArea = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item(1, $lastUsedColumn)).Address()
            $wide = 100
            $sheet.PageSetup.Zoom = 100
            if ((& $pages) -gt 1) {
                $lo = 10
                while ($wide - $lo -gt 1) {
                    $zoom = [int][math]::Floor(($lo + $wide) / 2)
                    $sheet.PageSetup.Zoom = $zoom
                    if ((& $pages) -le 1) { $lo = $zoom } else { $wide = $zoom }
                }
                $wide = $lo
            }
            $sheet.PageSetup.PrintArea = $area
            & $place 36 30
            $lo = [int][math]::Max(10, [math]::Ceiling($wide * 0.9))
            $sheet.PageSetup.Zoom = $lo
            if ((& $pages) -le $least) {
                $hi = $wide
                while ($hi - $lo -gt 1) {
                    $zoom = [int][math]::Floor(($lo + $hi) / 2)
                    $sheet.PageSetup.Zoom = $zoom
                    if ((& $pages) -le $least) { $lo = $zoom } else { $hi = $zoom }
                }
                $sheet.PageSetup.Zoom = $lo
            } else {
                $sheet.PageSetup.Zoom = $wide
                & $place 48 60
                if ($executor.Row -gt 4) { $sheet.HPageBreaks.Add($sheet.Cells.Item($executor.Row - 3, 1)) | Out-Null }
            }
        }
        $sheet.DisplayPageBreaks = $false
    }
    $workbook.Save() | Out-Null
    'SAVED'  # for the retry in memorial_order_xls.py: after this the file must not be processed again
    if ($PrintAfterProcessing) {
        $workbook.PrintOut()
    }
} finally {
    try { if ($null -ne $workbook) { $workbook.Close($false) } } catch { }
    # Excel занят окном активации Office (0x800AC472) — ждём, ордер уже сохранён
    if ($null -ne $excel) { foreach ($i in 1..10) { try { $excel.Quit(); break } catch { Start-Sleep -Milliseconds 500 } } }
    $excel = $null
    # на GO-OKA Excel после Quit оставался висеть: свой, без окна, снимаем — до сборки мусора (после окна активации
    # WaitForPendingFinalizers ждал Excel ~100 с)
    $alive = { @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $mine -contains $_.Id }) }
    foreach ($i in 1..6) { if (-not (& $alive)) { break }; Start-Sleep -Milliseconds 500 }
    foreach ($p in (& $alive)) { if ($p.MainWindowHandle -eq 0) { try { Stop-Process -Id $p.Id -Force } catch { } } }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
