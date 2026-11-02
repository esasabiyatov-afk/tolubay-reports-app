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
# Неактивированный Office (GO-OKA, 02.11.2026): пока открыт «Мастер активации», Excel отклоняет вызовы, а обычный
# вызов PowerShell ($sheet.UsedRange, $x.Workbooks.Open …) после такого отказа до конца запуска возвращает пусто или
# «нет метода» — ордер оставался необработанным (лишние листы в пачке). Поэтому к Excel — только через InvokeMember
# (G/GA/Put/M, как в day_docs_xls.ps1): его отказ не запоминается.
$CO = [System.__ComObject]
$BF = [Reflection.BindingFlags]
function Raw($o) { if ($o -is [Management.Automation.PSObject]) { return , $o.psobject.BaseObject } return , $o }
function G($o, [string]$n) { return , $CO.InvokeMember($n, $BF::GetProperty, $null, (Raw $o), $null) }
function ComArgs([object[]]$a) { for ($i = 0; $i -lt $a.Count; $i++) { $a[$i] = Raw $a[$i] }; return , $a }
function GA($o, [string]$n, [object[]]$a) { return , $CO.InvokeMember($n, $BF::GetProperty, $null, (Raw $o), (ComArgs $a)) }
function Put($o, [string]$n, $v) { [void]$CO.InvokeMember($n, $BF::SetProperty, $null, (Raw $o), @((Raw $v))) }
function M($o, [string]$n, [object[]]$a = @()) { return , $CO.InvokeMember($n, $BF::InvokeMethod, $null, (Raw $o), (ComArgs $a)) }
function Cell($ws, [int]$r, [int]$c) { return , (GA (G $ws 'Cells') 'Item' @($r, $c)) }
function Rng($ws, [int]$r1, [int]$c1, [int]$r2, [int]$c2) { return , (GA $ws 'Range' @((Cell $ws $r1 $c1), (Cell $ws $r2 $c2))) }
function Row($ws, [int]$r) { return , (GA (G $ws 'Rows') 'Item' @($r)) }
function Col($ws, [int]$c) { return , (GA (G $ws 'Columns') 'Item' @($c)) }

# Label cell like "Controller :" (Find + FindNext over the used range)
function FindLabel($used, $firstCell, [string]$label) {
    $candidate = M $used 'Find' @($label, $firstCell, -4163, 2, 1, 1, $false, $false, $false)
    if ($null -eq $candidate) { return $null }
    $firstAddress = GA $candidate 'Address' @($false, $false)
    do {
        if (([string](G $candidate 'Text')) -match ('^\s*' + [regex]::Escape($label) + '\s*:')) { return , $candidate }
        $candidate = M $used 'FindNext' @($candidate)
    } while ($null -ne $candidate -and (GA $candidate 'Address' @($false, $false)) -ne $firstAddress)
    return $null
}

$excel = $null
$workbook = $null
$failed = $false
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$mine = @()
try {
    $excel = New-Object -ComObject Excel.Application
    $mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Where-Object { $before -notcontains $_ })
    Put $excel 'Visible' $false
    Put $excel 'DisplayAlerts' $false
    Put $excel 'AutomationSecurity' 3 # msoAutomationSecurityForceDisable
    for ($i = 1; ; $i++) {  # wait until Excel opens the workbook with its sheets (activation window is closed by the app)
        try {
            $workbook = M (G $excel 'Workbooks') 'Open' @($resolvedPath, 0, $false)
            if ([int](G (G $workbook 'Worksheets') 'Count') -gt 0) { break }
        } catch { if ($i -ge 30) { throw } }
        if ($i -ge 30) { throw 'Excel did not open the workbook: Office is busy (activation window?)' }  # файл без BOM — текст ASCII
        Start-Sleep -Seconds 1
    }
    $sheets = G $workbook 'Worksheets'
    for ($sheetIndex = 1; $sheetIndex -le [int](G $sheets 'Count'); $sheetIndex++) {
        $sheet = GA $sheets 'Item' @($sheetIndex)
        $used = G $sheet 'UsedRange'
        $usedRow = [int](G $used 'Row')
        $usedColumn = [int](G $used 'Column')
        $firstCell = Cell $sheet $usedRow $usedColumn
        $controller = FindLabel $used $firstCell $controllerLabel
        if ($null -eq $controller) {
            throw "Controller label was not found on sheet '$(G $sheet 'Name')'"
        }
        $executor = FindLabel $used $firstCell $executorLabel
        if ($null -eq $executor) {
            throw "Executor label was not found on sheet '$(G $sheet 'Name')'"
        }
        $controllerRow = [int](G $controller 'Row')
        $executorRow = [int](G $executor 'Row')
        $firstRowToClear = $controllerRow + 1
        $lastUsedRow = $usedRow + [int](G (G $used 'Rows') 'Count') - 1
        $lastUsedColumn = $usedColumn + [int](G (G $used 'Columns') 'Count') - 1
        if ($firstRowToClear -le $lastUsedRow) {
            [void](M (Rng $sheet $firstRowToClear $usedColumn $lastUsedRow $lastUsedColumn) 'ClearContents')
        }
        [void](M (G (G $sheet 'UsedRange') 'Rows') 'AutoFit')
        foreach ($c in @(3, 6)) { $column = Col $sheet $c; Put $column 'ColumnWidth' ([double](G $column 'ColumnWidth') + 0.75) }
        $ps = G $sheet 'PageSetup'
        Put $ps 'Zoom' $false
        Put $ps 'FitToPagesWide' 1
        Put $ps 'FitToPagesTall' $false
        # In the ABS template "Итого" can be immediately above "Исполнитель:".
        # Preserve a normal blank line there by extending the signature row and
        # placing its text at the bottom.  Do not stretch a blank row above
        # "Итого", which would create space in the wrong place.
        Put $executor 'VerticalAlignment' (-4107) # xlVAlignBottom

        # Blank row between the two signatures.
        $signatureGapRows = @()
        for ($rowNumber = $executorRow + 1; $rowNumber -lt $controllerRow; $rowNumber++) {
            $rowValues = G (Rng $sheet $rowNumber $usedColumn $rowNumber $lastUsedColumn) 'Value2'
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
            Put (Row $sheet $executorRow) 'RowHeight' ($executorPx * 0.75)
            foreach ($rowNumber in $signatureGapRows) { Put (Row $sheet $rowNumber) 'RowHeight' ($gapPx * 0.75) }
        }
        # Without DisplayPageBreaks a hidden Excel reports 1 page for any sheet.
        # Print area ends at "Controller": blank formatted rows below were printed as an empty extra page.
        Put $sheet 'DisplayPageBreaks' $true
        # Pages.Count after a zoom change can be stale; re-setting the same print area and reading the page breaks
        # makes Excel recount.
        $pages = {
            Put $ps 'PrintArea' (G $ps 'PrintArea')
            [void](G (G $sheet 'HPageBreaks') 'Count'); [void](G (G $sheet 'VPageBreaks') 'Count')
            [int](G (G $ps 'Pages') 'Count')
        }
        $area = { param([int]$lastRow) G (Rng $sheet 1 1 $lastRow $lastUsedColumn) 'Address' }
        Put $ps 'PrintArea' (& $area ($executorRow - 1))
        $least = & $pages
        Put $ps 'PrintArea' (& $area $controllerRow)
        $fits = $false
        foreach ($size in @(@(48, 60), @(48, 45), @(48, 30), @(48, 15), @(36, 15), @(24, 15))) {
            & $place $size[0] $size[1]
            if ((& $pages) -le $least) { $fits = $true; break }
        }
        if (-not $fits) {
            # The sheet slightly smaller, but not below 90% (customer 21.10.2026); otherwise the signatures
            # go to the next page together with the last 3 rows (a manual break works only with a numeric zoom).
            $fullArea = G $ps 'PrintArea'
            Put $ps 'PrintArea' (& $area 1)
            $wide = 100
            Put $ps 'Zoom' 100
            if ((& $pages) -gt 1) {
                $lo = 10
                while ($wide - $lo -gt 1) {
                    $zoom = [int][math]::Floor(($lo + $wide) / 2)
                    Put $ps 'Zoom' $zoom
                    if ((& $pages) -le 1) { $lo = $zoom } else { $wide = $zoom }
                }
                $wide = $lo
            }
            Put $ps 'PrintArea' $fullArea
            & $place 36 30
            $lo = [int][math]::Max(10, [math]::Ceiling($wide * 0.9))
            Put $ps 'Zoom' $lo
            if ((& $pages) -le $least) {
                $hi = $wide
                while ($hi - $lo -gt 1) {
                    $zoom = [int][math]::Floor(($lo + $hi) / 2)
                    Put $ps 'Zoom' $zoom
                    if ((& $pages) -le $least) { $lo = $zoom } else { $hi = $zoom }
                }
                Put $ps 'Zoom' $lo
            } else {
                Put $ps 'Zoom' $wide
                & $place 48 60
                if ($executorRow -gt 4) { [void](M (G $sheet 'HPageBreaks') 'Add' @((Cell $sheet ($executorRow - 3) 1))) }
            }
        }
        Put $sheet 'DisplayPageBreaks' $false
    }
    [void](M $workbook 'Save')
    'SAVED'  # for the retry in memorial_order_xls.py: after this the file must not be processed again
    if ($PrintAfterProcessing) {
        [void](M $workbook 'PrintOut')
    }
} catch {
    # PowerShell 4 (-File) exits with code 0 after an error in try/finally — Python took an unprocessed order as done
    [Console]::Error.WriteLine($_.Exception.Message + ' (line ' + $_.InvocationInfo.ScriptLineNumber + ')')
    $failed = $true
} finally {
    try { if ($null -ne $workbook) { [void](M $workbook 'Close' @($false)) } } catch { }
    # Excel занят окном активации Office (0x800AC472) — ждём, ордер уже сохранён
    if ($null -ne $excel) { foreach ($i in 1..10) { try { [void](M $excel 'Quit'); break } catch { Start-Sleep -Milliseconds 500 } } }
    $excel = $null
    # на GO-OKA Excel после Quit оставался висеть: свой, без окна, снимаем — до сборки мусора (после окна активации
    # WaitForPendingFinalizers ждал Excel ~100 с)
    $alive = { @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $mine -contains $_.Id }) }
    foreach ($i in 1..6) { if (-not (& $alive)) { break }; Start-Sleep -Milliseconds 500 }
    foreach ($p in (& $alive)) { if ($p.MainWindowHandle -eq 0) { try { Stop-Process -Id $p.Id -Force } catch { } } }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
if ($failed) { exit 1 }
