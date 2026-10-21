param([Parameter(Mandatory = $true)][string]$Job)
# «Документы дня»: правка скачанных отчётов АБС в Excel (без окна) по правилам заказчика и сохранение в PDF.
# Job — JSON [{id, kind, src, pdf, day}], kind: cg (клиринг-гросс), swift, account (выписка счёта), reval (переоценка),
# plain (как есть).
# Все книги — в одном запуске Excel (на 03 запуск Excel — несколько секунд). Итог по книге — строка JSON.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8  # тексты ошибок Excel — по-русски, Python читает UTF-8
$items = Get-Content -LiteralPath $Job -Raw -Encoding UTF8 | ConvertFrom-Json
$excel = $null

function Pages($ws) {
    try { return [int]$ws.PageSetup.Pages.Count } catch { return [int]$ws.HPageBreaks.Count + 1 }
}

function Setup($ws, [bool]$landscape) {
    $ps = $ws.PageSetup
    try { $ps.PaperSize = 9 } catch { }  # A4 (если драйвер принтера позволяет)
    $ps.Orientation = $(if ($landscape) { 2 } else { 1 })
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = $false
}

function LastRow($ws) {
    $used = $ws.UsedRange
    $last = $used.Row + $used.Rows.Count - 1
    $cols = $used.Column + $used.Columns.Count - 1
    while ($last -gt 1 -and $excel.WorksheetFunction.CountA($ws.Range($ws.Cells.Item($last, 1), $ws.Cells.Item($last, $cols))) -eq 0) { $last-- }
    return $last
}

# «Исполнитель:» на 3 строки ниже последней строки, через строку «Контролер:», строка между ними 65 px.
# Если из-за подписей добавляется лист — сначала сокращаем отступ (3 → 1 строка), потом высоту строки между ними.
function Sign($ws, [int]$row, [int]$col) {
    $std = $ws.StandardHeight
    $state = @{ rows = @() }
    $place = {
        param([int]$skip, [double]$px)
        foreach ($r in $state.rows) { $ws.Cells.Item($r, $col).ClearContents() | Out-Null; $ws.Rows.Item($r).RowHeight = $std }
        $a = $row + $skip
        $ws.Cells.Item($a, $col).Value2 = 'Исполнитель:'
        $ws.Rows.Item($a + 1).RowHeight = $px * 0.75
        $ws.Cells.Item($a + 2, $col).Value2 = 'Контролер:'
        $state.rows = @($a, ($a + 1), ($a + 2))
    }
    & $place 1 15
    $least = Pages $ws
    foreach ($c in @(@(3, 65), @(2, 65), @(1, 65), @(1, 45), @(1, 30), @(1, 15))) {
        & $place $c[0] $c[1]
        if ((Pages $ws) -le $least) { return "$($c[0]) $($c[1])" }
    }
    return 'min'
}

# Автоподбор ширины не видит объединённые ячейки: суммы в них становятся «#####» — расширяем их последний столбец
function FixHashes($ws) {
    $used = $ws.UsedRange
    $values = $used.Value2
    for ($r = 1; $r -le $used.Rows.Count; $r++) {
        for ($c = 1; $c -le $used.Columns.Count; $c++) {
            if (-not ($values[$r, $c] -is [double])) { continue }
            $cell = $used.Cells.Item($r, $c)
            $area = $cell.MergeArea
            $col = $area.Columns.Item($area.Columns.Count).EntireColumn
            for ($i = 0; $i -lt 40 -and ([string]$cell.Text).StartsWith('#'); $i++) { $col.ColumnWidth = [double]$col.ColumnWidth + 1 }
        }
    }
}

function FindCell($ws, [string]$text) {
    $used = $ws.UsedRange
    return $used.Find($text, [Type]::Missing, -4163, 2, 1, 1, $false, $false, $false)  # xlValues, xlPart, по строкам
}

function FindWhole($ws, [string]$text) {
    $used = $ws.UsedRange
    return $used.Find($text, [Type]::Missing, -4163, 1, 1, 1, $false, $false, $false)  # xlWhole
}

function Cg($ws, [string]$day) {
    # 4.1.1 лишние столбцы — по заголовкам первой строки, справа налево
    $drop = @('Формат', 'Банк/Клиент', 'Бик отправителя', 'Бик получателя', 'Статус', 'Дата статуса', 'Счет ГК Дт',
              'Счет ГК Кт', 'Исполнитель', 'Авторизатор', '[Таблица]', 'Филиал')
    $cols = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1
    for ($c = $cols; $c -ge 1; $c--) {
        if ($drop -contains ([string]$ws.Cells.Item(1, $c).Text).Trim()) { $ws.Columns.Item($c).Delete() | Out-Null }
    }
    $head = @{}
    $width = @{}  # ширина столбцов из АБС — потолок для автоширины
    $cols = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1
    for ($c = 1; $c -le $cols; $c++) { $head[([string]$ws.Cells.Item(1, $c).Text).Trim()] = $c; $width[$c] = [double]$ws.Columns.Item($c).ColumnWidth }
    $last = LastRow $ws
    $total = $null  # строка «Кол-во» внизу отчёта АБС
    for ($r = 2; $r -le $last; $r++) { if (([string]$ws.Cells.Item($r, 1).Text).Trim() -like 'Кол-во*') { $total = $r; break } }
    $end = $(if ($total) { $total - 1 } else { $last })
    # 4.1.2 номера счетов — текстом, все цифры
    foreach ($name in @('Счет клиента отправителя', 'Счет клиента получателя')) {
        if (-not $head.ContainsKey($name)) { continue }
        $c = $head[$name]
        for ($r = 2; $r -le $end; $r++) {
            $cell = $ws.Cells.Item($r, $c)
            $value = $cell.Value2
            $cell.NumberFormat = '@'
            if ($value -is [double]) { $cell.Value2 = ([decimal]$value).ToString('0') }
        }
    }
    # 4.1.3 количество по столбцу «Гросс/Клиринг» — внизу, в строке «Кол-во»
    $gc = $head['Гросс/Клиринг']
    $count = 0
    for ($r = 2; $r -le $end; $r++) { if (([string]$ws.Cells.Item($r, $gc).Text).Trim()) { $count++ } }
    if (-not $total) { $total = $last + 1 }
    $ws.Cells.Item($total, $gc).Value2 = [double]$count  # Int32 через COM здесь не проходит, число — double
    # 4.1.4 строка сверху, над «Назначение платежа» — дата отчёта
    $ws.Rows.Item(1).Insert() | Out-Null
    $total++
    $dc = $ws.Cells.Item(1, $head['Назначение платежа'])
    $dc.NumberFormat = '@'
    $dc.Value2 = $day
    $dc.HorizontalAlignment = -4152  # xlRight: дата у правого края ячейки (заказчик 21.10.2026)
    # 4.1.0 ширина столбцов и высота строк — по содержимому. Длинные названия и назначения (в исходящих их много)
    # растягивали столбцы в одну строку, и вписывание в лист мельчило шрифт: шире, чем в АБС, не делаем — переносим по словам
    $ws.Cells.EntireColumn.AutoFit() | Out-Null
    for ($c = 1; $c -le $cols; $c++) {
        if ([double]$ws.Columns.Item($c).ColumnWidth -gt $width[$c]) {
            $ws.Columns.Item($c).ColumnWidth = $width[$c]
            $ws.Range($ws.Cells.Item(3, $c), $ws.Cells.Item($total - 1, $c)).WrapText = $true
        }
    }
    $ws.Cells.EntireRow.AutoFit() | Out-Null
    FixHashes $ws
    # 4.1.6 разметка страницы
    Setup $ws $true
    $ps = $ws.PageSetup
    $ps.TopMargin = $excel.CentimetersToPoints(3.5)
    $ps.BottomMargin = $excel.CentimetersToPoints(1.9)
    $ps.LeftMargin = $excel.CentimetersToPoints(0.3)
    $ps.RightMargin = $excel.CentimetersToPoints(0.3)
    $ps.CenterHorizontally = $true
    $ps.CenterVertically = $false
    # 4.1.5 подписи — в столбце B
    $sign = Sign $ws $total 2
    return @{ rows = $count; sign = $sign }
}

function Swift($ws) {
    $ws.Rows.Item(3).Delete() | Out-Null  # служебная строка АБС
    $last = LastRow $ws
    # в самом низу — одинокое число (номер страницы АБС): убрать
    $cols = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1
    $cells = @(); for ($c = 1; $c -le $cols; $c++) { $t = ([string]$ws.Cells.Item($last, $c).Text).Trim(); if ($t) { $cells += , @($c, $t) } }
    if ($cells.Count -eq 1 -and $cells[0][1] -match '^\d+$') { $ws.Cells.Item($last, $cells[0][0]).MergeArea.ClearContents() | Out-Null; $last = LastRow $ws }
    $ws.Cells.EntireColumn.AutoFit() | Out-Null
    FixHashes $ws
    # «Получатель» — переносить по словам, как «Отправитель» (ширина — как у столбцов отправителя): лист уже, шрифт крупнее
    $recv = FindWhole $ws 'Получатель'
    $send = FindWhole $ws 'Отправитель'
    if ($null -ne $recv -and $null -ne $send) {
        $area = $send.MergeArea
        [double]$w = 0
        for ($i = 1; $i -le $area.Columns.Count; $i++) { $w += [double]$ws.Columns.Item($area.Column + $i - 1).ColumnWidth }
        $rc = [int]$recv.Column
        $ws.Columns.Item($rc).ColumnWidth = [double][Math]::Min(255.0, [Math]::Max($w, 12.0))
        for ($r = $recv.Row + 1; $r -le $last; $r++) {
            $cell = $ws.Cells.Item($r, $rc)
            if (-not ([string]$cell.Text).Trim()) { continue }
            $h = [double]$ws.Rows.Item($r).RowHeight
            $cell.WrapText = $true
            $ws.Rows.Item($r).AutoFit() | Out-Null  # объединённые ячейки отправителя автовысота не видит — высоту не уменьшаем
            if ([double]$ws.Rows.Item($r).RowHeight -lt $h) { $ws.Rows.Item($r).RowHeight = $h }
        }
    }
    Setup $ws $false
    # подписи — под последней строкой («Количество: … Сумма: …»), в столбце «Сумма:»
    $col = 2
    for ($c = 1; $c -le $cols; $c++) { if (([string]$ws.Cells.Item($last, $c).Text).Trim() -like 'Сумм*') { $col = $c; break } }
    $sign = Sign $ws $last $col
    return @{ sign = $sign }
}

# Ордер по переоценке: из подписей оставить только «Исполнитель» (заказчик 21.10.2026)
function Reval($ws) {
    $hit = FindCell $ws 'Контролер'
    if ($null -ne $hit) {
        $last = LastRow $ws
        $ws.Range($ws.Rows.Item($hit.Row), $ws.Rows.Item($last)).Delete() | Out-Null
    }
    Setup $ws ($ws.PageSetup.Orientation -eq 2)
    return @{}
}

function Account($ws) {
    $hit = FindCell $ws 'Дата печати'
    if ($null -ne $hit) { $hit.MergeArea.ClearContents() | Out-Null }
    $last = LastRow $ws
    # длинное «Назначение платежа» (последний столбец) Excel печатает целиком правее таблицы — и вписывание
    # по ширине делает всё мелким; переносим текст по словам внутри столбца
    $cols = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1
    $ws.Range($ws.Cells.Item(5, $cols), $ws.Cells.Item($last, $cols)).WrapText = $true
    $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item($last, $cols)).Rows.AutoFit() | Out-Null
    $ws.PageSetup.PrintArea = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($last + 6, $cols)).Address()
    Setup $ws $false
    # подписи — в столбце «Корреспондент»
    $head = FindWhole $ws 'Корреспондент'
    $sign = Sign $ws $last $(if ($null -ne $head) { $head.Column } else { 1 })
    return @{ sign = $sign }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
    foreach ($item in @($items)) {
        $book = $null
        try {
            $book = $excel.Workbooks.Open($item.src, 0, $false)
            $ws = $book.Worksheets.Item(1)
            switch ($item.kind) {
                'cg' { $info = Cg $ws $item.day }
                'swift' { $info = Swift $ws }
                'account' { $info = Account $ws }
                'reval' { $info = Reval $ws }
                default { Setup $ws ($ws.PageSetup.Orientation -eq 2); $info = @{} }
            }
            $book.Save() | Out-Null
            $ws.ExportAsFixedFormat(0, $item.pdf, 0, $false, $false)  # xlTypePDF, стандартное качество
            $info.src = $item.src; $info.pages = Pages $ws; $info.ok = $true
        } catch {
            $info = @{ src = $item.src; ok = $false; error = $_.Exception.Message + " (строка " + $_.InvocationInfo.ScriptLineNumber + ")" }
        } finally {
            if ($null -ne $book) { $book.Close($false) }
        }
        $info.id = $item.id
        'JSON ' + (ConvertTo-Json $info -Compress)
    }
} finally {
    if ($null -ne $excel) { $excel.Quit() }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
