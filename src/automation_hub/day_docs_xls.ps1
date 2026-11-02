param([Parameter(Mandatory = $true)][string]$Job)
# «Документы дня»: правка скачанных отчётов АБС в Excel (без окна) по правилам заказчика и сохранение в PDF.
# Job — JSON [{id, kind, src, pdf, day}], kind: cg (клиринг-гросс), swift, account (выписка счёта), reval (переоценка),
# plain (как есть).
# Все книги — в одном запуске Excel (на 03 запуск Excel — несколько секунд). Итог по книге — строка JSON.
# К ячейкам Excel обращаемся через G/GA/Put/M (InvokeMember), а не $range.Text: на 03 (PowerShell 4, Excel 2013)
# обычный вызов к ячейке — 0,05–0,1 с, и один SWIFT правился 6 минут; InvokeMember — в 50 раз быстрее.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8  # тексты ошибок Excel — по-русски, Python читает UTF-8
$items = Get-Content -LiteralPath $Job -Raw -Encoding UTF8 | ConvertFrom-Json
$excel = $null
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
function Text($o) { return ([string](G $o 'Text')).Trim() }

function LastCol($ws) {
    $used = G $ws 'UsedRange'
    return [int](G $used 'Column') + [int](G (G $used 'Columns') 'Count') - 1
}

function Pages($ws) {
    Put $ws 'DisplayPageBreaks' $true  # без этого Excel без окна на любой лист отвечает «1 страница»
    # Pages.Count после смены масштаба бывает старым (клиринг-гросс 22.10.2026 — 4 листа при любом масштабе);
    # пересчёт — повторно задать ту же область печати, затем обратиться к разрывам
    $ps = G $ws 'PageSetup'
    $area = [string](G $ps 'PrintArea')
    if ($area) { Put $ps 'PrintArea' $area }
    [void](G (G $ws 'HPageBreaks') 'Count'); [void](G (G $ws 'VPageBreaks') 'Count')
    try { return [int](G (G (G $ws 'PageSetup') 'Pages') 'Count') } catch { return [int](G (G $ws 'HPageBreaks') 'Count') + 1 }
}

function Setup($ws, [bool]$landscape) {
    $ps = G $ws 'PageSetup'
    try { Put $ps 'PaperSize' 9 } catch { }  # A4 (если драйвер принтера позволяет)
    Put $ps 'Orientation' $(if ($landscape) { 2 } else { 1 })
    Put $ps 'Zoom' $false
    Put $ps 'FitToPagesWide' 1
    Put $ps 'FitToPagesTall' $false
}

function LastRow($ws) {  # последняя непустая строка: поиск «*» с конца листа (xlFormulas, по строкам, назад)
    $hit = M (G $ws 'Cells') 'Find' @('*', [Type]::Missing, -4123, 2, 1, 2, $false, $false, $false)
    if ($null -eq $hit) { return 1 }
    return [int](G $hit 'Row')
}

# «Исполнитель:» на 3 строки ниже последней строки, через строку «Контролер:», строка между ними 65 px.
# Если из-за подписей добавляется лист — сначала сокращаем отступ (3 → 1 строка), потом высоту строки между ними;
# не хватило и этого — 1 строка, 30 px, и весь лист чуть мельче (не мельче 90%), иначе — разрыв листа.
function Sign($ws, [int]$row, [int]$col) {
    # область печати — до последней строки с текстом: пустые оформленные строки ниже Excel печатает лишним листом
    $cols = LastCol $ws
    $ps = G $ws 'PageSetup'
    Put $ps 'PrintArea' (G (Rng $ws 1 1 $row $cols) 'Address')
    $least = Pages $ws
    $std = G $ws 'StandardHeight'
    $state = @{ rows = @() }
    $place = {
        param([int]$skip, [double]$px)
        foreach ($r in $state.rows) { [void](M (Cell $ws $r $col) 'ClearContents'); Put (Row $ws $r) 'RowHeight' $std }
        $a = $row + $skip
        # пустые строки до «Исполнитель» — обычной высоты: в шаблоне АБС под таблицей строка в 190–300 pt
        # (в SWIFT и выписках подписи уходили вниз листа с большим пробелом — заказчик 22.10.2026)
        for ($r = $row + 1; $r -lt $a; $r++) { Put (Row $ws $r) 'RowHeight' $std }
        Put (Cell $ws $a $col) 'Value2' 'Исполнитель:'
        Put (Row $ws ($a + 1)) 'RowHeight' ($px * 0.75)
        Put (Cell $ws ($a + 2) $col) 'Value2' 'Контролер:'
        $state.rows = @($a, ($a + 1), ($a + 2))
        Put $ps 'PrintArea' (G (Rng $ws 1 1 ($a + 2) $cols) 'Address')
    }
    foreach ($c in @(@(3, 65), @(2, 65), @(1, 65), @(1, 45), @(1, 30), @(1, 15))) {
        & $place $c[0] $c[1]
        if ((Pages $ws) -le $least) { return "$($c[0]) $($c[1])" }
    }
    # лист мельче — не больше чем до 90% (заказчик 21.10.2026); не хватило — подписи на следующий лист
    # вместе с 3 последними строками (ручной разрыв; при «вписать в ширину» Excel их не видит — масштаб числом)
    $wide = WideZoom $ws $ps $cols
    & $place 1 30
    $lo = [int][math]::Max(10, [math]::Ceiling($wide * 0.9))
    Put $ps 'Zoom' $lo
    if ((Pages $ws) -le $least) {
        $hi = $wide
        while ($hi - $lo -gt 1) {
            $z = [int][math]::Floor(($lo + $hi) / 2)
            Put $ps 'Zoom' $z
            if ((Pages $ws) -le $least) { $lo = $z } else { $hi = $z }
        }
        Put $ps 'Zoom' $lo
        return "zoom $lo/$wide"
    }
    Put $ps 'Zoom' $wide
    & $place 3 65
    if ($row -gt 3) { [void](M (G $ws 'HPageBreaks') 'Add' @((Cell $ws ($row - 2) 1))) }
    return 'break'
}

# «1 страница в ширину» числом: наибольший масштаб, при котором первая строка — на одном листе
function WideZoom($ws, $ps, [int]$cols) {
    $area = G $ps 'PrintArea'
    Put $ps 'PrintArea' (G (Rng $ws 1 1 1 $cols) 'Address')
    $lo = 10; $hi = 100
    Put $ps 'Zoom' $hi
    if ((Pages $ws) -gt 1) {
        while ($hi - $lo -gt 1) {
            $z = [int][math]::Floor(($lo + $hi) / 2)
            Put $ps 'Zoom' $z
            if ((Pages $ws) -le 1) { $lo = $z } else { $hi = $z }
        }
        $hi = $lo
    }
    Put $ps 'PrintArea' $area
    return $hi
}

# Непустые ячейки диапазона (SpecialCells — без перебора пустых)
function Filled($range) {
    $cells = G $range 'Cells'
    if ([int](G $cells 'Count') -eq 1) { return , @(GA $cells 'Item' @(1, 1)) }  # у одной ячейки SpecialCells ищет по всему листу
    try { $found = M $range 'SpecialCells' @(2) } catch { return , @() }  # xlCellTypeConstants; пусто — ошибка
    return , @(foreach ($c in (G $found 'Cells')) { Raw $c })
}

# Автоподбор ширины не видит объединённые ячейки: суммы в них становятся «#####» — расширяем их последний столбец.
# Только ячейки с числами (SpecialCells): перебор всего листа по ячейкам на 03 шёл 5,5 минуты
function FixHashes($ws) {
    try { $nums = M (G $ws 'UsedRange') 'SpecialCells' @(2, 1) } catch { return }  # xlCellTypeConstants, xlNumbers; нет чисел — ошибка
    foreach ($cell in (G $nums 'Cells')) {
        if (-not (Text $cell).StartsWith('#')) { continue }
        $area = G $cell 'MergeArea'
        $cols = G $area 'Columns'
        $col = G (GA $cols 'Item' @([int](G $cols 'Count'))) 'EntireColumn'
        for ($i = 0; $i -lt 40 -and (Text $cell).StartsWith('#'); $i++) { Put $col 'ColumnWidth' ([double](G $col 'ColumnWidth') + 1) }
    }
}

function FindCell($ws, [string]$text) {  # xlValues, xlPart, по строкам
    return , (M (G $ws 'UsedRange') 'Find' @($text, [Type]::Missing, -4163, 2, 1, 1, $false, $false, $false))
}

function FindWhole($ws, [string]$text) {  # xlWhole
    return , (M (G $ws 'UsedRange') 'Find' @($text, [Type]::Missing, -4163, 1, 1, 1, $false, $false, $false))
}

function Cg($ws, [string]$day) {
    # 4.1.1 лишние столбцы — по заголовкам первой строки, справа налево
    $drop = @('Формат', 'Банк/Клиент', 'Бик отправителя', 'Бик получателя', 'Статус', 'Дата статуса', 'Счет ГК Дт',
              'Счет ГК Кт', 'Исполнитель', 'Авторизатор', '[Таблица]', 'Филиал')
    $cols = LastCol $ws
    for ($c = $cols; $c -ge 1; $c--) {
        if ($drop -contains (Text (Cell $ws 1 $c))) { [void](M (Col $ws $c) 'Delete') }
    }
    $head = @{}
    $width = @{}  # ширина столбцов из АБС — потолок для автоширины
    $cols = LastCol $ws
    for ($c = 1; $c -le $cols; $c++) { $head[(Text (Cell $ws 1 $c))] = $c; $width[$c] = [double](G (Col $ws $c) 'ColumnWidth') }
    $last = LastRow $ws
    $total = $null  # строка «Кол-во» внизу отчёта АБС
    for ($r = 2; $r -le $last; $r++) { if ((Text (Cell $ws $r 1)) -like 'Кол-во*') { $total = $r; break } }
    $end = $(if ($total) { $total - 1 } else { $last })
    # 4.1.2 номера счетов — текстом, все цифры
    foreach ($name in @('Счет клиента отправителя', 'Счет клиента получателя')) {
        if (-not $head.ContainsKey($name)) { continue }
        $c = $head[$name]
        for ($r = 2; $r -le $end; $r++) {
            $cell = Cell $ws $r $c
            $value = G $cell 'Value2'
            Put $cell 'NumberFormat' '@'
            if ($value -is [double]) { Put $cell 'Value2' (([decimal]$value).ToString('0')) }
        }
    }
    # 4.1.3 количество по столбцу «Гросс/Клиринг» — внизу, в строке «Кол-во»
    $gc = $head['Гросс/Клиринг']
    $count = 0
    for ($r = 2; $r -le $end; $r++) { if (Text (Cell $ws $r $gc)) { $count++ } }
    if (-not $total) { $total = $last + 1 }
    Put (Cell $ws $total $gc) 'Value2' ([double]$count)  # Int32 через COM здесь не проходит, число — double
    # 4.1.4 строка сверху, над «Назначение платежа» — дата отчёта
    [void](M (Row $ws 1) 'Insert')
    $total++
    $dc = Cell $ws 1 $head['Назначение платежа']
    Put $dc 'NumberFormat' '@'
    Put $dc 'Value2' $day
    Put $dc 'HorizontalAlignment' (-4152)  # xlRight: дата у правого края ячейки (заказчик 21.10.2026)
    # 4.1.0 ширина столбцов и высота строк — по содержимому. Длинные названия и назначения (в исходящих их много)
    # растягивали столбцы в одну строку, и вписывание в лист мельчило шрифт: шире, чем в АБС, не делаем — переносим по словам
    [void](M (G (G $ws 'Cells') 'EntireColumn') 'AutoFit')
    for ($c = 1; $c -le $cols; $c++) {
        $column = Col $ws $c
        if ([double](G $column 'ColumnWidth') -gt $width[$c]) {
            Put $column 'ColumnWidth' $width[$c]
            Put (Rng $ws 3 $c ($total - 1) $c) 'WrapText' $true
        }
    }
    [void](M (G (G $ws 'Cells') 'EntireRow') 'AutoFit')
    FixHashes $ws
    # 4.1.6 разметка страницы
    Setup $ws $true
    $ps = G $ws 'PageSetup'
    Put $ps 'TopMargin' (M $excel 'CentimetersToPoints' @(2.8))  # заказчик 22.10.2026 (было 3,5)
    Put $ps 'BottomMargin' (M $excel 'CentimetersToPoints' @(0.8))  # без нижнего колонтитула (заказчик 22.10.2026)
    foreach ($f in @('LeftFooter', 'CenterFooter', 'RightFooter')) { Put $ps $f '' }
    Put $ps 'FooterMargin' 0
    Put $ps 'LeftMargin' (M $excel 'CentimetersToPoints' @(0.6))  # принтер обрезал левый край при 0,3 (заказчик 22.10.2026)
    Put $ps 'RightMargin' (M $excel 'CentimetersToPoints' @(0.3))
    Put $ps 'CenterHorizontally' $true
    Put $ps 'CenterVertically' $false
    # 4.1.5 подписи — в столбце B
    $sign = Sign $ws $total 2
    return @{ rows = $count; sign = $sign }
}

function Swift($ws) {
    [void](M (Row $ws 3) 'Delete')  # служебная строка АБС
    $last = LastRow $ws
    # в самом низу — одинокое число (номер страницы АБС): убрать
    $cols = LastCol $ws
    $cells = @(); foreach ($cell in (Filled (Rng $ws $last 1 $last $cols))) { $t = Text $cell; if ($t) { $cells += , @([int](G $cell 'Column'), $t) } }
    if ($cells.Count -eq 1 -and $cells[0][1] -match '^\d+$') { [void](M (G (Cell $ws $last $cells[0][0]) 'MergeArea') 'ClearContents'); $last = LastRow $ws }
    [void](M (G (G $ws 'Cells') 'EntireColumn') 'AutoFit')
    $send = FindWhole $ws 'Отправитель'
    # сумма в строках «Количество: … Сумма: …» — узкая объединённая ячейка внутри столбцов «Отправителя»: FixHashes
    # расширял её столбец, и между «Отправителем» и «Моб номер» была пустота (заказчик 21.10.2026). Ячейку суммы
    # продлеваем вправо до конца «Отправителя» (там пусто) — места хватает без расширения столбцов
    if ($null -ne $send) {
        $area = G $send 'MergeArea'
        $end = [int](G $area 'Column') + [int](G (G $area 'Columns') 'Count') - 1
        foreach ($label in (Filled (Rng $ws 1 1 $last ($end - 1)))) {
            if ((Text $label) -notlike 'Сумма:*') { continue }
            $r = [int](G $label 'Row')
            $la = G $label 'MergeArea'
            $sum = Cell $ws $r ([int](G $la 'Column') + [int](G (G $la 'Columns') 'Count'))
            $sa = G $sum 'MergeArea'
            $from = [int](G $sa 'Column')
            $to = $from + [int](G (G $sa 'Columns') 'Count') - 1
            if ($null -eq (G $sum 'Value2') -or $to -ge $end) { continue }
            $busy = $false
            foreach ($cell in (Filled (Rng $ws $r ($to + 1) $r $end))) { if (Text $cell) { $busy = $true } }
            if ($busy) { continue }
            [void](M $sa 'UnMerge')
            $wide = Rng $ws $r $from $r $end
            [void](M $wide 'Merge')
            Put $wide 'HorizontalAlignment' (-4131)  # xlLeft: сумма остаётся рядом с «Сумма:»
        }
    }
    FixHashes $ws
    # «Получатель» — переносить по словам, как «Отправитель» (ширина — как у столбцов отправителя): лист уже, шрифт крупнее
    $recv = FindWhole $ws 'Получатель'
    if ($null -ne $recv -and $null -ne $send) {
        $area = G $send 'MergeArea'
        $first = [int](G $area 'Column')
        [double]$w = 0
        for ($i = 0; $i -lt [int](G (G $area 'Columns') 'Count'); $i++) { $w += [double](G (Col $ws ($first + $i)) 'ColumnWidth') }
        $rc = [int](G $recv 'Column')
        $top = [int](G $recv 'Row') + 1
        Put (Col $ws $rc) 'ColumnWidth' ([double][Math]::Min(255.0, [Math]::Max($w, 12.0)))
        foreach ($cell in (Filled (Rng $ws $top $rc ([Math]::Max($last, $top)) $rc))) {
            if (-not (Text $cell)) { continue }
            $row = Row $ws ([int](G $cell 'Row'))
            $h = [double](G $row 'RowHeight')
            Put $cell 'WrapText' $true
            [void](M $row 'AutoFit')  # объединённые ячейки отправителя автовысота не видит — высоту не уменьшаем
            if ([double](G $row 'RowHeight') -lt $h) { Put $row 'RowHeight' $h }
        }
    }
    Setup $ws $false
    # подписи — под последней строкой («Количество: … Сумма: …»), в столбце «Сумма:»
    $col = 2
    foreach ($cell in (Filled (Rng $ws $last 1 $last $cols))) { if ((Text $cell) -like 'Сумм*') { $col = [int](G $cell 'Column'); break } }
    $sign = Sign $ws $last $col
    return @{ sign = $sign }
}

# Ордер по переоценке: из подписей оставить только «Исполнитель» (заказчик 21.10.2026)
function Reval($ws) {
    $hit = FindCell $ws 'Контролер'
    if ($null -ne $hit) {
        $last = LastRow $ws
        [void](M (GA $ws 'Range' @((Row $ws ([int](G $hit 'Row'))), (Row $ws $last))) 'Delete')
    }
    Setup $ws ((G (G $ws 'PageSetup') 'Orientation') -eq 2)
    return @{}
}

function Account($ws) {
    $hit = FindCell $ws 'Дата печати'
    if ($null -ne $hit) { [void](M (G $hit 'MergeArea') 'ClearContents') }
    $last = LastRow $ws
    # длинное «Назначение платежа» (последний столбец) Excel печатает целиком правее таблицы — и вписывание
    # по ширине делает всё мелким; переносим текст по словам внутри столбца
    $cols = LastCol $ws
    Put (Rng $ws 5 $cols $last $cols) 'WrapText' $true
    [void](M (G (Rng $ws 5 1 $last $cols) 'Rows') 'AutoFit')
    Put (G $ws 'PageSetup') 'PrintArea' (G (Rng $ws 1 1 ($last + 6) $cols) 'Address')
    Setup $ws $false
    # подписи — в столбце «Корреспондент»
    $head = FindWhole $ws 'Корреспондент'
    $sign = Sign $ws $last $(if ($null -ne $head) { [int](G $head 'Column') } else { 1 })
    return @{ sign = $sign }
}

# Неактивированный Office 2013 (GO-OKA, 02.11.2026): через 3–6 с после запуска Excel выходит «Мастер активации», и пока
# он открыт, Excel занят: Open отдаёт книгу без листов, а обычный вызов PowerShell ($excel.Workbooks.Open) после такого
# отказа до конца запуска пишет «нет метода Open» — все отчёты пачки шли с ошибкой по ~30 с каждый. Открываем через
# InvokeMember (его отказ не запоминается) и ждём, пока книга откроется с листами (окно закрывает приложение)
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

$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$mine = @()
try {
    $excel = New-Object -ComObject Excel.Application
    $mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Where-Object { $before -notcontains $_ })
    Put $excel 'Visible' $false
    Put $excel 'DisplayAlerts' $false
    Put $excel 'AutomationSecurity' 3 # msoAutomationSecurityForceDisable
    foreach ($item in @($items)) {
        # окно активации посреди работы с книгой — сбой вызова: книгу открываем заново; уже сохранённую не правим
        # второй раз, только сохраняем в PDF
        $edited = $null
        foreach ($attempt in 1..3) {
            $book = $null
            try {
                $book = OpenBook $item.src
                $ws = GA (G $book 'Worksheets') 'Item' @(1)
                if ($null -eq $edited) {
                    switch ($item.kind) {
                        'cg' { $info = Cg $ws $item.day }
                        'swift' { $info = Swift $ws }
                        'account' { $info = Account $ws }
                        'reval' { $info = Reval $ws }
                        default {  # ордер: «в высоту» оставляем, как подобрал memorial_order_xls.ps1 (подписи без лишнего листа)
                            $zoom = G (G $ws 'PageSetup') 'Zoom'
                            Setup $ws ((G (G $ws 'PageSetup') 'Orientation') -eq 2)
                            if ($zoom -isnot [bool]) { Put (G $ws 'PageSetup') 'Zoom' $zoom }  # ужатый ордер — масштаб числом
                            $info = @{}
                        }
                    }
                    [void](M $book 'Save')
                    $edited = $info
                }
                $info = $edited
                [void](M $ws 'ExportAsFixedFormat' @(0, $item.pdf, 0, $false, $false))  # xlTypePDF, стандартное качество
                $info.src = $item.src; $info.pages = Pages $ws; $info.ok = $true
            } catch {
                $info = @{ src = $item.src; ok = $false; error = $_.Exception.Message + " (строка " + $_.InvocationInfo.ScriptLineNumber + ")" }
            } finally {
                try { if ($null -ne $book) { [void](M $book 'Close' @($false)) } } catch { }
            }
            if ($info.ok) { break }
            Start-Sleep -Seconds 2
        }
        $info.id = $item.id
        # русские буквы — как \uXXXX: на GO-OKA вывод шёл в кодировке консоли, и ошибка читалась «����»
        'JSON ' + [regex]::Replace((ConvertTo-Json $info -Compress), '[^\x00-\x7F]', { param($m) '\u{0:x4}' -f [int][char]$m.Value })
    }
} finally {
    # 02.11.2026 (03): «Исключение при вызове Quit … 0x800AC472» — Excel занят окном (активация Office), а отчёты уже
    # готовы; ждём, пока окно закроется, и не считаем это ошибкой
    if ($null -ne $excel) { foreach ($i in 1..10) { try { [void](M $excel 'Quit'); break } catch { Start-Sleep -Milliseconds 500 } } }
    $excel = $null
    # на GO-OKA Excel после Quit оставался висеть (за день — 5 процессов): свой, без окна, снимаем. До сборки мусора:
    # после окна активации освобождение объектов Excel (WaitForPendingFinalizers) ждало его 100 с — пачка шла 3 минуты
    $alive = { @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $mine -contains $_.Id }) }
    foreach ($i in 1..6) { if (-not (& $alive)) { break }; Start-Sleep -Milliseconds 500 }
    foreach ($p in (& $alive)) { if ($p.MainWindowHandle -eq 0) { try { Stop-Process -Id $p.Id -Force } catch { } } }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
