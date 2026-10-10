# Печать готовых страниц (картинки 300 dpi) на принтер без Excel и без программы для PDF.
# Ориентация листа — по картинке; картинка вписывается в печатаемую область принтера.
param([Parameter(Mandatory = $true)][string]$List, [Parameter(Mandatory = $true)][string]$Printer, [string]$Title = 'Выписки',
      [string]$OutFile = '',  # OutFile — только для проверки: печать в файл (Microsoft Print to PDF)
      [int]$ActualDpi = 0)    # >0: реальный размер (100%, как «По умолчанию» в Chrome); картинка нарисована с этим dpi
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$files = @([IO.File]::ReadAllLines($List, [Text.Encoding]::UTF8) | Where-Object { $_ })  # @(): одна страница — тоже список, а не строка
$script:index = 0
$doc = New-Object System.Drawing.Printing.PrintDocument
$doc.DocumentName = $Title
if ($Printer) { $doc.PrinterSettings.PrinterName = $Printer }
if (-not $doc.PrinterSettings.IsValid) { throw "Принтер «$Printer» не найден" }
if ($OutFile) { $doc.PrinterSettings.PrintToFile = $true; $doc.PrinterSettings.PrintFileName = $OutFile }
$doc.add_QueryPageSettings({
    param($s, $e)
    $img = [System.Drawing.Image]::FromFile($files[$script:index])
    $e.PageSettings.Landscape = $img.Width -gt $img.Height
    $img.Dispose()
})
$doc.add_PrintPage({
    param($s, $e)
    $img = [System.Drawing.Image]::FromFile($files[$script:index])
    $area = $e.PageSettings.PrintableArea
    if ($e.PageSettings.Landscape) { $area = New-Object System.Drawing.RectangleF($area.Y, $area.X, $area.Height, $area.Width) }
    $e.Graphics.TranslateTransform(-$e.PageSettings.HardMarginX, -$e.PageSettings.HardMarginY)
    if ($ActualDpi -gt 0) {
        # 100%: координаты печати — в сотых дюйма от края листа; лист A4 рисуем один в один с угла листа
        $w = $img.Width * 100.0 / $ActualDpi; $h = $img.Height * 100.0 / $ActualDpi
        $e.Graphics.DrawImage($img, 0, 0, $w, $h)
    } else {
        $scale = [Math]::Min($area.Width / $img.Width, $area.Height / $img.Height)
        $w = $img.Width * $scale; $h = $img.Height * $scale
        $e.Graphics.DrawImage($img, $area.X + ($area.Width - $w) / 2, $area.Y, $w, $h)
    }
    $img.Dispose()
    $script:index++
    $e.HasMorePages = $script:index -lt $files.Count
})
$doc.Print()
'OK'
