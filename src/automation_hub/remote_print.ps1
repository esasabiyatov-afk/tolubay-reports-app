# «Печать и скан» (docs/print-net.md): принтеры и сканеры этого ПК; скан одного листа со стекла (WIA, без окон).
param([Parameter(Mandatory = $true)][string]$Command, [string]$Device = '', [int]$Dpi = 200, [string]$Mode = 'gray',
      [int]$Bright = 0, [int]$Contrast = 0, [string]$Area = 'a4', [string]$Out = '')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
# ответ — одна строка JSON только из ASCII (\uXXXX): PowerShell 4 на Win 8.1 портит русский при выводе в программу
function Say($data) { [regex]::Replace((ConvertTo-Json -Compress -Depth 4 $data), '[^\x00-\x7F]', { '\u{0:x4}' -f [int][char]$args[0].Value }) }
trap { Say @{ error = $_.Exception.Message }; exit 1 }
$virtual = 'OneNote|XPS|Fax|PDF|Факс'

if ($Command -eq 'list') {
    $printers = @(Get-WmiObject Win32_Printer | Where-Object { $_.Name -notmatch $virtual } | ForEach-Object {
        @{ name = $_.Name; offline = [bool]$_.WorkOffline; default = [bool]$_.Default } })
    $scanners = @()
    try {
        $m = New-Object -ComObject WIA.DeviceManager
        foreach ($d in $m.DeviceInfos) { if ($d.Type -eq 1) { $scanners += @{ id = $d.DeviceID; name = ($d.Properties.Item('Name').Value -replace '^WIA ', '') } } }
    } catch {}
    Say @{ printers = $printers; scanners = $scanners }
    exit
}

if ($Command -eq 'scan') {
    $m = New-Object -ComObject WIA.DeviceManager
    $info = $m.DeviceInfos | Where-Object { $_.DeviceID -eq $Device } | Select-Object -First 1
    if (-not $info) { throw 'Сканер не найден (отключён?)' }
    $item = $info.Connect().Items.Item(1)
    function P($id) { foreach ($p in $item.Properties) { if ($p.PropertyID -eq $id) { return $p } } }
    function Fit($p, $v) { try { [Math]::Max($p.SubTypeMin, [Math]::Min($p.SubTypeMax, $v)) } catch { $v } }
    # порядок важен: режим, разрешение, потом размеры (их пределы зависят от разрешения)
    (P 6146).Value = @{ color = 1; gray = 2; bw = 4 }[$Mode]
    $h = P 6147; $h.Value = Fit $h $Dpi; $v = P 6148; $v.Value = Fit $v $Dpi
    foreach ($id in 6149, 6150) { (P $id).Value = 0 }
    $w = P 6151; $l = P 6152
    if ($Area -eq 'a4') { $w.Value = Fit $w ([int](8.27 * $Dpi)); $l.Value = Fit $l ([int](11.69 * $Dpi)) }
    else { $w.Value = $w.SubTypeMax; $l.Value = $l.SubTypeMax }
    foreach ($pair in @(@(6154, $Bright), @(6155, $Contrast))) {
        $p = P $pair[0]; if ($p) { $p.Value = Fit $p ([int]($pair[1] * 127 / 100)) } }
    $img = $item.Transfer('{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}')  # BMP: так отдаёт любой сканер
    $ip = New-Object -ComObject WIA.ImageProcess
    [void]$ip.Filters.Add($ip.FilterInfos.Item('Convert').FilterID)
    # ч/б — PNG (буквы чёткие, файл маленький), цвет и серый — JPEG 85
    $ip.Filters.Item(1).Properties.Item('FormatID').Value = $(if ($Mode -eq 'bw') { '{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}' } else { '{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}' })
    if ($Mode -ne 'bw') { $ip.Filters.Item(1).Properties.Item('Quality').Value = 85 }
    $img = $ip.Apply($img)
    if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out }
    $img.SaveFile($Out)
    Say @{ file = $Out; width = $img.Width; height = $img.Height; dpi = $h.Value }
    exit
}
throw "неизвестная команда $Command"
