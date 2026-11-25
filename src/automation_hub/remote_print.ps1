# «Печать и скан» (docs/print-net.md): принтеры и сканеры этого ПК; скан одного листа со стекла (WIA, без окон).
param([Parameter(Mandatory = $true)][string]$Command, [string]$Device = '', [int]$Dpi = 200, [string]$Mode = 'gray',
      [int]$Bright = 0, [int]$Contrast = 0, [string]$Area = 'a4', [string]$Out = '')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
# ответ — одна строка JSON только из ASCII (\uXXXX): PowerShell 4 на Win 8.1 портит русский при выводе в программу
function Say($data) { [regex]::Replace((ConvertTo-Json -Compress -Depth 4 $data), '[^\x00-\x7F]', { '\u{0:x4}' -f [int][char]$args[0].Value }) }
trap { Say @{ error = $_.Exception.Message }; exit 1 }
$virtual = 'OneNote|XPS|Fax|PDF|Факс|другой ПК'
$vname = 'Печать на другой ПК'

if ($Command -eq 'install') {  # П11: свой принтер «Печать на другой ПК» — XPS в файл $Out, без окна «Сохранить»
    $p = Get-WmiObject Win32_Printer | Where-Object { $_.Name -eq $vname } | Select-Object -First 1
    if ($p -and $p.PortName -eq $Out) { Say @{ ok = 1; state = 'есть' }; exit }
    if (-not (Get-PrinterPort | Where-Object { $_.Name -eq $Out })) { Add-PrinterPort -Name $Out }
    if ($p) { Set-Printer -Name $vname -PortName $Out; Say @{ ok = 1; state = 'порт' }; exit }
    $drv = Get-PrinterDriver | Where-Object { $_.Name -like 'Microsoft XPS Document Writer*' } | Sort-Object Name -Descending | Select-Object -First 1
    if (-not $drv) { throw 'нет драйвера Microsoft XPS Document Writer' }
    Add-Printer -Name $vname -DriverName $drv.Name -PortName $Out
    Say @{ ok = 1; state = 'добавлен' }
    exit
}

if ($Command -eq 'pick') {  # П12: окно поверх всех: куда печатать документ ($Device — JSON с ПК и принтерами, ответ — в $Out)
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    $in = Get-Content -LiteralPath $Device -Encoding UTF8 -Raw | ConvertFrom-Json
    $f = New-Object Windows.Forms.Form
    $f.Text = 'Печать на другой ПК'; $f.TopMost = $true; $f.StartPosition = 'CenterScreen'
    $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.Font = New-Object Drawing.Font('Segoe UI', 10); $f.ClientSize = New-Object Drawing.Size(520, 330)
    $l = New-Object Windows.Forms.Label; $l.Location = '12,10'; $l.Size = '496,40'; $l.Text = "Документ: $($in.title)"
    $f.Controls.Add($l)
    $list = New-Object Windows.Forms.ListBox; $list.Location = '12,55'; $list.Size = '496,200'
    $items = @()
    foreach ($pc in $in.pcs) { foreach ($pr in $pc.printers) {
        $items += , @($pc.pc, $pr.name)
        [void]$list.Items.Add("$($pc.pc) — $($pr.name)" + $(if ($pr.offline) { '  (принтер отключён)' } else { '' })) } }
    $f.Controls.Add($list)
    $cl = New-Object Windows.Forms.Label; $cl.Location = '12,270'; $cl.Size = '60,24'; $cl.Text = 'Копий:'; $f.Controls.Add($cl)
    $n = New-Object Windows.Forms.NumericUpDown; $n.Location = '75,268'; $n.Size = '60,24'; $n.Minimum = 1; $n.Maximum = 20; $n.Value = 1
    $f.Controls.Add($n)
    $ok = New-Object Windows.Forms.Button; $ok.Location = '268,264'; $ok.Size = '120,32'; $ok.Text = 'Печатать'
    $no = New-Object Windows.Forms.Button; $no.Location = '396,264'; $no.Size = '112,32'; $no.Text = 'Отмена'
    $f.Controls.Add($ok); $f.Controls.Add($no); $f.AcceptButton = $ok; $f.CancelButton = $no
    $hint = New-Object Windows.Forms.Label; $hint.Location = '12,302'; $hint.Size = '496,24'; $hint.ForeColor = 'DimGray'
    $hint.Text = '«Отмена» — документ подождёт на вкладке «Печать и скан»'; $f.Controls.Add($hint)
    if (-not $items.Count) {
        $list.Items.Add('Нет ПК на связи (нигде не открыта «Толубай отчёты»)'); $list.Enabled = $false; $ok.Enabled = $false
    } else {
        $list.SelectedIndex = 0
        for ($i = 0; $i -lt $items.Count; $i++) { if ($items[$i][0] -eq $in.last.pc -and $items[$i][1] -eq $in.last.printer) { $list.SelectedIndex = $i } }
    }
    $script:res = @{ action = 'cancel' }
    $ok.Add_Click({ if ($list.SelectedIndex -ge 0) { $it = $items[$list.SelectedIndex]
        $script:res = @{ action = 'print'; pc = $it[0]; printer = $it[1]; copies = [int]$n.Value }; $f.Close() } })
    $no.Add_Click({ $f.Close() })
    $list.Add_DoubleClick({ $ok.PerformClick() })
    $f.Add_Shown({ $f.Activate() })
    [void]$f.ShowDialog()
    [IO.File]::WriteAllText($Out, (ConvertTo-Json -Compress $script:res), [Text.Encoding]::UTF8)
    Say @{ ok = 1 }
    exit
}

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
