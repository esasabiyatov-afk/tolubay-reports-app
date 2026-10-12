# Снимок окна Chrome (или всего экрана) на этом ПК. Никуда не отправляет — только пишет PNG в -Out.
# Примеры:
#   powershell -ExecutionPolicy Bypass -File tools\screen_peek.ps1 -Out C:\Temp\peek.png
#   ... -Full                 весь экран вместо окна Chrome
#   ... -Loop 2 -Count 30     30 кадров раз в 2 с (каждый кадр перезаписывает -Out)
param(
    [string]$Out = (Join-Path $env:TEMP 'screen_peek.png'),
    [switch]$Full,
    [int]$Loop = 0,
    [int]$Count = 1
)

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
Add-Type @'
using System;
using System.Runtime.InteropServices;
public class PeekWin {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
}
'@
[void][PeekWin]::SetProcessDPIAware()

function Get-ChromeRect {
    $p = Get-Process chrome -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowHandle -ne 0 } |
        Sort-Object { $_.MainWindowTitle.Length } -Descending | Select-Object -First 1
    if (-not $p) { return $null }
    $h = $p.MainWindowHandle
    if ([PeekWin]::IsIconic($h)) { [void][PeekWin]::ShowWindow($h, 9) }  # свернуто → восстановить
    $r = New-Object PeekWin+RECT
    [void][PeekWin]::GetWindowRect($h, [ref]$r)
    return $r
}

function Save-Shot {
    $x = 0; $y = 0
    $b = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $w = $b.Width; $hgt = $b.Height; $x = $b.X; $y = $b.Y
    if (-not $Full) {
        $r = Get-ChromeRect
        if ($r) {
            $x = [Math]::Max($r.L, $b.X); $y = [Math]::Max($r.T, $b.Y)
            $w = [Math]::Min($r.R, $b.Right) - $x; $hgt = [Math]::Min($r.B, $b.Bottom) - $y
        }
    }
    if ($w -lt 50 -or $hgt -lt 50) { $x = $b.X; $y = $b.Y; $w = $b.Width; $hgt = $b.Height }
    $bmp = New-Object System.Drawing.Bitmap $w, $hgt
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($x, $y, 0, 0, $bmp.Size)
    $g.Dispose()
    $tmp = "$Out.tmp.png"
    $bmp.Save($tmp, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
    Move-Item -Force $tmp $Out
    "$Out ($w x $hgt)"
}

$n = 0
do {
    Save-Shot
    $n++
    if ($Loop -gt 0 -and $n -lt $Count) { Start-Sleep -Seconds $Loop }
} while ($Loop -gt 0 -and $n -lt $Count)
