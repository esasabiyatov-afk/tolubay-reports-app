# Запуск окна чата с запасным вариантом. Этот файл менять как можно реже.
# Открывает новое окно (chat.ps1). Если оно не открылось из-за ошибки — открывает последнее рабочее
# (chat-stable.ps1) и пишет, что сломалось, чтобы можно было попросить Claude починить.
# Новое окно открылось и проработало — оно само становится запасным.
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$new = Join-Path $root 'chat.ps1'
$stable = Join-Path $root 'chat-stable.ps1'
$global:ChatShownOk = $false
$global:ChatBroken = ''
$err = ''
try {
    & $new
} catch {
    $err = $_.ToString()
}
if ($global:ChatShownOk) {
    # новое окно работало — сделать его запасным (если отличается)
    try {
        if (-not (Test-Path $stable) -or ((Get-FileHash $new).Hash -ne (Get-FileHash $stable).Hash)) { Copy-Item $new $stable -Force }
    } catch {}
    return
}
# окно так и не появилось — значит, сломалось (даже если ошибка была «мягкой»)
if (-not $err) { $err = if ($Error.Count) { $Error[0].ToString() } else { 'окно не появилось' } }
if (-not (Test-Path $stable)) {
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show("Окно чата не открылось:`r`n$err") | Out-Null
    return
}
$global:ChatBroken = "Новое окно чата не открылось — открыто последнее рабочее. Ошибка: $err`r`n" +
    "Напишите Claude: «почини окно чата» — он исправит chat.ps1, а вы потом переоткроете CHAT.bat."
& $stable
