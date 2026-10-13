# Письмо в Outlook этого ПК: Кому, тема, текст, вложения — из JSON. Письмо только открывается (Display),
# отправляет человек сам кнопкой «Отправить». Ничего не отправляет само.
param([Parameter(Mandatory = $true)][string]$Spec)
$ErrorActionPreference = 'Stop'
$data = [IO.File]::ReadAllText($Spec, [Text.Encoding]::UTF8) | ConvertFrom-Json
try {
    $outlook = New-Object -ComObject Outlook.Application
} catch {
    Write-Output 'NO_OUTLOOK'
    exit 2
}
$mail = $outlook.CreateItem(0)
$mail.To = [string]$data.to
$mail.Subject = [string]$data.subject
$mail.Body = [string]$data.body
foreach ($file in $data.files) {
    [void]$mail.Attachments.Add([string]$file)
}
$mail.Display($false)
Write-Output ('OK ' + $mail.Attachments.Count)
