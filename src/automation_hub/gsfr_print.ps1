# Печать ворда ответа ГСФР через Word (на 03 .docx по умолчанию открывает OpenOffice — вёрстка может поехать).
# Свой экземпляр Word, только чтение; закрываем лишь свой документ, Word — только если в нём больше ничего не открыто.
param([Parameter(Mandatory = $true)][string]$Path)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.Options.PrintBackground = $false
    $doc = $word.Documents.Open($Path, $false, $true)
    try { $doc.PrintOut() } finally { $doc.Close([ref]0) }  # PowerShell 4 (03) требует [ref]
} finally {
    if ($word.Documents.Count -eq 0) { $word.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
