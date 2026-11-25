# «Почта» (docs/mail.md): помощник на TOL-GO-RKO-1 у открытого Outlook. Обмен с 03 — только через папку mailbridge (М5).
# Раз в минуту: заголовки «Входящих» и «Отправленных» за 30 дней → список.json (М1, М7); сами письма не трогает.
# запросы\<id>.json: open — письмо с вложениями в письма\<ключ>\ (М2), отметку «прочитано» не меняет (М4);
#                   send — письмо из Outlook с ubuio@ (М3), ход — в ответы\<id>.json (М9).
# Outlook закрыт — сам не запускает, пишет это в TOL.json. Старше 7 дней в письма\, запросы\, ответы\ — удаляет (М8).
# Один экземпляр; изменился этот файл — запускает новую версию себя и выходит.
param([string]$Bridge = 'R:\Банк\Управление бухгалтерского учета и отчетности\Операционный отдел\ESEN\mailbridge',
      [switch]$Once)  # -Once: один проход и выход (проверка)
$ErrorActionPreference = 'Stop'
$mutex = New-Object Threading.Mutex($false, 'Local\TolubayMailBridge')
if (-not $mutex.WaitOne(0)) { exit 0 }
$me = $MyInvocation.MyCommand.Path
$myTime = (Get-Item $me).LastWriteTimeUtc
$utf8 = New-Object Text.UTF8Encoding($false)
$days = 30
$cidProp = 'http://schemas.microsoft.com/mapi/proptag/0x3712001F'
$hideProp = 'http://schemas.microsoft.com/mapi/proptag/0x7FFE000B'
$idProp = 'TolubayMailId'
$idDasl = 'http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/TolubayMailId/0x0000001F'
$hasAttProp = 'http://schemas.microsoft.com/mapi/proptag/0x0E1B000B'
$lastList = ''
$lastListAt = [datetime]::MinValue
$lastClean = [datetime]::MinValue

function Log($text) {
    try { [IO.File]::AppendAllText((Join-Path $Bridge 'TOL.log'), ('{0:dd.MM.yyyy HH:mm:ss} {1}' -f (Get-Date), $text) + "`r`n", $utf8) } catch {}
}

function Save-Json($path, $data) {
    $tmp = $path + '.tmp'
    [IO.File]::WriteAllText($tmp, (ConvertTo-Json $data -Depth 6 -Compress), $utf8)
    for ($i = 0; $i -lt 10; $i++) {
        try {
            if (Test-Path -LiteralPath $path) { [IO.File]::Delete($path) }
            [IO.File]::Move($tmp, $path)
            return
        } catch { Start-Sleep -Milliseconds 300 }
    }
}

function Read-Json($path) {
    try { return [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { return $null }
}

function Key($entry) {
    $sha = [Security.Cryptography.SHA1]::Create()
    $bytes = $sha.ComputeHash([Text.Encoding]::ASCII.GetBytes([string]$entry))
    return (-join ($bytes[0..7] | ForEach-Object { $_.ToString('x2') }))
}

function Safe-Name($name) {
    $n = ([string]$name) -replace '[\\/:*?"<>|\x00-\x1f]', '_'
    $n = $n.Trim().TrimEnd('.')
    if (-not $n) { $n = 'файл' }
    if ($n.Length -gt 120) { $n = $n.Substring(0, 80) + '…' + $n.Substring($n.Length - 30) }
    return $n
}

function Is-Inline($att) {
    try { if ($att.PropertyAccessor.GetProperty($hideProp)) { return $true } } catch {}
    return $false
}

function Folder-Rows($folder, $sent) {
    # «таблица» Outlook — все заголовки за раз (перебор писем по одному — 0,4 с на письмо)
    $rows = New-Object Collections.ArrayList
    $since = (Get-Date).AddDays(-$days).ToUniversalTime().ToString('yyyy-MM-dd HH:mm')
    $field = if ($sent) { 'urn:schemas:httpmail:date' } else { 'urn:schemas:httpmail:datereceived' }
    $tb = $folder.GetTable("@SQL=""$field"" >= '$since'")
    $tb.Columns.RemoveAll()
    foreach ($c in 'EntryID', 'Subject', 'SenderName', 'SenderEmailAddress', 'To', 'ReceivedTime', 'SentOn', 'UnRead', $hasAttProp) { [void]$tb.Columns.Add($c) }
    $tb.Sort($(if ($sent) { '[SentOn]' } else { '[ReceivedTime]' }), $true)
    while (-not $tb.EndOfTable) {
        $a = $tb.GetArray(500)
        for ($i = 0; $i -lt $a.GetLength(0); $i++) {
            $when = if ($sent) { $a[$i, 6] } else { $a[$i, 5] }
            if (-not ($when -is [datetime])) { $when = $a[$i, 5] }
            $entry = [string]$a[$i, 0]
            $day = if ($when -is [datetime]) { $when.ToString('yyyy-MM-dd HH:mm') } else { '' }
            $subj = [string]$a[$i, 1]; $from = [string]$a[$i, 2]; $email = [string]$a[$i, 3]; $to = [string]$a[$i, 4]
            $unread = [bool]$a[$i, 7]; $att = [bool]$a[$i, 8]
            [void]$rows.Add([ordered]@{ id = $entry; key = (Key $entry); date = $day; from = $from; email = $email
                to = $to; subject = $subj; att = $att; unread = $unread })
        }
    }
    return , $rows
}
function Export-Mail($ns, $entry) {
    $item = $ns.GetItemFromID($entry)
    $key = Key $entry
    $dir = Join-Path (Join-Path $Bridge 'письма') $key
    if (Test-Path -LiteralPath (Join-Path $dir 'письмо.json')) { return $key }
    $was = [bool]$item.UnRead
    $tmp = $dir + '.tmp'
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force }
    New-Item -ItemType Directory -Path $tmp | Out-Null
    $files = New-Object Collections.ArrayList
    $html = ''
    try { $html = [string]$item.HTMLBody } catch {}
    $used = @{}
    $count = $item.Attachments.Count
    for ($i = 1; $i -le $count; $i++) {
        $att = $item.Attachments.Item($i)
        $name = Safe-Name $att.FileName
        $base = [IO.Path]::GetFileNameWithoutExtension($name); $ext = [IO.Path]::GetExtension($name); $n = 1
        while ($used[$name.ToLower()]) { $n++; $name = "$base ($n)$ext" }
        $used[$name.ToLower()] = 1
        $att.SaveAsFile((Join-Path $tmp $name))
        $cid = ''
        try { $cid = [string]$att.PropertyAccessor.GetProperty($cidProp) } catch {}
        $inline = (Is-Inline $att) -or ($cid -and $html.Contains('cid:' + $cid))
        if ($cid -and $html) { $html = $html.Replace('cid:' + $cid, [Uri]::EscapeDataString($name)) }
        [void]$files.Add([ordered]@{ name = $name; size = (Get-Item -LiteralPath (Join-Path $tmp $name)).Length; inline = [bool]$inline })
    }
    if (-not $html) {
        $text = [Net.WebUtility]::HtmlEncode([string]$item.Body)
        $html = '<html><head><meta charset="utf-8"></head><body><pre style="white-space:pre-wrap;font-family:Segoe UI,Arial">' + $text + '</pre></body></html>'
    }
    [IO.File]::WriteAllText((Join-Path $tmp 'письмо.html'), $html, $utf8)
    $sentOn = ''; $recv = ''
    try { $sentOn = $item.SentOn.ToString('yyyy-MM-dd HH:mm') } catch {}
    try { $recv = $item.ReceivedTime.ToString('yyyy-MM-dd HH:mm') } catch {}
    $meta = [ordered]@{ id = $entry; key = $key; subject = [string]$item.Subject; from = [string]$item.SenderName
        email = [string]$item.SenderEmailAddress; to = [string]$item.To; cc = [string]$item.CC; sent = $sentOn; received = $recv
        files = $files; exported = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') }
    Save-Json (Join-Path $tmp 'письмо.json') $meta
    if ([bool]$item.UnRead -ne $was) { $item.UnRead = $was; $item.Save() }   # М4: отметка как была
    if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
    Rename-Item -LiteralPath $tmp -NewName $key
    return $key
}

function Send-Mail($app, $ns, $id, $req) {
    $dir = Join-Path (Join-Path $Bridge 'запросы') $id
    $local = Join-Path $env:TEMP ('TolubayMail\' + $id)
    New-Item -ItemType Directory -Force -Path $local | Out-Null
    $mail = $app.CreateItem(0)
    $mail.To = [string]$req.to
    if ($req.cc) { $mail.CC = [string]$req.cc }
    $mail.Subject = [string]$req.subject
    $mail.Body = [string]$req.body
    foreach ($f in @($req.files)) {
        if (-not $f) { continue }
        $src = Join-Path $dir ([string]$f)
        $dst = Join-Path $local ([string]$f)
        Copy-Item -LiteralPath $src -Destination $dst -Force
        [void]$mail.Attachments.Add($dst)
    }
    $prop = $mail.UserProperties.Add($idProp, 1)
    $prop.Value = $id
    [void]$mail.Recipients.ResolveAll()
    $mail.Send()
    try { $ns.SendAndReceive($false) } catch {}
    Remove-Item -LiteralPath $local -Recurse -Force -ErrorAction SilentlyContinue
}

function Sent-Ids($ns) {
    # id писем с 03, уже лежащих в «Отправленных» (за 8 дней) → время отправки
    $found = @{}
    $since = (Get-Date).AddDays(-8).ToUniversalTime().ToString('yyyy-MM-dd HH:mm')
    $tb = $ns.GetDefaultFolder(5).GetTable("@SQL=""urn:schemas:httpmail:date"" >= '$since'")
    $tb.Columns.RemoveAll()
    foreach ($c in 'SentOn', $idDasl) { [void]$tb.Columns.Add($c) }
    while (-not $tb.EndOfTable) {
        $a = $tb.GetArray(500)
        for ($i = 0; $i -lt $a.GetLength(0); $i++) {
            if ($a[$i, 1]) { $found[[string]$a[$i, 1]] = ([datetime]$a[$i, 0]).ToString('yyyy-MM-dd HH:mm') }
        }
    }
    return $found
}
function Answer($id, $state, $extra) {
    $data = [ordered]@{ id = $id; state = $state; time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') }
    if ($extra) { foreach ($k in $extra.Keys) { $data[$k] = $extra[$k] } }
    Save-Json (Join-Path (Join-Path $Bridge 'ответы') ($id + '.json')) $data
}

function Clean {
    $log = Join-Path $Bridge 'TOL.log'
    if ((Test-Path -LiteralPath $log) -and (Get-Item -LiteralPath $log).Length -gt 1MB) { Move-Item -LiteralPath $log -Destination ($log + '.old') -Force }
    $old = (Get-Date).AddDays(-7)
    foreach ($sub in 'письма', 'запросы', 'ответы') {
        Get-ChildItem -LiteralPath (Join-Path $Bridge $sub) -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt $old } |
            ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

function Tick {
    foreach ($sub in 'письма', 'запросы', 'ответы') {
        $p = Join-Path $Bridge $sub
        if (-not (Test-Path -LiteralPath $p)) { New-Item -ItemType Directory -Path $p | Out-Null }
    }
    $pid0 = (Get-Process -Id $PID).SessionId
    $running = @(Get-Process OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $pid0 })
    if (-not $running) {
        Save-Json (Join-Path $Bridge 'TOL.json') ([ordered]@{ time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); pc = $env:COMPUTERNAME; outlook = $false; error = 'Outlook на TOL закрыт' })
        return
    }
    $app = New-Object -ComObject Outlook.Application
    $ns = $app.GetNamespace('MAPI')
    # задания с 03
    foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $Bridge 'запросы') -Filter '*.json' | Sort-Object LastWriteTime)) {
        $id = $f.BaseName
        if (Test-Path -LiteralPath (Join-Path (Join-Path $Bridge 'ответы') ($id + '.json'))) { continue }
        $req = Read-Json $f.FullName
        if (-not $req) { continue }
        try {
            if ($req.op -eq 'open') {
                $key = Export-Mail $ns ([string]$req.entry)
                Answer $id 'готово' @{ key = $key }
            } elseif ($req.op -eq 'send') {
                Answer $id 'в Исходящих Outlook' @{ queued = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') }
                Send-Mail $app $ns $id $req
                Log ('отправка ' + $id + ' → ' + $req.to)
            }
        } catch {
            Answer $id ('ошибка: ' + $_.Exception.Message) $null
            Log ('ошибка ' + $id + ': ' + $_.Exception.Message)
        }
    }
    # ход отправки: «в Исходящих Outlook» → «отправлено», когда письмо появилось в «Отправленных»
    $waiting = @(Get-ChildItem -LiteralPath (Join-Path $Bridge 'ответы') -Filter '*.json' | ForEach-Object { Read-Json $_.FullName } |
        Where-Object { $_ -and $_.state -eq 'в Исходящих Outlook' })
    if ($waiting) {
        try { $sent = Sent-Ids $ns } catch { $sent = @{}; Log ('«Отправленные» не прочитаны: ' + $_.Exception.Message) }
        foreach ($w in $waiting) {
            if ($sent[[string]$w.id]) { Answer $w.id 'отправлено' @{ sent = $sent[[string]$w.id] } }
        }
    }
    # список писем (М1, М7) — раз в минуту
    if (((Get-Date) - $lastListAt).TotalSeconds -ge 55) {
        $script:lastListAt = Get-Date
        $inbox = Folder-Rows $ns.GetDefaultFolder(6) $false
        $sentRows = Folder-Rows $ns.GetDefaultFolder(5) $true
        $outbox = 0
        try { $outbox = $ns.GetDefaultFolder(4).Items.Count } catch {}
        $body = ConvertTo-Json ([ordered]@{ inbox = $inbox; sent = $sentRows }) -Depth 4 -Compress
        if ($body -ne $script:lastList) {
            $script:lastList = $body
            [IO.File]::WriteAllText((Join-Path $Bridge 'список.json.tmp'), $body, $utf8)
            $dst = Join-Path $Bridge 'список.json'
            if (Test-Path -LiteralPath $dst) { [IO.File]::Delete($dst) }
            [IO.File]::Move((Join-Path $Bridge 'список.json.tmp'), $dst)
        }
        Save-Json (Join-Path $Bridge 'TOL.json') ([ordered]@{ time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); pc = $env:COMPUTERNAME
            outlook = $true; outbox = $outbox; list = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); error = '' })
    }
    if (((Get-Date) - $lastClean).TotalHours -ge 6) { $script:lastClean = Get-Date; Clean }
}

if ($Once) { Tick; exit 0 }
Log ('запуск ' + $me)
while ($true) {
    try { Tick } catch {
        Log ('сбой: ' + $_.Exception.Message)
        try { Save-Json (Join-Path $Bridge 'TOL.json') ([ordered]@{ time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); pc = $env:COMPUTERNAME; outlook = $false; error = $_.Exception.Message }) } catch {}
    }
    for ($s = 0; $s -lt 5; $s++) {
        Start-Sleep -Seconds 1
        if (Test-Path -LiteralPath (Join-Path $Bridge 'запросы')) {
            # новые задания — без ожидания минуты
            $new = @(Get-ChildItem -LiteralPath (Join-Path $Bridge 'запросы') -Filter '*.json' -ErrorAction SilentlyContinue |
                Where-Object { -not (Test-Path -LiteralPath (Join-Path (Join-Path $Bridge 'ответы') $_.Name)) })
            if ($new) { break }
        }
    }
    try {
        if ((Get-Item -LiteralPath $me).LastWriteTimeUtc -ne $myTime) {
            Log 'новая версия — перезапуск'
            $mutex.ReleaseMutex()
            Start-Process powershell.exe -WindowStyle Hidden -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $me + '"')
            exit 0
        }
    } catch {}
}
