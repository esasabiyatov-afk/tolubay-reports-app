# Подпись отчётов Нацбанка ключом с флешки (eToken/JaCarta) через Windows — вызывает nbkr_sign.py.
# mode=cert: сертификат и цепочка (без пароля). mode=sign: подписать список байтов RSA-SHA256;
# пароль флешки спрашивает окно драйвера — один раз на весь список. -Pfx — только для проверки на тестовом ключе.
param([string]$Request, [string]$Answer, [string]$Pfx = '')
$ErrorActionPreference = 'Stop'

function Save($obj) { [IO.File]::WriteAllText($Answer, ($obj | ConvertTo-Json -Depth 4 -Compress), (New-Object Text.UTF8Encoding $false)) }

function Find-Cert($name) {
    if ($Pfx) {
        return New-Object Security.Cryptography.X509Certificates.X509Certificate2($Pfx, '', 'Exportable')
    }
    $store = New-Object Security.Cryptography.X509Certificates.X509Store('My', 'CurrentUser')
    $store.Open('ReadOnly')
    try {
        $now = Get-Date
        $found = @($store.Certificates | Where-Object {
            $_.GetNameInfo('SimpleName', $false) -eq $name -and $_.HasPrivateKey -and $_.NotBefore -le $now -and $_.NotAfter -ge $now
        } | Sort-Object NotAfter -Descending)
    } finally { $store.Close() }
    if (-not $found) { throw "Не найден сертификат $name с ключом. Вставьте флешку (eToken) и повторите." }
    return $found[0]
}

function Open-Key($cert) {
    # Пароль флешки из .env (NBKR_TOKEN_PIN): окно eToken не появляется. Без него — спросит окно драйвера.
    # Неверный пароль — ошибка сразу, без повторов (несколько неверных попыток блокируют флешку).
    $key = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
    $pin = $env:NBKR_TOKEN_PIN
    if (-not $pin -or $Pfx) { return $key }
    if ($key -is [Security.Cryptography.RSACng]) {
        $bytes = [Text.Encoding]::Unicode.GetBytes($pin + [char]0)
        $key.Key.SetProperty((New-Object Security.Cryptography.CngProperty('SmartCardPin', $bytes, [Security.Cryptography.CngPropertyOptions]::None)))
        return $key
    }
    $info = $key.CspKeyContainerInfo
    $csp = New-Object Security.Cryptography.CspParameters($info.ProviderType, $info.ProviderName, $info.KeyContainerName)
    $csp.KeyNumber = [int]$info.KeyNumber
    $csp.Flags = [Security.Cryptography.CspProviderFlags]::UseExistingKey -bor [Security.Cryptography.CspProviderFlags]::NoPrompt
    $secure = New-Object Security.SecureString
    foreach ($ch in $pin.ToCharArray()) { $secure.AppendChar($ch) }
    $csp.KeyPassword = $secure
    return New-Object Security.Cryptography.RSACryptoServiceProvider($csp)
}

function Sign-Bytes($key, [byte[]]$data) {
    # Без повторов: ошибка (в т.ч. неверный пароль) останавливает подпись всех файлов
    return $key.SignData($data, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
}

try {
    $req = Get-Content -LiteralPath $Request -Raw -Encoding UTF8 | ConvertFrom-Json
    $cert = Find-Cert $req.name
    if ($req.mode -eq 'cert') {
        $chain = New-Object Security.Cryptography.X509Certificates.X509Chain
        $chain.ChainPolicy.RevocationMode = 'NoCheck'
        $chain.ChainPolicy.VerificationFlags = 'AllFlags'
        [void]$chain.Build($cert)
        $extra = @($chain.ChainElements | Select-Object -Skip 1 | ForEach-Object { [Convert]::ToBase64String($_.Certificate.RawData) })
        Save @{ cert = [Convert]::ToBase64String($cert.RawData); issuer = $cert.Issuer; serial = $cert.SerialNumber; subject = $cert.Subject; chain = $extra }
    } elseif ($req.mode -eq 'sign') {
        try {
            $key = Open-Key $cert
            $out = @(foreach ($item in $req.data) { [Convert]::ToBase64String((Sign-Bytes $key ([Convert]::FromBase64String($item)))) })
        } catch {
            if ($env:NBKR_TOKEN_PIN -and -not $Pfx) { throw "Подпись не выполнена — проверьте пароль флешки в .env (NBKR_TOKEN_PIN). Повторно не пробую, чтобы флешка не заблокировалась. ($($_.Exception.Message))" }
            throw
        }
        Save @{ signatures = $out }
    } else { throw "Неизвестный режим $($req.mode)" }
} catch {
    Save @{ error = $_.Exception.Message }
}
