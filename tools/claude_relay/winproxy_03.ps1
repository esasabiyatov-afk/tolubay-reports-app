# Прокси Windows (пользователь) = туннель 127.0.0.1:8080. Зачем: Windows при проверке сертификата сайта
# (список корней, CRL Касперского) ходит в интернет сама, мимо туннеля, и ждёт до 30 с на каждый новый сайт.
# Системные службы (обновления Windows, Касперский) этими настройками не пользуются. Своя сеть — напрямую.
# Убрать: winproxy_03.ps1 off
$key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings'
if ($args[0] -eq 'off') {
  Set-ItemProperty $key ProxyEnable 0
} else {
  Set-ItemProperty $key ProxyServer '127.0.0.1:8080'
  Set-ItemProperty $key ProxyOverride '<local>;127.*;10.*;172.*;192.168.*;*.tolubay.kg;*.local'
  Set-ItemProperty $key ProxyEnable 1
}
Add-Type -Namespace W -Name I -MemberDefinition '[DllImport("wininet.dll")] public static extern bool InternetSetOption(IntPtr h, int o, IntPtr b, int l);'
[void][W.I]::InternetSetOption([IntPtr]::Zero, 39, [IntPtr]::Zero, 0)  # SETTINGS_CHANGED
[void][W.I]::InternetSetOption([IntPtr]::Zero, 37, [IntPtr]::Zero, 0)  # REFRESH
$k = Get-ItemProperty $key
"прокси Windows: enable=$($k.ProxyEnable) $($k.ProxyServer) мимо: $($k.ProxyOverride)"
