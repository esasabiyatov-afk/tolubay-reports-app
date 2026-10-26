# Старая АБС (ОДБ, MS SQL 192.168.0.50, данные 2000 - сентябрь 2019): поиск лиц для запросов ГСФР. ТОЛЬКО ЧТЕНИЕ.
# Вход: -In <json> {"people":[{"inn","fio","org"}]}, логин/пароль — в переменных окружения OD_LOGIN/OD_PASSWORD.
# Выход: -Out <json> {"people":[{"hits":[...]}]}. Учётка старой АБС — с правами администратора, поэтому здесь только
# заранее написанные SELECT с параметрами, каждый внутри транзакции, которая всегда откатывается.
param([string]$In, [string]$Out)
$ErrorActionPreference = 'Stop'
$enc = New-Object System.Text.UTF8Encoding $false
function J($s) {  # строка для JSON (PS4: ConvertTo-Json есть, но ломает кириллицу в старых сборках — пишем сами)
  if ($s -eq $null) { return 'null' }
  $b = New-Object System.Text.StringBuilder '"'
  foreach ($ch in ([string]$s).ToCharArray()) {
    $c = [int]$ch
    if ($ch -eq '"') { [void]$b.Append('\"') } elseif ($ch -eq '\') { [void]$b.Append('\\') }
    elseif ($c -lt 32) { [void]$b.Append(('\u{0:x4}' -f $c)) } else { [void]$b.Append($ch) }
  }
  [void]$b.Append('"'); $b.ToString()
}
function D($v) { if ($v -is [DateTime]) { if ($v.Year -le 1900) { return '' } return $v.ToString('dd.MM.yyyy') } return ([string]$v).Trim() }

Add-Type -AssemblyName System.Web.Extensions
$data = (New-Object System.Web.Script.Serialization.JavaScriptSerializer).DeserializeObject([IO.File]::ReadAllText($In, $enc))
# база, подпись, вид, клиенты, счета, документы, плательщики без счёта. bank_new_tol1 — общая база всех филиалов
# 2000…02.09.2019 (ОДБ работала до сентября 2019); остальные опердни — копии по филиалам до апреля 2014, вклады — до 09.2019.
$DBS = @(
  @('bank_new_tol1', 'общая база 2000–09.2019', 'od', 'bankadm.klient', 'bankadm.dbmaslc', 'bankadm.dokod', 'klient_plat_fio'),
  @('od', 'ГО', 'od', 'bankadm.klient1', 'bankadm.dbmaslc1', 'bankadm.dokod1', 'klient_plat_fio'),
  @('bfod', 'БФ', 'od', 'bankadm.klient1', 'bankadm.dbmaslc1', 'bankadm.dokod1', 'klient_plat_fio'),
  @('bfod1', 'БФ', 'od', 'bankadm.klient1', 'bankadm.dbmaslc1', 'bankadm.dokod1', 'klient_plat_fio'),
  @('ftzod', 'ФТЗ', 'od', 'bankadm.klient1', 'bankadm.dbmaslc1', 'bankadm.dokod1', 'klient_plat_fio'),
  @('sk1od_', 'сберкасса 1', 'od', 'bankadm.klient', 'bankadm.dbmaslc', 'bankadm.dokod', 'klient_plat_fio'),
  @('sk3od_', 'сберкасса 3', 'od', 'bankadm.klient', 'bankadm.dbmaslc', 'bankadm.dokod', 'klient_plat_fio'),
  @('vkl', 'вклады ГО', 'vkl', 'vkladm.klient1', 'vkladm.dbmaslc', 'vkladm.dokvkl', ''),
  @('bfvkl', 'вклады БФ', 'vkl', 'vkladm.klient1', 'vkladm.dbmaslc', 'vkladm.dokvkl', ''),
  @('ftzvkl', 'вклады ФТЗ', 'vkl', 'vkladm.klient1', 'vkladm.dbmaslc', 'vkladm.dokvkl', ''),
  @('sk1vkl', 'вклады сберкассы 1', 'vkl', 'vkladm.klient1', 'vkladm.dbmaslc', 'vkladm.dokvkl', ''),
  @('sk3vkl', 'вклады сберкассы 3', 'vkl', 'vkladm.klient1', 'vkladm.dbmaslc', 'vkladm.dokvkl', '')
)

$cs = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
$cs['Data Source'] = '192.168.0.50'; $cs['Initial Catalog'] = 'od'; $cs['User ID'] = $env:OD_LOGIN; $cs['Password'] = $env:OD_PASSWORD
$cs['Connect Timeout'] = 15; $cs['Application Name'] = 'tolubay-gsfr-readonly'
$con = New-Object System.Data.SqlClient.SqlConnection $cs.ConnectionString
try { $con.Open() } catch {
  $m = $_.Exception.Message; if ($_.Exception.InnerException) { $m = $_.Exception.InnerException.Message }
  [IO.File]::WriteAllText($Out, '{"error":' + (J ('Старая АБС: ' + $m)) + '}', $enc); exit 0
}
$tr = $con.BeginTransaction()
function Q([string]$sql, $params) {
  if ($sql -match '(?i)\b(insert|update|delete|drop|alter|create|exec|execute|merge|truncate|grant|into)\b') { throw 'only SELECT' }
  $cmd = $con.CreateCommand(); $cmd.Transaction = $tr; $cmd.CommandText = $sql; $cmd.CommandTimeout = 120
  foreach ($k in $params.Keys) { [void]$cmd.Parameters.AddWithValue($k, [string]$params[$k]) }
  $r = $cmd.ExecuteReader(); $rows = New-Object System.Collections.ArrayList
  try { while ($r.Read()) { $row = @(); for ($i = 0; $i -lt $r.FieldCount; $i++) { $row += , $r.GetValue($i) }; [void]$rows.Add($row) } } finally { $r.Close() }
  return , $rows
}

$outPeople = New-Object System.Collections.ArrayList
$warn = New-Object System.Collections.ArrayList
$accByDb = @{}
$birthCol = @{}
foreach ($d in $DBS) {  # есть ли в базе колонка даты рождения (в старых копиях может не быть)
  try { $birthCol[$d[0]] = [bool]((Q "SELECT COL_LENGTH('$($d[0]).$($d[3])','_fdr')" @{})[0][0] -isnot [DBNull]) } catch { $birthCol[$d[0]] = $false }
}
foreach ($p in $data['people']) {
  $inn = ([string]$p['inn']).Trim(); $fio = ([string]$p['fio']).Trim(); $org = ([string]$p['org']).Trim()
  $hits = New-Object System.Collections.ArrayList; $seen = @{}
  foreach ($d in $DBS) {
    $db = $d[0]; $label = $d[1]
    try {
      if ($d[2] -eq 'vkl') {  # вклады физлиц: только ФИО (ИНН в этой базе нет), год рождения — KL_GR
        if (-not $fio) { continue }
        $rows = Q "SELECT TOP 30 KL_KOD, KL_FIO, KL_GR FROM $db.$($d[3]) WHERE REPLACE(REPLACE(LTRIM(KL_FIO),'  ',' '),'  ',' ') LIKE @fio" @{ '@fio' = $fio }
        foreach ($r in $rows) {
          $key = "$db|" + (D $r[0]); if ($seen.ContainsKey($key)) { continue }; $seen[$key] = 1
          $h = @{ db = $db; branch = $label; code = (D $r[0]); name = (D $r[1]); inn = ''; birth = (D $r[2]); deposit = $true; payer = $false; accounts = (New-Object System.Collections.ArrayList) }
          foreach ($a in (Q "SELECT ML_LC, ML_KODV, ML_DATEO, ML_DATEZ FROM $db.$($d[4]) WHERE ML_KODKL=@k ORDER BY ML_DATEO" @{ '@k' = (D $r[0]) })) {
            $acc = @{ account = (D $a[0]); currency = (D $a[1]); opened = (D $a[2]); closed = (D $a[3]); name = 'вклад'; docs = 0; first = ''; last = '' }
            [void]$h.accounts.Add($acc); $k = "$db|$($d[2])|$($d[5])"
            if (-not $accByDb.ContainsKey($k)) { $accByDb[$k] = New-Object System.Collections.ArrayList }; [void]$accByDb[$k].Add($acc)
          }
          [void]$hits.Add($h)
        }
        continue
      }
      $bc = 'NULL'; if ($birthCol[$db]) { $bc = '_fdr' }
      $rows = Q ("SELECT TOP 30 kl_kod, kl_nam, kl_inn, $bc FROM $db.$($d[3]) WHERE (@inn<>'' AND kl_inn=@inn) " +
        "OR (@fio<>'' AND REPLACE(REPLACE(LTRIM(kl_nam),'  ',' '),'  ',' ') LIKE @fio) OR (@org<>'' AND kl_nam LIKE @org)") @{ '@inn' = $inn; '@fio' = $fio; '@org' = $org }
      foreach ($r in $rows) {
        $key = $label + '|' + (D $r[0]) + '|' + (D $r[2])
        if ($seen.ContainsKey($key)) { continue }; $seen[$key] = 1
        $h = @{ db = $db; branch = $label; code = (D $r[0]); name = (D $r[1]); inn = (D $r[2]); birth = (D $r[3]); deposit = $false; payer = $false; accounts = (New-Object System.Collections.ArrayList) }
        foreach ($a in (Q "SELECT ML_LC, ML_KODV, ML_DATEO, ML_DATEZ, ML_NAMLC FROM $db.$($d[4]) WHERE ML_KODKL=@k ORDER BY ML_DATEO" @{ '@k' = (D $r[0]) })) {
          $acc = @{ account = (D $a[0]); currency = (D $a[1]); opened = (D $a[2]); closed = (D $a[3]); name = (D $a[4]); docs = 0; first = ''; last = '' }
          [void]$h.accounts.Add($acc); $k = "$db|$($d[2])|$($d[5])"
          if (-not $accByDb.ContainsKey($k)) { $accByDb[$k] = New-Object System.Collections.ArrayList }; [void]$accByDb[$k].Add($acc)
        }
        [void]$hits.Add($h)
      }
      if ($fio) {  # плательщики без счёта (переводы, наличные): ФИО в документе
        $pf = Q ("SELECT TOP 10 RTRIM(p.fio), COUNT(*), MIN(d.DO_DATE), MAX(d.DO_DATE) FROM $db.dbo.$($d[6]) p " +
          "JOIN $db.$($d[5]) d ON d.DO_POZN=p.pozn WHERE REPLACE(REPLACE(LTRIM(p.fio),'  ',' '),'  ',' ') LIKE @fio GROUP BY RTRIM(p.fio)") @{ '@fio' = $fio }
        foreach ($r in $pf) {
          $key = $label + '|payer|' + (D $r[0]); if ($seen.ContainsKey($key)) { continue }; $seen[$key] = 1
          [void]$hits.Add(@{ db = $db; branch = $label; code = ''; name = (D $r[0]); inn = ''; birth = ''; deposit = $false; payer = $true; docs = [int]$r[1]; first = (D $r[2]); last = (D $r[3]); accounts = @() })
        }
      }
    } catch { $m = "$db`: " + $_.Exception.Message; if (-not $warn.Contains($m)) { [void]$warn.Add($m) } }
  }
  [void]$outPeople.Add($hits)
}
# движения по найденным счетам — одним проходом по документам каждой базы
foreach ($k in $accByDb.Keys) {
  $db, $kind, $doc = $k -split '\|'
  $list = $accByDb[$k]; $names = @(); $prm = @{}; $i = 0
  foreach ($a in $list) { $n = "@a$i"; $names += $n; $prm[$n] = $a.account; $i++ }
  $in = $names -join ','
  if ($kind -eq 'vkl') { $sql = "SELECT VO_LC, COUNT(*), MIN(VO_DATE), MAX(VO_DATE) FROM $db.$doc WHERE VO_LC IN ($in) GROUP BY VO_LC" }
  else {  # один проход по таблице (в общей базе ~10 млн документов, индекса по счетам нет)
    $sql = "SELECT v.lc, COUNT(*), MIN(d.DO_DATE), MAX(d.DO_DATE) FROM $db.$doc d CROSS APPLY (SELECT d.DO_LC1 UNION ALL SELECT d.DO_LC2) v(lc) " +
      "WHERE (d.DO_LC1 IN ($in) OR d.DO_LC2 IN ($in)) AND v.lc IN ($in) GROUP BY v.lc" }
  try { $rows = Q $sql $prm } catch { [void]$warn.Add("$db`: " + $_.Exception.Message); continue }
  foreach ($r in $rows) { foreach ($a in $list) { if ($a.account -eq (D $r[0])) { $a.docs = [int]$r[1]; $a.first = (D $r[2]); $a.last = (D $r[3]) } } }
}
$tr.Rollback(); $con.Close()

function JV($v) {
  if ($v -eq $null) { return 'null' }
  if ($v -is [bool]) { if ($v) { return 'true' } return 'false' }
  if ($v -is [int]) { return [string]$v }
  if ($v -is [hashtable]) { return '{' + (($v.Keys | % { (J $_) + ':' + (JV $v[$_]) }) -join ',') + '}' }
  if ($v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) { return '[' + ((@($v) | % { JV $_ }) -join ',') + ']' }
  return (J $v)
}
$sb = New-Object System.Text.StringBuilder '{"people":['
$first = $true
foreach ($hits in $outPeople) { if (-not $first) { [void]$sb.Append(',') }; $first = $false; [void]$sb.Append('{"hits":' + (JV $hits) + '}') }
[void]$sb.Append('],"warnings":' + (JV $warn) + '}')
[IO.File]::WriteAllText($Out, $sb.ToString(), $enc)
