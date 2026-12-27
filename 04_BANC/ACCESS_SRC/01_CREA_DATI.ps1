<#
 01_CREA_DATI.ps1 - crea 04_BANC\MDB\04_BANC_DATI.mdb, il PROPRIETARIO dei dati delle banche (regole 5.2.1, 5.2.3, 4.2).
 Tabelle comuni P04_BANC_ (conti, intestatari, tipi, estratti) e una tabella di movimenti per ogni conto: P04_PST_, P04_FNC_, P04_INT_.
 Poi importa tutti i file 04_<COD>\XLS\*.xls e *.xlsx scaricati dalla banca (formati in P04_BANC_CONTI.psd1).
 Si può rilanciare quando si vuole: aggiunge solo i movimenti che mancano, non cambia e non cancella niente.
 CHIAVE del movimento, unica fra tutte le banche: <CONTO>_<data contabile>_<impronta>_<progressivo>, per esempio PST_20221206_3F9A1C2B4D_01.
   impronta     prime 10 cifre dello SHA-256 di date, importi e descrizioni: dipende solo dai dati della banca, non dal file né dalla riga
   progressivo  02, 03 ... per operazioni del tutto identiche nello stesso giorno
   Lo stesso movimento in due file ha la stessa chiave: entra una volta sola.
 Uso:  powershell -NoProfile -ExecutionPolicy Bypass -File 01_CREA_DATI.ps1
 Chiudere prima il gestore. Tutto in una transazione: se un file ha un errore non si scrive niente.
#>
$ErrorActionPreference = 'Stop'
$Banc = Split-Path -Parent $PSScriptRoot
$Dati = Join-Path $Banc 'MDB\04_BANC_DATI.mdb'
$LogDir = Join-Path $Banc 'LOG\MDB'; New-Item -ItemType Directory -Force $LogDir, (Split-Path $Dati) | Out-Null
$Log = Join-Path $LogDir ('DATI_{0:yyyy-MM-dd_HH-mm-ss}_LOG.txt' -f (Get-Date))
function Log($m) { $l = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $m; Write-Output $l; Add-Content $Log $l -Encoding UTF8 }
$Conf = Import-PowerShellDataFile (Join-Path $PSScriptRoot 'P04_BANC_CONTI.psd1')
$inv = [Globalization.CultureInfo]::InvariantCulture; $sha = [Security.Cryptography.SHA256]::Create()
$eng = New-Object -ComObject DAO.DBEngine.120; $ws = $eng.Workspaces.Item(0)

function Leggi-Data([string]$t) { [DateTime]::ParseExact($t, [string[]]('dd/MM/yyyy', 'dd.MM.yyyy'), $inv, 'None') }
# Importo scritto all'italiana (2.349,83) oppure con il solo punto decimale (3777.82)
function Importo([string]$t) {
  if ($t -match '^\d+\.\d{1,2}$') { $n = $t } elseif ($t -match '^(\d+|\d{1,3}(\.\d{3})+)(,\d+)?$') { $n = $t.Replace('.', '').Replace(',', '.') } else { throw "importo non valido: $t" }
  [Math]::Round([decimal]::Parse($n, $inv), 2)
}
# Un file della banca: periodo, saldi, righe con la loro chiave. Si legge con il motore di Access, in sola lettura: Excel non serve
function Leggi-Estratto($cod, $file) {
  $B = $Conf.Conti[$cod]; $nome = Split-Path $file -Leaf; $celle = New-Object Collections.ArrayList
  $x = $eng.OpenDatabase($file, $false, $true, $(if ($file -like '*.xls') { 'Excel 8.0' } else { 'Excel 12.0 Xml' }) + ';HDR=NO;IMEX=1;')
  try {
    $r = $x.OpenRecordset("SELECT * FROM [$($B.Foglio)`$A1:F65000]", 4)      # da A1: i numeri di riga sono quelli di Excel
    while (-not $r.EOF) {
      [void]$celle.Add(@(0..5 | ForEach-Object { $v = if ($_ -lt $r.Fields.Count) { $r.Fields.Item($_).Value }; if ($v -is [double]) { $v.ToString('0.00', $inv) } else { ([string]$v -replace '\s+', ' ').Trim() } })); $r.MoveNext()
    }
    $r.Close()
  } finally { $x.Close() }
  $t = 0; while ($t -lt $celle.Count -and ($celle[$t] -join '|') -notmatch $B.Testata) { $t++ }
  if ($t -eq $celle.Count) { throw "$nome : riga delle intestazioni non trovata" }
  $sopra = @($celle[0..$t] | ForEach-Object { @($_ | Where-Object { $_ }) -join ' ' }) -join "`n"
  function Cerca($re) { if ($re -and $sopra -match $re) { $Matches[1] } }
  $e = [pscustomobject]@{ Conto = $cod; Nome = $nome; Dal = (Cerca $B.Dal); Al = (Cerca $B.Al); SaldoIni = (Cerca $B.SaldoIni); SaldoFin = (Cerca $B.SaldoFin); Uscite = [decimal]0; Entrate = [decimal]0; Righe = @() }
  if (-not $e.Dal -or -not $e.Al) { throw "$nome : periodo non trovato" }; $e.Dal = Leggi-Data $e.Dal; $e.Al = Leggi-Data $e.Al
  if ($B.SaldoIni) { if (-not $e.SaldoIni -or -not $e.SaldoFin) { throw "$nome : saldi non trovati" }; $e.SaldoIni = Importo $e.SaldoIni; $e.SaldoFin = Importo $e.SaldoFin }
  $volte = @{}
  $e.Righe = @(for ($i = $t + 1; $i -lt $celle.Count; $i++) {
    $c = $celle[$i]; $contabile, $valuta, $uscite, $entrate, $descr, $estesa = $B.Colonne | ForEach-Object { if ($_ -ge 0) { $c[$_] } else { '' } }
    try {
      if (-not $contabile) { if ((-not $descr -and -not $uscite -and -not $entrate) -or $descr -like 'Saldo contabile*') { continue }; throw 'manca la data' }
      if (-not $descr) { throw 'manca la descrizione' }; if ([bool]$uscite -eq [bool]$entrate) { throw 'serve un addebito oppure un accredito' }
      if ($descr.Length -ge 255 -or $estesa.Length -ge 255) { throw 'descrizione troppo lunga' }
      $m = [pscustomobject]@{ Riga = $i + 1; Contabile = (Leggi-Data $contabile); Valuta = (Leggi-Data $valuta); Uscite = $(if ($uscite) { Importo $uscite }); Entrate = $(if ($entrate) { Importo $entrate }); Descrizione = $descr; Estesa = $estesa; Chiave = '' }
    } catch { throw "$nome riga $($i + 1): $($_.Exception.Message)" }
    $testo = [string]::Format($inv, '{0:yyyyMMdd}|{1:yyyyMMdd}|{2:0.00}|{3:0.00}|{4}|{5}', $m.Contabile, $m.Valuta, [decimal]$m.Uscite, [decimal]$m.Entrate, $descr.ToUpperInvariant(), $estesa.ToUpperInvariant())
    $volte[$testo] = 1 + $volte[$testo]
    $impronta = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($testo))) -replace '-').Substring(0, 10)
    $m.Chiave = '{0}_{1:yyyyMMdd}_{2}_{3:00}' -f $cod, $m.Contabile, $impronta, $volte[$testo]
    $m
  })
  foreach ($m in $e.Righe) { $e.Uscite += [decimal]$m.Uscite; $e.Entrate += [decimal]$m.Entrate }
  if ($B.SaldoIni -and $e.SaldoIni + $e.Entrate - $e.Uscite -ne $e.SaldoFin) { throw "$nome non quadra: $($e.SaldoIni) + $($e.Entrate) - $($e.Uscite) diverso da $($e.SaldoFin)" }
  $e
}

$nuovo = -not (Test-Path $Dati); $creato = $false; $ok = $false; $tx = $false; $db = $null
function Sql([string]$q) { try { $db.Execute($q, 128) } catch { throw "$($_.Exception.Message) <- $q" } }
function Uno([string]$q) { $r = $db.OpenRecordset($q, 4); $v = $r.Fields.Item(0).Value; $r.Close(); $v }
function Txt($s) { "'" + ([string]$s).Replace("'", "''") + "'" }
# InvokeMember e non ".Value =": PowerShell ricorda il tipo del primo campo scritto e rifiuta gli altri
function Aggiungi($tabella, $campi) {
  $rs = $db.OpenRecordset($tabella, 2); $rs.AddNew()
  foreach ($q in $campi.Keys) { $v = $campi[$q]; if ($null -ne $v -and "$v" -ne '') { [void][System.__ComObject].InvokeMember('Value', 'SetProperty', $null, $rs.Fields.Item($q), [object[]]@($v.psobject.BaseObject)) } }
  $rs.Update(); $rs.Close()
}
# Description della tabella (regola 4.5) e valori predefiniti
function Completa($tabella, $descr) {
  $db.TableDefs.Refresh(); $td = $db.TableDefs.Item($tabella); $td.Properties.Append($td.CreateProperty('Description', 10, $descr))
  $td.Fields.Item('ATTIVO').DefaultValue = 'True'; $td.Fields.Item('DATA_INS').DefaultValue = 'Now()'; $td
}
try {
  $letti = @(foreach ($cod in $Conf.Conti.Keys | Sort-Object) {
    $file = @(Get-ChildItem (Join-Path $Banc "04_$cod\XLS") -File | Where-Object { $_.Extension -in '.xls', '.xlsx' -and $_.Name -notlike '~$*' } | Sort-Object Name)
    foreach ($f in $file) { Leggi-Estratto $cod $f.FullName }
  })
  if ($nuovo) { $db = $ws.CreateDatabase($Dati, ';LANGID=0x0409;CP=1252;COUNTRY=0', 64); $creato = $true }   # 64 = formato .mdb
  else { $db = $ws.OpenDatabase($Dati, $true) }                                                              # esclusivo: il gestore deve essere chiuso
  $std = 'ATTIVO YESNO, DATA_INS DATETIME, DATA_MOD DATETIME, [NOTE] MEMO'
  if ($nuovo) {
    Sql "CREATE TABLE P04_BANC_TB01_CONTI (ID COUNTER CONSTRAINT PK_CONTI PRIMARY KEY, CONTO TEXT(4) NOT NULL CONSTRAINT UK_CONTI UNIQUE, BANCA TEXT(50) NOT NULL, TITOLO TEXT(100) NOT NULL, IBAN TEXT(34), $std)"
    Sql "CREATE TABLE P04_BANC_TB02_INTESTATARI (ID COUNTER CONSTRAINT PK_INTEST PRIMARY KEY, CONTO TEXT(4) NOT NULL CONSTRAINT FK_INTEST_CONTO REFERENCES P04_BANC_TB01_CONTI (CONTO), SIGLA TEXT(20) NOT NULL, RUOLO TEXT(20) NOT NULL, $std, CONSTRAINT UK_INTEST UNIQUE (CONTO, SIGLA))"
    Sql "CREATE TABLE P04_BANC_TB03_TIPI (ID COUNTER CONSTRAINT PK_TIPI PRIMARY KEY, TIPO TEXT(15) NOT NULL CONSTRAINT UK_TIPI UNIQUE, DESCRIZIONE TEXT(100), ORDINE SHORT NOT NULL, MODELLI TEXT(255), $std)"
    Sql "CREATE TABLE P04_BANC_TB04_ESTRATTI (ID COUNTER CONSTRAINT PK_ESTR PRIMARY KEY, CONTO TEXT(4) NOT NULL CONSTRAINT FK_ESTR_CONTO REFERENCES P04_BANC_TB01_CONTI (CONTO), ORIGINE TEXT(100) NOT NULL, DAL DATETIME NOT NULL, AL DATETIME NOT NULL, SALDO_INIZIALE CURRENCY, SALDO_FINALE CURRENCY, RIGHE LONG NOT NULL, TOT_USCITE CURRENCY NOT NULL, TOT_ENTRATE CURRENCY NOT NULL, AGGIUNTE LONG NOT NULL, $std, CONSTRAINT UK_ESTR UNIQUE (CONTO, ORIGINE))"
    [void](Completa 'P04_BANC_TB01_CONTI' 'Conti: titolo e coordinate bancarie'); [void](Completa 'P04_BANC_TB02_INTESTATARI' 'Intestatari e contitolari dei conti')
    [void](Completa 'P04_BANC_TB03_TIPI' 'Tipi di operazione e modelli di testo per riconoscerli'); [void](Completa 'P04_BANC_TB04_ESTRATTI' 'File delle banche importati, con periodo, saldi e totali')
    Log "creato il proprietario: $Dati"
  }
  $db.TableDefs.Refresh(); $tabelle = @($db.TableDefs | ForEach-Object { $_.Name })
  $ora = Get-Date
  foreach ($cod in $Conf.Conti.Keys | Sort-Object) {
    $B = $Conf.Conti[$cod]; $T = "P04_${cod}_TB01_MOVIMENTI"
    if ($tabelle -notcontains $T) {
      Sql ("CREATE TABLE $T (ID COUNTER CONSTRAINT PK_MOV_$cod PRIMARY KEY, CHIAVE TEXT(30) NOT NULL CONSTRAINT UK_MOV_$cod UNIQUE, CONTO TEXT(4) NOT NULL CONSTRAINT FK_MOV_${cod}_CONTO REFERENCES P04_BANC_TB01_CONTI (CONTO), ANNO SHORT NOT NULL, " +
           "DATA_CONTABILE DATETIME NOT NULL, DATA_VALUTA DATETIME NOT NULL, USCITE CURRENCY, ENTRATE CURRENCY, TIPO TEXT(15) NOT NULL CONSTRAINT FK_MOV_${cod}_TIPO REFERENCES P04_BANC_TB03_TIPI (TIPO), " +
           "DESCRIZIONE TEXT(255) NOT NULL, DESCRIZIONE_ESTESA TEXT(255), RIF_BANCA TEXT(60), CARTA TEXT(20), DA_VERIFICARE YESNO, ORIGINE TEXT(100) NOT NULL, RIGA_ORIGINE LONG NOT NULL, $std)")
      Sql "CREATE INDEX IX_MOV_$cod ON $T (ANNO, DATA_CONTABILE)"
      $td = Completa $T "Movimenti del conto $($B.Nome), importati dai file della banca"
      $td.Fields.Item('DA_VERIFICARE').DefaultValue = 'False'; $td.Fields.Item('CONTO').DefaultValue = "`"$cod`""; $td.Fields.Item('CONTO').ValidationRule = "=`"$cod`""; $td.Fields.Item('CONTO').ValidationText = "In questa tabella ci sono solo movimenti del conto $cod."
      $td.ValidationRule = '([USCITE] Is Null) <> ([ENTRATE] Is Null)'; $td.ValidationText = 'Un movimento è un addebito oppure un accredito.'
      Log "creata la tabella $T"
    }
  }

  # --- dati: tutto in una transazione
  $ws.BeginTrans(); $tx = $true
  if ($nuovo) { $i = 0; foreach ($x in $Conf.Tipi) { $i += 10; $a, $d, $m = $x -split '\|', 3; Aggiungi 'P04_BANC_TB03_TIPI' ([ordered]@{ TIPO = $a; DESCRIZIONE = $d; ORDINE = $i; MODELLI = $m; ATTIVO = $true; DATA_INS = $ora }) } }
  foreach ($cod in $Conf.Conti.Keys | Sort-Object) {
    if ((Uno "SELECT Count(*) FROM P04_BANC_TB01_CONTI WHERE CONTO='$cod'") -gt 0) { continue }
    $B = $Conf.Conti[$cod]; $ruolo = if ($B.Intestatari.Count -gt 1) { 'CONTITOLARE' } else { 'INTESTATARIO' }
    Aggiungi 'P04_BANC_TB01_CONTI' ([ordered]@{ CONTO = $cod; BANCA = $B.Nome; TITOLO = $B.Titolo; ATTIVO = $true; DATA_INS = $ora })
    foreach ($s in $B.Intestatari) { Aggiungi 'P04_BANC_TB02_INTESTATARI' ([ordered]@{ CONTO = $cod; SIGLA = $s; RUOLO = $ruolo; ATTIVO = $true; DATA_INS = $ora }) }
  }
  $modelli = @(); $r = $db.OpenRecordset('SELECT TIPO, MODELLI FROM P04_BANC_TB03_TIPI WHERE ATTIVO AND MODELLI Is Not Null ORDER BY ORDINE', 4)
  while (-not $r.EOF) { foreach ($m in $r.Fields.Item(1).Value -split '\|') { $modelli += , @($r.Fields.Item(0).Value, $m) }; $r.MoveNext() }; $r.Close()
  # chiavi già presenti di un conto, con gli importi: servono anche al controllo finale
  function Presenti($t) { $h = @{}; $r = $db.OpenRecordset("SELECT CHIAVE, USCITE, ENTRATE FROM $t", 4)
    while (-not $r.EOF) { $u = $r.Fields.Item(1).Value; $n = $r.Fields.Item(2).Value; $h[$r.Fields.Item(0).Value] = $(if ($u -is [DBNull]) { [decimal]$n } else { -[decimal]$u }); $r.MoveNext() }; $r.Close(); $h }
  foreach ($e in $letti) {
    $T = "P04_$($e.Conto)_TB01_MOVIMENTI"; $B = $Conf.Conti[$e.Conto]; $c = Presenti $T; $agg = 0
    foreach ($m in $e.Righe) {
      if ($c.ContainsKey($m.Chiave)) { continue }
      $tipo = 'ALTRO'; foreach ($x in $modelli) { if ($m.Descrizione -like $x[1]) { $tipo = $x[0]; break } }
      $rif = if ($B.Riferimento -and $m.Descrizione -cmatch $B.Riferimento) { $Matches[1] }; $carta = if ($m.Descrizione -cmatch ' CARTA (\d+)$') { $Matches[1] }
      Aggiungi $T ([ordered]@{ CHIAVE = $m.Chiave; CONTO = $e.Conto; ANNO = $m.Contabile.Year; DATA_CONTABILE = $m.Contabile; DATA_VALUTA = $m.Valuta; USCITE = $m.Uscite; ENTRATE = $m.Entrate; TIPO = $tipo
        DESCRIZIONE = $m.Descrizione; DESCRIZIONE_ESTESA = $m.Estesa; RIF_BANCA = $rif; CARTA = $carta; DA_VERIFICARE = ($tipo -eq 'ALTRO'); ORIGINE = $e.Nome; RIGA_ORIGINE = $m.Riga; ATTIVO = $true; DATA_INS = $ora })
      $agg++
    }
    # controllo: ogni riga del file si ritrova con la sua chiave e il suo importo
    $c = Presenti $T; foreach ($m in $e.Righe) { if ($c[$m.Chiave] -ne ([decimal]$m.Entrate - [decimal]$m.Uscite)) { throw "Controllo fallito, niente salvato: $($e.Nome) riga $($m.Riga)" } }
    if ((Uno "SELECT Count(*) FROM P04_BANC_TB04_ESTRATTI WHERE CONTO='$($e.Conto)' AND ORIGINE=$(Txt $e.Nome)") -eq 0) {
      Aggiungi 'P04_BANC_TB04_ESTRATTI' ([ordered]@{ CONTO = $e.Conto; ORIGINE = $e.Nome; DAL = $e.Dal; AL = $e.Al; SALDO_INIZIALE = $e.SaldoIni; SALDO_FINALE = $e.SaldoFin; RIGHE = $e.Righe.Count; TOT_USCITE = $e.Uscite; TOT_ENTRATE = $e.Entrate; ATTIVO = $true; DATA_INS = $ora; AGGIUNTE = $agg })
    }
    Log "$($e.Conto) $($e.Nome): righe $($e.Righe.Count), aggiunte $agg, già presenti $($e.Righe.Count - $agg)$(if ($B.SaldoIni) { ', quadra con i saldi della banca' })"
  }
  $ws.CommitTrans(); $tx = $false
  foreach ($cod in $Conf.Conti.Keys | Sort-Object) {
    $r = $db.OpenRecordset("SELECT Count(*), Sum(USCITE), Sum(ENTRATE), Min(DATA_CONTABILE), Max(DATA_CONTABILE), -Sum(DA_VERIFICARE) FROM P04_${cod}_TB01_MOVIMENTI", 4)
    Log ('{0} {1,5} movimenti  uscite {2,12:N2}  entrate {3,12:N2}  dal {4:dd/MM/yyyy} al {5:dd/MM/yyyy}  da verificare {6}' -f @(@($cod) + @(0..5 | ForEach-Object { $r.Fields.Item($_).Value }))); $r.Close()
  }
  $ok = $true
}
catch { Log "ERRORE: $($_.Exception.Message)"; throw }
finally {
  if ($tx) { $ws.Rollback() }
  if ($db) { $db.Close() }
  if ($ok) { Log "ESITO: OK - $Dati" }
  else { if ($creato) { Remove-Item -LiteralPath $Dati -Force }; Log 'ESITO: ERRORE, nessun dato scritto' }   # si toglie solo il file creato da questa esecuzione
}
