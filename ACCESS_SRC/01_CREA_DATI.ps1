<#
 01_CREA_DATI.ps1 - crea 04_CASA\MDB\04_CASA_DATI.mdb, il PROPRIETARIO dei dati di 04_CASA (regole 5.2.1, 5.2.3, 4.2).
 Tabelle divise per micro: P04_SPES_ (movimenti, categorie, beni, tipi), P04_IMU_, P04_TARI_, P04_BOLL_, P04_ASSI_ (rate).
 Lo storico si legge in sola lettura da una COPIA del vecchio database; l'originale non si tocca.
 Uso:  powershell -NoProfile -ExecutionPolicy Bypass -File 01_CREA_DATI.ps1 [-Storico <mdb>] [-Sorg <mdb>] [-Ricrea]
   -Storico  vecchio mastro con i campi ID_ANNO_i, USCITE_lng ... (il più recente disponibile)
   -Sorg     GE_CASA_SORG.MDB: le righe che mancano nello storico entrano NON attive e da verificare
   -Ricrea   se il proprietario esiste già lo mette da parte (_BAK_) e lo rifà: si perde ciò che è stato scritto dopo
 Le regole che assegnano area e bene stanno in MDB\04_CASA_BENI_REGOLE.csv (dati personali, fuori da git).
#>
param(
  [string]$Storico = 'C:\CASA\GE_CASA\GE_MARINO\GESTIONE_SPESE\GESTIONE_PROCEDURE\GE_CASA_MDB\GE_CASA_TB90_SALVATAGGI_ARCHIVI.mdb',
  [string]$Sorg    = 'C:\CASA\GE_CASA\GE_MARINO\GESTIONE_SPESE\GESTIONE_PROCEDURE\GE_CASA_TUTTO\GE_CASA_SORG.MDB',
  [switch]$Ricrea
)
$ErrorActionPreference = 'Stop'
$Macro = Split-Path -Parent $PSScriptRoot
$Dati  = Join-Path $Macro 'MDB\04_CASA_DATI.mdb'
$Regole = Join-Path $Macro 'MDB\04_CASA_BENI_REGOLE.csv'
$LogDir = Join-Path $Macro 'LOG\MDB'; New-Item -ItemType Directory -Force $LogDir | Out-Null
$Log = Join-Path $LogDir ('DATI_{0:yyyy-MM-dd_HH-mm-ss}_LOG.txt' -f (Get-Date))
function Log($m) { $l = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $m; Write-Output $l; Add-Content $Log $l -Encoding UTF8 }
foreach ($f in $Storico, $Sorg, $Regole) { if (-not (Test-Path -LiteralPath $f)) { throw "File mancante: $f" } }
if (Test-Path $Dati) {
  if (-not $Ricrea) { throw "Il proprietario esiste già: $Dati. Per rifarlo da capo usare -Ricrea (il vecchio resta come _BAK_)." }
  $bak = $Dati -replace '\.mdb$', ('_BAK_{0:yyyyMMdd_HHmmss}.mdb' -f (Get-Date)); Move-Item $Dati $bak; Log "messo da parte: $bak"
}
$tmp = Join-Path $env:TEMP ('CASA_DATI_' + [guid]::NewGuid().ToString('N')); New-Item -ItemType Directory $tmp | Out-Null
$nuovo = Join-Path $tmp 'nuovo.mdb'
Copy-Item -LiteralPath $Storico (Join-Path $tmp 'storico.mdb'); Copy-Item -LiteralPath $Sorg (Join-Path $tmp 'sorg.mdb')
$O = 'ZZ_STORICO'; $S = 'ZZ_SORG'; $S1 = 'ZZ_SORG_CODICI'; $S2 = 'ZZ_SORG_TIPI'   # collegamenti temporanei, tolti alla fine

$eng = New-Object -ComObject DAO.DBEngine.120
$ws = $eng.Workspaces.Item(0)
$db = $ws.CreateDatabase($nuovo, ';LANGID=0x0409;CP=1252;COUNTRY=0', 64)   # 64 = formato .mdb (regola 5.2.3)
function Sql([string]$q) { try { $db.Execute($q, 128) } catch { throw "$($_.Exception.Message) <- $q" } }
function Uno([string]$q) { $r = $db.OpenRecordset($q, 4); $v = $r.Fields.Item(0).Value; $r.Close(); $v }
$ok = $false
try {
  # --- tabelle ---
  Sql 'CREATE TABLE P04_SPES_TB02_CATEGORIE (COD_SPESA TEXT(15) NOT NULL CONSTRAINT PK_CAT PRIMARY KEY, DESCRIZIONE TEXT(100), GRUPPO TEXT(20) NOT NULL, AREA TEXT(4) NOT NULL, ATTIVO YESNO, DATA_INS DATETIME, DATA_MOD DATETIME, [NOTE] MEMO)'
  Sql 'CREATE TABLE P04_SPES_TB03_BENI (ID COUNTER CONSTRAINT PK_BENI PRIMARY KEY, TIPO TEXT(10) NOT NULL, NOME TEXT(50) NOT NULL, IDENTIFICATIVO TEXT(50), ATTIVO YESNO, DATA_INS DATETIME, DATA_MOD DATETIME, [NOTE] MEMO, CONSTRAINT UK_BENI UNIQUE (TIPO, NOME))'
  Sql 'CREATE TABLE P04_SPES_TB04_TIPI_OPER (TIPO_OPER TEXT(10) NOT NULL CONSTRAINT PK_TIPI PRIMARY KEY, DESCRIZIONE TEXT(100), ATTIVO YESNO, DATA_INS DATETIME, DATA_MOD DATETIME, [NOTE] MEMO)'
  Sql ('CREATE TABLE P04_SPES_TB01_MOVIMENTI (ID COUNTER CONSTRAINT PK_MOV PRIMARY KEY, ANNO SHORT NOT NULL, DATA_OPER DATETIME NOT NULL, NUM_OPER LONG, ' +
       'COD_SPESA TEXT(15) NOT NULL CONSTRAINT FK_MOV_CAT REFERENCES P04_SPES_TB02_CATEGORIE (COD_SPESA), DESCRIZIONE TEXT(255), USCITE CURRENCY, ENTRATE CURRENCY, ' +
       'AREA TEXT(4), ID_BENE LONG CONSTRAINT FK_MOV_BENE REFERENCES P04_SPES_TB03_BENI (ID), RIFERIMENTO TEXT(255), ' +
       'TIPO_OPER TEXT(10) CONSTRAINT FK_MOV_TIPO REFERENCES P04_SPES_TB04_TIPI_OPER (TIPO_OPER), BANCA TEXT(50), VACANZA TEXT(255), SPESA_PRINC CURRENCY, SPESA_SECOND CURRENCY, ALLEGATO TEXT(255), ' +
       'DA_VERIFICARE YESNO, ORIGINE TEXT(20), ID_ORIGINE LONG, ATTIVO YESNO, DATA_INS DATETIME, DATA_MOD DATETIME, [NOTE] MEMO)')
  Sql 'CREATE UNIQUE INDEX UK_MOV_ORIGINE ON P04_SPES_TB01_MOVIMENTI (ORIGINE, ID_ORIGINE) WITH IGNORE NULL'
  Sql 'CREATE INDEX IX_MOV_ANNO ON P04_SPES_TB01_MOVIMENTI (ANNO, DATA_OPER)'
  Sql 'CREATE INDEX IX_MOV_AREA ON P04_SPES_TB01_MOVIMENTI (AREA, ANNO)'
  $rate = [ordered]@{ IMU = 'RATE'; TARI = 'RATE'; BOLL = 'BOLLI'; ASSI = 'POLIZZE' }
  foreach ($m in $rate.Keys) {
    $t = "P04_${m}_TB01_$($rate[$m])"; $extra = if ($m -eq 'ASSI') { 'COMPAGNIA TEXT(50), NUM_POLIZZA TEXT(50), ' } else { '' }
    Sql ("CREATE TABLE $t (ID COUNTER CONSTRAINT PK_$m PRIMARY KEY, ANNO SHORT NOT NULL, ID_BENE LONG NOT NULL CONSTRAINT FK_${m}_BENE REFERENCES P04_SPES_TB03_BENI (ID), RATA SHORT NOT NULL, " +
         "SCADENZA DATETIME NOT NULL, IMPORTO CURRENCY NOT NULL, ${extra}PAGATA YESNO, DATA_PAGAMENTO DATETIME, ID_MOV LONG CONSTRAINT FK_${m}_MOV REFERENCES P04_SPES_TB01_MOVIMENTI (ID), " +
         "ATTIVO YESNO, DATA_INS DATETIME, DATA_MOD DATETIME, [NOTE] MEMO, CONSTRAINT UK_$m UNIQUE (ANNO, ID_BENE, RATA))")
  }
  # --- valori predefiniti e Description (regola 4.5) ---
  $db.TableDefs.Refresh()
  $descr = @{ P04_SPES_TB01_MOVIMENTI = 'Movimenti: registro unico di spese ed entrate di casa, storico e nuovo'; P04_SPES_TB02_CATEGORIE = 'Categorie: codici di spesa con gruppo e area'
    P04_SPES_TB03_BENI = 'Beni: automobili e immobili a cui si riferiscono rate e movimenti'; P04_SPES_TB04_TIPI_OPER = 'Tipi di operazione: contanti, bancomat, conto corrente'
    P04_IMU_TB01_RATE = 'Rate IMU per anno e immobile'; P04_TARI_TB01_RATE = 'Rate TARI per anno e immobile'; P04_BOLL_TB01_BOLLI = 'Bolli auto per anno e automobile'; P04_ASSI_TB01_POLIZZE = 'Polizze e rate di assicurazione per anno e automobile' }
  foreach ($n in $descr.Keys) {
    $td = $db.TableDefs.Item($n); $td.Properties.Append($td.CreateProperty('Description', 10, $descr[$n]))
    $campi = @($td.Fields | ForEach-Object { $_.Name })
    $td.Fields.Item('ATTIVO').DefaultValue = 'True'; $td.Fields.Item('DATA_INS').DefaultValue = 'Now()'
    if ($campi -contains 'DA_VERIFICARE') { $td.Fields.Item('DA_VERIFICARE').DefaultValue = 'False' }
    if ($campi -contains 'RATA') { $td.Fields.Item('PAGATA').DefaultValue = 'False'; $td.Fields.Item('RATA').DefaultValue = '1'; $td.ValidationRule = '[PAGATA]=False Or [DATA_PAGAMENTO] Is Not Null'; $td.ValidationText = 'Una rata pagata deve avere la data di pagamento.' }
  }
  $db.TableDefs.Item('P04_SPES_TB01_MOVIMENTI').Fields.Item('AREA').DefaultValue = '"SPES"'

  # --- importazione, tutta in una transazione, da tabelle collegate temporanee ---
  $lega = @{ $O = 'storico.mdb|GE_CASA_Tb01_MASTRO'; $S = 'sorg.mdb|GE_CASA_Tb01_MASTRO'; $S1 = 'sorg.mdb|GE_CASA_DF01_DEFINIZ_CODICI'; $S2 = 'sorg.mdb|GE_CASA_DF02_DEFINIZ_CODICI_TIPO_OPER' }
  foreach ($n in $lega.Keys) { $file, $tab = $lega[$n] -split '\|'; $td = $db.CreateTableDef($n); $td.Connect = ";DATABASE=$tmp\$file"; $td.SourceTableName = $tab; $db.TableDefs.Append($td) }
  $ws.BeginTrans(); $tx = $true
  $gruppi = @{ BOLLI='BOLLI'; ASSICURAZ='ASSICURAZIONI'; IMPOST='IMPOSTE'; MANUTENZ='MANUTENZIONE'; WMANUTENZ='MANUTENZIONE'; REVISIONI='MANUTENZIONE'; AUTOMOBILI='MANUTENZIONE'
    GPL='CARBURANTI'; METANO='CARBURANTI'; BENZINA='CARBURANTI'; GASOLIO='CARBURANTI'; PEDAGGI='TRASPORTI'; TRASPOR='TRASPORTI'; ABBONAM='TRASPORTI'; ABBONAMENTO='TRASPORTI'
    ENEL='UTENZE'; ENI='UTENZE'; GAS='UTENZE'; ACQUA='UTENZE'; TELEFONO='UTENZE'; CELLUL='UTENZE'; CONDOM='CASA'; AFFITTO='CASA'; MUTUO='CASA'; CASA='CASA' }
  # una origine alla volta: prima lo storico, poi il SORG
  foreach ($x in @("$O|COD_SPESA_s", "$S|COD_SPESA", "$S1|COD_SPESA")) {
    $t, $c = $x -split '\|'
    Sql "INSERT INTO P04_SPES_TB02_CATEGORIE (COD_SPESA, GRUPPO, AREA, ATTIVO, DATA_INS) SELECT DISTINCT X.$c, 'ALTRE', 'SPES', True, Now() FROM $t AS X LEFT JOIN P04_SPES_TB02_CATEGORIE AS Y ON X.$c=Y.COD_SPESA WHERE Len(X.$c & '')>0 AND Y.COD_SPESA Is Null"
  }
  foreach ($k in $gruppi.Keys) { Sql "UPDATE P04_SPES_TB02_CATEGORIE SET GRUPPO='$($gruppi[$k])' WHERE COD_SPESA='$k'" }
  Sql "UPDATE P04_SPES_TB02_CATEGORIE SET AREA='BOLL' WHERE COD_SPESA='BOLLI'"
  Sql "UPDATE P04_SPES_TB02_CATEGORIE SET AREA='ASSI' WHERE COD_SPESA='ASSICURAZ'"
  Sql "INSERT INTO P04_SPES_TB04_TIPI_OPER (TIPO_OPER, DESCRIZIONE, ATTIVO, DATA_INS) SELECT TIPOOPER, DESCRIZ, True, Now() FROM $S2"
  foreach ($x in @("$O|TIPO_OPER_s", "$S|TIPO_OPER")) {
    $t, $c = $x -split '\|'
    Sql "INSERT INTO P04_SPES_TB04_TIPI_OPER (TIPO_OPER, DESCRIZIONE, ATTIVO, DATA_INS) SELECT DISTINCT X.$c, 'Valore storico', False, Now() FROM $t AS X LEFT JOIN P04_SPES_TB04_TIPI_OPER AS Y ON X.$c=Y.TIPO_OPER WHERE Len(X.$c & '')>0 AND Y.TIPO_OPER Is Null"
  }
  # anno 0 = anno della data; anno diverso dalla data = da verificare
  Sql ("INSERT INTO P04_SPES_TB01_MOVIMENTI (ANNO, DATA_OPER, NUM_OPER, COD_SPESA, DESCRIZIONE, USCITE, ENTRATE, RIFERIMENTO, TIPO_OPER, BANCA, VACANZA, SPESA_PRINC, SPESA_SECOND, ALLEGATO, DA_VERIFICARE, ORIGINE, ID_ORIGINE, ATTIVO, DATA_INS, DATA_MOD, [NOTE]) " +
       "SELECT IIf(ID_ANNO_i=0, Year(DATA_OPER_GIOR_d), ID_ANNO_i), DATA_OPER_GIOR_d, OPER_GIOR_i, COD_SPESA_s, DESCR_OPER_s, USCITE_lng, ENTRATE_lng, RIFER_OPER_s, IIf(Len(TIPO_OPER_s & '')=0, Null, TIPO_OPER_s), OPERAZIONE_BANCARIA_s, NOTE_VACANZE_s, SPESA_PRINC_lng, SPESA_SECOND_lng, FileAtto_s, " +
       "(ID_ANNO_i<>Year(DATA_OPER_GIOR_d)), 'STORICO', ID_Tb01_lng, True, DATAINS_d, DATAAGG_d, NOTE_OPER_m FROM $O ORDER BY DATA_OPER_GIOR_d, ID_Tb01_lng")
  Log "movimenti storici importati: $($db.RecordsAffected)"

  # righe del SORG che mancano nello storico (stessa data e importi, contate): entrano non attive, da verificare
  function Chiave($d, $u, $e) { $c = { param($v) if ($v -is [DBNull]) { 0 } else { [Math]::Round([double]$v, 2) } }; '{0:yyyyMMdd}|{1}|{2}' -f $d, (& $c $u), (& $c $e) }
  $conta = @{}; $r = $db.OpenRecordset("SELECT DATA_OPER, USCITE, ENTRATE FROM P04_SPES_TB01_MOVIMENTI", 4)
  while (-not $r.EOF) { $k = Chiave $r.Fields.Item(0).Value $r.Fields.Item(1).Value $r.Fields.Item(2).Value; $conta[$k] = 1 + $conta[$k]; $r.MoveNext() }; $r.Close()
  $manca = @(); $r = $db.OpenRecordset("SELECT DATA, USCITE, ENTRATE, ID FROM $S", 4)
  while (-not $r.EOF) { $k = Chiave $r.Fields.Item(0).Value $r.Fields.Item(1).Value $r.Fields.Item(2).Value; if ($conta[$k] -gt 0) { $conta[$k]-- } else { $manca += $r.Fields.Item(3).Value }; $r.MoveNext() }; $r.Close()
  if ($manca.Count) {
    Sql ("INSERT INTO P04_SPES_TB01_MOVIMENTI (ANNO, DATA_OPER, NUM_OPER, COD_SPESA, DESCRIZIONE, USCITE, ENTRATE, RIFERIMENTO, TIPO_OPER, BANCA, DA_VERIFICARE, ORIGINE, ID_ORIGINE, ATTIVO, DATA_INS, [NOTE]) " +
         "SELECT ID_ANNO, DATA, OPER_GIOR, COD_SPESA, DESCR_OPER, USCITE, ENTRATE, RIFER_OPER, IIf(Len(TIPO_OPER & '')=0, Null, TIPO_OPER), OPERAZIONE_BANCARIA, True, 'SORG_2017', ID, False, Now(), NOTE_OPER FROM $S WHERE ID In ($($manca -join ','))")
  }
  Log "righe solo nel SORG, non attive e da verificare: $($manca.Count)"

  # area e bene: vale la prima regola che corrisponde; area ? = resta SPES, da verificare
  Sql 'UPDATE P04_SPES_TB01_MOVIMENTI SET AREA=Null'
  foreach ($g in Import-Csv $Regole -Delimiter ';' -Encoding UTF8) {
    $id = 'Null'
    if ($g.Bene) {
      $w = "TIPO='$($g.Tipo)' AND NOME='$($g.Bene.Replace("'","''"))'"
      if ((Uno "SELECT Count(*) FROM P04_SPES_TB03_BENI WHERE $w") -eq 0) { Sql "INSERT INTO P04_SPES_TB03_BENI (TIPO, NOME, ATTIVO, DATA_INS) VALUES ('$($g.Tipo)', '$($g.Bene.Replace("'","''"))', True, Now())" }
      $id = Uno "SELECT ID FROM P04_SPES_TB03_BENI WHERE $w"
    }
    $set = if ($g.Area -eq '?') { "AREA='SPES', DA_VERIFICARE=True" } else { "AREA='$($g.Area)', ID_BENE=$id" }
    Sql "UPDATE P04_SPES_TB01_MOVIMENTI SET $set WHERE AREA Is Null AND COD_SPESA='$($g.CodSpesa)' AND DESCRIZIONE Like '$($g.Modello.Replace("'","''"))'"
  }
  Sql "UPDATE P04_SPES_TB01_MOVIMENTI SET AREA='SPES' WHERE AREA Is Null"

  # --- controllo: per anno e codice, righe e importi uguali allo storico ---
  function Somme($q) { $h = @{}; $r = $db.OpenRecordset($q, 4); while (-not $r.EOF) { $h["$($r.Fields.Item(0).Value)|$($r.Fields.Item(1).Value)"] = '{0}|{1:0.00}|{2:0.00}' -f $r.Fields.Item(2).Value, [double]$r.Fields.Item(3).Value, [double]$r.Fields.Item(4).Value; $r.MoveNext() }; $r.Close(); $h }
  $a = Somme "SELECT IIf(ID_ANNO_i=0,Year(DATA_OPER_GIOR_d),ID_ANNO_i), COD_SPESA_s, Count(*), Sum(IIf(USCITE_lng Is Null,0,USCITE_lng)), Sum(IIf(ENTRATE_lng Is Null,0,ENTRATE_lng)) FROM $O GROUP BY IIf(ID_ANNO_i=0,Year(DATA_OPER_GIOR_d),ID_ANNO_i), COD_SPESA_s"
  $b = Somme "SELECT ANNO, COD_SPESA, Count(*), Sum(IIf(USCITE Is Null,0,USCITE)), Sum(IIf(ENTRATE Is Null,0,ENTRATE)) FROM P04_SPES_TB01_MOVIMENTI WHERE ATTIVO GROUP BY ANNO, COD_SPESA"
  $div = @($a.Keys + $b.Keys | Select-Object -Unique | Where-Object { $a[$_] -ne $b[$_] })
  if ($div.Count) { $div | Select-Object -First 20 | ForEach-Object { Log "DIVERSO $_ : storico $($a[$_]) nuovo $($b[$_])" }; throw "Controllo fallito: $($div.Count) gruppi diversi, niente salvato" }
  $ws.CommitTrans(); $tx = $false
  foreach ($n in $lega.Keys) { $db.TableDefs.Delete($n) }
  Log "controllo: $($a.Count) gruppi anno+codice identici allo storico"
  $r = $db.OpenRecordset('SELECT AREA, Count(*), Sum(USCITE), Min(ANNO), Max(ANNO) FROM P04_SPES_TB01_MOVIMENTI WHERE ATTIVO GROUP BY AREA', 4)
  while (-not $r.EOF) { Log ('area {0,-5} {1,5} movimenti {2,12:N2} euro  {3}-{4}' -f @(0..4 | ForEach-Object { $r.Fields.Item($_).Value })); $r.MoveNext() }; $r.Close()
  Log "da verificare: $(Uno 'SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI WHERE DA_VERIFICARE')"
  $ok = $true
}
finally {
  if ($tx) { $ws.Rollback() }
  $db.Close()
  if ($ok) { $eng.CompactDatabase($nuovo, $Dati); Log "ESITO: OK - $Dati ($([Math]::Round((Get-Item $Dati).Length/1MB,1)) MB)" } else { Log 'ESITO: ERRORE, proprietario non creato' }
  Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}