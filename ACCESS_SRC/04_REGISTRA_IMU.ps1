<#
 04_REGISTRA_IMU.ps1 - scrive in 04_CASA_DATI.mdb i pagamenti IMU elencati in MDB\04_CASA_IMU_PAGAMENTI.csv (dati personali, fuori da git).
 Per ogni riga: la rata pagata (P04_IMU_TB01_RATE) e il suo movimento, con lo zip dei documenti in ALLEGATO. Tutto o niente.
 Si può rilanciare: un pagamento con lo stesso numero di operazione della banca non si scrive due volte.
 Per un anno nuovo si aggiungono righe al csv. Serve anche dopo 01_CREA_DATI.ps1 -Ricrea, che rifà i dati da capo.
 Uso:  powershell -NoProfile -ExecutionPolicy Bypass -File 04_REGISTRA_IMU.ps1 [-Mdb <cartella di una copia>]
#>
param([string]$Mdb = '')
$ErrorActionPreference = 'Stop'
$casa = Join-Path (Split-Path -Parent $PSScriptRoot) 'MDB'; if (-not $Mdb) { $Mdb = $casa }
$righe = @(Import-Csv (Join-Path $casa '04_CASA_IMU_PAGAMENTI.csv') -Delimiter ';' -Encoding UTF8)
$tributi = 'C:\CASA\TRIBUTI_LOCALI'; $it = [Globalization.CultureInfo]::GetCultureInfo('it-IT')
$eng = New-Object -ComObject DAO.DBEngine.120; $ws = $eng.Workspaces.Item(0); $db = $ws.OpenDatabase((Join-Path $Mdb '04_CASA_DATI.mdb'))
function Uno([string]$q) { $r = $db.OpenRecordset($q, 4); $v = $r.Fields.Item(0).Value; $r.Close(); $v }
function Nuova($tabella, $valori) {
  $r = $db.OpenRecordset($tabella, 2); $r.AddNew()
  foreach ($k in $valori.Keys) { [void][System.__ComObject].InvokeMember('Value', 'SetProperty', $null, $r.Fields.Item($k), @($valori[$k].PSObject.BaseObject)) }   # con .Value = PowerShell dà "Cast non valido"
  $r.Update(); $r.Bookmark = $r.LastModified; $id = $r.Fields.Item('ID').Value; $r.Close(); $id
}
$tx = $false; $n = 0; $tot = [decimal]0
try {
  $ws.BeginTrans(); $tx = $true
  foreach ($p in $righe) {
    if ((Uno "SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI WHERE [NOTE] Like '*$($p.OPERAZIONE)*'") -gt 0) { "già registrato: $($p.BENE) rata $($p.RATA)"; continue }
    $zip = Join-Path $tributi $p.ZIP; if (-not (Test-Path -LiteralPath $zip)) { throw "Manca lo zip: $zip" }
    $quando = [datetime]::ParseExact($p.DATA_PAGAMENTO, 'yyyy-MM-dd', $null); $euro = [decimal]::Parse($p.IMPORTO, $it); $ora = Get-Date
    $w = "TIPO='IMMOBILE' AND NOME='$($p.BENE)'"
    if ((Uno "SELECT Count(*) FROM P04_SPES_TB03_BENI WHERE $w") -eq 0) { [void](Nuova 'P04_SPES_TB03_BENI' @{ TIPO = 'IMMOBILE'; NOME = $p.BENE; ATTIVO = $true; DATA_INS = $ora }); "immobile nuovo: $($p.BENE)" }
    $bene = Uno "SELECT ID FROM P04_SPES_TB03_BENI WHERE $w"
    $mov = Nuova 'P04_SPES_TB01_MOVIMENTI' @{ ANNO = $quando.Year; DATA_OPER = $quando; COD_SPESA = 'IMPOST'; DESCRIZIONE = "IMU: $($p.BENE) - anno $($p.ANNO) rata $($p.RATA) - $($p.IMMOBILE) - $($p.SOGGETTO)"
      USCITE = [double]$euro; AREA = 'IMU'; ID_BENE = $bene; RIFERIMENTO = $p.SOGGETTO; TIPO_OPER = 'PGIRO'; BANCA = 'INTESA BANCA'; ALLEGATO = $zip; ORIGINE = 'RATA'; ATTIVO = $true; DATA_INS = $ora; NOTE = "F24 acconto e saldo, operazione $($p.OPERAZIONE)" }
    [void](Nuova 'P04_IMU_TB01_RATE' @{ ANNO = [int]$p.ANNO; ID_BENE = $bene; RATA = [int]$p.RATA; SCADENZA = [datetime]"$($p.ANNO)-12-16"; IMPORTO = [double]$euro; PAGATA = $true; DATA_PAGAMENTO = $quando; ID_MOV = $mov; ATTIVO = $true; DATA_INS = $ora; NOTE = "$($p.IMMOBILE) - $($p.SOGGETTO)" })
    $n++; $tot += $euro
  }
  $ws.CommitTrans(); $tx = $false
  "ESITO: OK - pagamenti scritti: $n, totale $($tot.ToString('N2', $it)) euro"
}
finally { if ($tx) { $ws.Rollback(); 'ESITO: ERRORE, niente scritto' }; $db.Close() }