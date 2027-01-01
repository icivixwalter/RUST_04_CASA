<#
 02_CREA_GE.ps1 - crea 04_CASA\MDB\04_CASA_GE.mdb, il GESTORE delle spese di casa (regola 5.2.3): tabelle collegate a
 04_CASA_DATI.mdb, query (P04_CASA_QUERY.sql), maschere, report e codice. Non contiene dati: si può rifare quando si vuole.
 Uso:  powershell -NoProfile -ExecutionPolicy Bypass -File 02_CREA_GE.ps1
 Va lanciato da PowerShell (non da Bash: Access aprirebbe in sola lettura), con Access installato. Un gestore già presente
 si mette da parte come _BAK_, solo dopo che quello nuovo è riuscito.
#>
param([string]$Mdb = '')     # -Mdb <cartella>: costruisce accanto a una copia dei dati, per provare
$ErrorActionPreference = 'Stop'
$Macro = Split-Path -Parent $PSScriptRoot
if (-not $Mdb) { $Mdb = Join-Path $Macro 'MDB' }; $Dati = Join-Path $Mdb '04_CASA_DATI.mdb'; $Ge = Join-Path $Mdb '04_CASA_GE.mdb'
$LogDir = Join-Path $Macro 'LOG\MDB'; New-Item -ItemType Directory -Force $LogDir | Out-Null
$Log = Join-Path $LogDir ('GE_{0:yyyy-MM-dd_HH-mm-ss}_LOG.txt' -f (Get-Date))
function Log($m) { $l = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $m; Write-Output $l; Add-Content $Log $l -Encoding UTF8 }
if (-not (Test-Path $Dati)) { throw 'Manca il proprietario: eseguire prima 01_CREA_DATI.ps1' }
$tmp = Join-Path $env:TEMP ('CASA_GE_' + [guid]::NewGuid().ToString('N')); New-Item -ItemType Directory $tmp | Out-Null
$nuovo = Join-Path $tmp 'nuovo.mdb'; $ansi = [Text.Encoding]::GetEncoding(1252)
$aree = [ordered]@{ IMU = @('P04_IMU_TB01_RATE', '', 'IMPOST'); TARI = @('P04_TARI_TB01_RATE', '', 'IMPOST'); BOLL = @('P04_BOLL_TB01_BOLLI', '', 'BOLLI'); ASSI = @('P04_ASSI_TB01_POLIZZE', 'COMPAGNIA, NUM_POLIZZA, ', 'ASSICURAZ') }
$MODULO = 'P04_CASA_TB00_Mdl_01_CORE'; $COSTR = 'P04_CASA_TB00_Mdl_02_COSTRUZIONE'; $AIUTO = 'P04_CASA_TB00_Mdl_03_HELP'
$ok = $false; $acc = New-Object -ComObject Access.Application
try {
  $acc.Visible = $true              # CreateForm e RunCommand vogliono la finestra
  $acc.AutomationSecurity = 1       # solo per questa sessione: esegue il codice VBA di ACCESS_SRC
  $acc.NewCurrentDatabase($nuovo, 10)     # 10 = formato .mdb (Access 2002-2003)
  $db = $acc.CurrentDb()
  $origine = $acc.DBEngine.OpenDatabase($Dati, $false, $true)
  $tabelle = @($origine.TableDefs | Where-Object { $_.Name -like 'P04_*' } | ForEach-Object { $_.Name }); $origine.Close()
  foreach ($t in $tabelle) { $td = $db.CreateTableDef($t); $td.Connect = ";DATABASE=$Dati"; $td.SourceTableName = $t; $db.TableDefs.Append($td) }
  Log "tabelle collegate: $($tabelle.Count)"
  # testi dell'help (regola 5.2.14): sono parte del programma, con i sinonimi le sole tabelle locali del gestore
  $db.Execute('CREATE TABLE HELP_TbVOCI (ID LONG CONSTRAINT PK_HELP PRIMARY KEY, ATTIVITA TEXT(60), GRUPPO TEXT(60), VOCE TEXT(80), CAMBIA TEXT(5), TESTO MEMO, PAG LONG, CTL TEXT(80))', 128)
  $voci = ConvertFrom-Json ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'P04_CASA_HELP.json'), [Text.Encoding]::UTF8)); $id = 0
  $campi = 'ID', 'ATTIVITA', 'GRUPPO', 'VOCE', 'CAMBIA', 'TESTO', 'PAG', 'CTL'; $r = $db.OpenRecordset('HELP_TbVOCI', 2)
  foreach ($v in $voci) {
    $id++; $valori = @($id, [string]$v[0], [string]$v[1], [string]$v[2], [string]$v[3], ([string]$v[4]).Replace("`n", "`r`n"), [int]$v[5], [string]$v[6])
    $r.AddNew(); for ($i = 0; $i -lt 8; $i++) { if ("$($valori[$i])" -ne '') { [void][System.__ComObject].InvokeMember('Value', 'SetProperty', $null, $r.Fields.Item($campi[$i]), @($valori[$i])) } }; $r.Update()
  }
  $r.Close(); $r = $null
  Log "voci dell'help: $id"
  . (Join-Path $PSScriptRoot 'HELP_SINONIMI.ps1'); Aggiungi-Sinonimi $acc $PSScriptRoot
  foreach ($m in $MODULO, $COSTR, $AIUTO) {
    $testo = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "$m.bas")) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText("$tmp\$m.txt", $testo, $ansi); $acc.LoadFromText(5, $m, "$tmp\$m.txt")
  }
  $n = 0
  foreach ($b in ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'P04_CASA_QUERY.sql')) -split '(?m)^-- (?=(?:QUERY|AREE) +P04_)' | Select-Object -Skip 1)) {
    $testa, $corpo = $b -split "`r?`n", 2; $tipo, $nome = $testa.Trim() -split ' +'
    if ($tipo -eq 'QUERY') { [void]$db.CreateQueryDef($nome, $corpo.Trim()); $n++ }
    else { foreach ($m in $aree.Keys) { $f = { param($s) $s.Replace('{M}', $m).Replace('{T}', $aree[$m][0]).Replace('{X}', $aree[$m][1]).Replace('{C}', $aree[$m][2]) }; [void]$db.CreateQueryDef((& $f $nome), (& $f $corpo.Trim())); $n++ } }
  }
  Log "query: $n"
  if (-not $acc.Run('CompilaTutto')) { throw 'Il codice VBA non si compila' }
  $r = $acc.Run('CostruisciTutto'); Log "maschere e report: $r"; if ($r -ne 'OK') { throw $r }
  $acc.DoCmd.DeleteObject(5, $COSTR)
  # Description di ogni oggetto (regola 4.5)
  $db = $acc.CurrentDb(); $db.TableDefs.Refresh(); $db.QueryDefs.Refresh()
  function Descrivi($o, $testo) { try { $o.Properties.Item('Description').Value = $testo } catch { $o.Properties.Append($o.CreateProperty('Description', 10, $testo)) } }
  $tipi = @{ QrySlc = 'Query di selezione'; QryIns = 'Query di accodamento'; QryUpd = 'Query di aggiornamento'; Frm = 'Maschera'; Rpt = 'Report'; Mdl = 'Modulo VBA' }
  function Testo($nome) { $p = $nome -split '_', 6; '{0} {1} delle spese di casa ({2})' -f $tipi[$p[3]], ($p[5] -replace '_', ' ').ToLower(), $p[1] }
  foreach ($t in $db.TableDefs) { if ($t.Name -like 'P04_*') { Descrivi $t "Tabella $($t.Name) collegata al proprietario 04_CASA_DATI.mdb" } }
  Descrivi $db.TableDefs.Item('HELP_TbVOCI') 'Testi dell''help dinamico, da ACCESS_SRC\P04_CASA_HELP.json'
  foreach ($q in $db.QueryDefs) { if ($q.Name -like 'P04_*') { Descrivi $q (Testo $q.Name) } }
  foreach ($c in 'Forms', 'Reports', 'Modules') { foreach ($d in $db.Containers.Item($c).Documents) { if ($d.Name -like 'P04_*') { Descrivi $d (Testo $d.Name) } } }
  $db.Properties.Append($db.CreateProperty('StartupForm', 10, 'P04_CASA_TB00_Frm_01_GESTIONE'))
  $db.Properties.Append($db.CreateProperty('AppTitle', 10, 'Spese di casa'))
  $db.Properties.Append($db.CreateProperty('StartupShowDBWindow', 1, $false))   # riquadro degli oggetti nascosto: F11 lo mostra
  $acc.RunCommand(126)              # acCmdCompileAndSaveAllModules
  if (-not $acc.IsCompiled) { throw 'Il gestore finito non si compila' }
  $ok = $true
}
catch { Log "ERRORE: $($_.Exception.Message)"; throw }
finally {
  $db = $null; $td = $null; $origine = $null; $q = $null; $d = $null
  try { $acc.CloseCurrentDatabase() } catch {}
  try { $acc.Quit(2) } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($acc); $acc = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  if (-not $ok) { Log 'ESITO: ERRORE, gestore non creato' }
}
# compattazione a parte, quando Access ha lasciato il file; il gestore vecchio si sposta solo dopo
$motore = New-Object -ComObject DAO.DBEngine.120; $pronto = Join-Path $tmp 'pronto.mdb'
for ($i = 1; ; $i++) { try { $motore.CompactDatabase($nuovo, $pronto); break } catch { if ($i -ge 20) { throw }; Start-Sleep -Milliseconds 500 } }
if (Test-Path $Ge) { $bak = $Ge -replace '\.mdb$', ('_BAK_{0:yyyyMMdd_HHmmss}.mdb' -f (Get-Date)); Move-Item $Ge $bak; Log "messo da parte: $bak" }
Move-Item $pronto $Ge
Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
Log "ESITO: OK - $Ge ($([Math]::Round((Get-Item $Ge).Length/1MB,1)) MB)"