# HELP_SINONIMI.ps1 - crea in un gestore Access le parti dei sinonimi dell'help: tabella, query, modulo HELP_Mdl01_SINONIMI e le due griglie.
# File UGUALE in 04_CASA\ACCESS_SRC e in LTT\ACCESS_SRC; lo chiama lo script che costruisce l'help: . HELP_SINONIMI.ps1; Aggiungi-Sinonimi $access $cartella
function Aggiungi-Sinonimi($a, [string]$src) {
  $db = $a.CurrentDb(); $mod = 'HELP_Mdl01_SINONIMI'; $f1 = 'AAA_HELP_Frm02_SINONIMI'; $f2 = 'AAA_HELP_Frm03_ARGOMENTI'
  foreach ($f in $f1, $f2) { if (@($a.CurrentProject.AllForms | ForEach-Object { $_.Name }) -contains $f) { $a.DoCmd.DeleteObject(2, $f) } }
  $q = [ordered]@{
    HELP_QryDlt01_SINONIMI = 'DELETE FROM HELP_TbSINONIMI'
    HELP_QrySlc01_ARGOMENTI = 'SELECT V.ID, V.ATTIVITA, V.VOCE, Count(S.ID) AS N FROM HELP_TbVOCI AS V LEFT JOIN HELP_TbSINONIMI AS S ON V.ID = S.VOCE_ID GROUP BY V.ID, V.ATTIVITA, V.VOCE ORDER BY V.ID'
    HELP_QrySlc02_SINONIMI = 'SELECT ID, VOCE_ID, SINONIMO FROM HELP_TbSINONIMI ORDER BY SINONIMO'
    HELP_QrySlc03_FILE = "SELECT V.ATTIVITA, V.GRUPPO, V.VOCE, S.SINONIMO FROM HELP_TbVOCI AS V INNER JOIN HELP_TbSINONIMI AS S ON V.ID = S.VOCE_ID WHERE Trim(S.SINONIMO & '') <> '' ORDER BY V.ID, S.SINONIMO"
    HELP_QrySlc04_TROVATE = 'SELECT ID, ATTIVITA, VOCE FROM HELP_TbVOCI WHERE HelpPosto([ID]) > 0 ORDER BY HelpPosto([ID])'
    HELP_QrySlc05_TESTI = "SELECT ID, VOCE, ATTIVITA & ' ' & GRUPPO AS DOVE_STA, TESTO FROM HELP_TbVOCI ORDER BY ID"
    HELP_QrySlc06_TUTTE = 'SELECT ID, ATTIVITA, VOCE FROM HELP_TbVOCI ORDER BY ID'
    HELP_QrySlc07_SERVIZI = "SELECT ATTIVITA, Min(ID) AS N FROM HELP_TbVOCI GROUP BY ATTIVITA UNION SELECT DISTINCT 'TUTTI GLI ARGOMENTI', 0 FROM HELP_TbVOCI ORDER BY 2" }
  if (@($db.TableDefs | ForEach-Object { $_.Name }) -contains 'HELP_TbSINONIMI') { $db.TableDefs.Delete('HELP_TbSINONIMI') }
  $db.Execute('CREATE TABLE HELP_TbSINONIMI (ID COUNTER CONSTRAINT PK_HELP_SIN PRIMARY KEY, VOCE_ID LONG, SINONIMO TEXT(255))', 128)
  $voci = @{}; $r = $db.OpenRecordset('HELP_TbVOCI', 4)
  while (-not $r.EOF) { $voci["$($r.Fields.Item('ATTIVITA').Value);$($r.Fields.Item('GRUPPO').Value);$($r.Fields.Item('VOCE').Value)"] = $r.Fields.Item('ID').Value; $r.MoveNext() }; $r.Close(); $n = 0
  foreach ($riga in ([IO.File]::ReadAllLines((Join-Path $src 'HELP_SINONIMI.csv'), [Text.Encoding]::UTF8) | Select-Object -Skip 1 | Where-Object { $_ })) {
    $i = $riga.LastIndexOf(';'); $id = $voci[$riga.Substring(0, $i)]; if (-not $id) { "sinonimo senza voce: $riga"; continue }
    $db.Execute("INSERT INTO HELP_TbSINONIMI (VOCE_ID, SINONIMO) VALUES ($id, '$($riga.Substring($i + 1).Replace("'", "''"))')", 128); $n++ }
  "sinonimi: $n"
  $ci = @($db.QueryDefs | ForEach-Object { $_.Name })
  foreach ($n in $q.Keys) { if ($ci -contains $n) { $db.QueryDefs.Delete($n) }; [void]$db.CreateQueryDef($n, $q[$n]) }
  $t = Join-Path $env:TEMP ('HELP_' + [guid]::NewGuid().ToString('N') + '.txt')
  [IO.File]::WriteAllText($t, ([IO.File]::ReadAllText((Join-Path $src "$mod.bas")) -replace "`r?`n", "`r`n"), [Text.Encoding]::ASCII)
  $a.LoadFromText(5, $mod, $t); Remove-Item -LiteralPath $t
  # griglia dei sinonimi, poi quella degli argomenti che la contiene: + apre, - chiude
  function Griglia($nome, $origine, $colonne) {
    $x = $a.CreateForm(); $x.RecordSource = $origine; $x.DefaultView = 2; $x.NavigationButtons = $false; $i = 0
    foreach ($c in $colonne) { $k = $a.CreateControl($x.Name, 109, 0, '', $c[0], 100 + 3000 * $i, 30, 2800, 300); $k.Name = $c[0]; $e = $a.CreateControl($x.Name, 100, 0, $c[0], '', 100 + 3000 * $i, 30, 1000, 300); $e.Caption = $c[1]; $k.ColumnWidth = $c[2]; if ($c[3]) { $k.Locked = $true }; $i++ }
    return , $x }      # la virgola: senza, PowerShell restituisce i controlli invece della maschera
  $x = Griglia $f1 'HELP_QrySlc02_SINONIMI' @(, @('SINONIMO', "Sinonimo o domanda (si aggiunge nell'ultima riga)", 5300, $false))
  $x.AfterUpdate = '=HelpSinSalva()'; $x.AfterDelConfirm = '=HelpSinSalva()'
  $v = $x.Name; $a.DoCmd.Close(2, $v, 1); $a.DoCmd.Rename($f1, 2, $v)
  $x = Griglia $f2 'HELP_QrySlc01_ARGOMENTI' @(@('VOCE', 'Argomento', 3300, $true), @('ATTIVITA', 'Servizio', 1900, $true), @('N', 'N.', 600, $true))
  $x.AllowAdditions = $false; $x.AllowDeletions = $false
  $k = $a.CreateControl($x.Name, 112, 0, '', '', 100, 600, 6000, 1500); $k.Name = 'sfSin'; $k.SourceObject = $f1; $k.LinkMasterFields = 'ID'; $k.LinkChildFields = 'VOCE_ID'
  $v = $x.Name; $a.DoCmd.Close(2, $v, 1); $a.DoCmd.Rename($f2, 2, $v)
  $db.TableDefs.Refresh(); $db.QueryDefs.Refresh()
  $d = @{ HELP_TbSINONIMI = "Sinonimi dell'help, copia di ACCESS_SRC\HELP_SINONIMI.csv" }
  foreach ($n in $d.Keys) { $o = $db.TableDefs.Item($n); try { $o.Properties.Item('Description').Value = $d[$n] } catch { $o.Properties.Append($o.CreateProperty('Description', 10, $d[$n])) } }
  foreach ($n in $q.Keys) { $o = $db.QueryDefs.Item($n); try { $o.Properties.Item('Description').Value = "Ricerca e sinonimi dell'help" } catch { $o.Properties.Append($o.CreateProperty('Description', 10, "Ricerca e sinonimi dell'help")) } }
}
