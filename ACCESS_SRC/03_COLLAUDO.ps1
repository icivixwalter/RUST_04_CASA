<#
 03_COLLAUDO.ps1 - prova il gestore 04_CASA_GE.mdb su una COPIA dei due database in una cartella temporanea:
 i dati veri non si toccano. Controlla ricollegamento, query, maschera e pagine, ricerca, rate, pagamenti, report.
 Uso:  powershell -NoProfile -ExecutionPolicy Bypass -File 03_COLLAUDO.ps1 [-Foto <cartella>]
   -Foto  salva l'immagine di ogni pagina (contengono dati personali: solo in una cartella fuori da git)
 Uscita: 0 tutto OK, 1 almeno una prova fallita.
#>
param([string]$Foto = '', [string]$Mdb = '')     # -Mdb <cartella>: prova un gestore costruito altrove
$ErrorActionPreference = 'Stop'
if (-not $Mdb) { $Mdb = Join-Path (Split-Path -Parent $PSScriptRoot) 'MDB' }
$base = Join-Path $env:TEMP ('CASA_TEST_' + [guid]::NewGuid().ToString('N')); $tmp = Join-Path $base 'MDB'; New-Item -ItemType Directory $tmp, "$base\ACCESS_SRC" | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'HELP_SINONIMI.csv') "$base\ACCESS_SRC"      # le prove scrivono in questa copia
Copy-Item (Join-Path $Mdb '04_CASA_DATI.mdb'), (Join-Path $Mdb '04_CASA_GE.mdb') $tmp
$script:ko = 0; $script:n = 0
function Prova($nome, [scriptblock]$cosa) {
  $script:n++; try { $r = & $cosa; if ($r -eq $true) { "OK   $nome" } else { $script:ko++; "KO   $nome -> $r" } } catch { $script:ko++; "KO   $nome -> $($_.Exception.Message)" }
}
if ($Foto) {
  Add-Type -AssemblyName System.Drawing
  Add-Type 'using System; using System.Runtime.InteropServices; public static class Fin { [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f); [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out R r); [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int a, bool b); [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int c); public struct R { public int L, T, Ri, B; } }'
  New-Item -ItemType Directory -Force $Foto | Out-Null
}
function Scatta($nome) {
  if (-not $Foto) { return }
  $acc.DoCmd.RepaintObject(); Start-Sleep -Milliseconds 400
  $h = [IntPtr]$acc.hWndAccessApp(); $r = New-Object Fin+R; [void][Fin]::GetWindowRect($h, [ref]$r)
  $b = New-Object Drawing.Bitmap ($r.Ri - $r.L), ($r.B - $r.T); $g = [Drawing.Graphics]::FromImage($b); $dc = $g.GetHdc(); [void][Fin]::PrintWindow($h, $dc, 2); $g.ReleaseHdc($dc); $g.Dispose()
  $b.Save((Join-Path $Foto "$nome.png")); $b.Dispose()
}
$acc = New-Object -ComObject Access.Application
try {
  $acc.Visible = $true; $acc.AutomationSecurity = 1
  if ($Foto) { [void][Fin]::ShowWindow([IntPtr]$acc.hWndAccessApp(), 1); [void][Fin]::MoveWindow([IntPtr]$acc.hWndAccessApp(), 20, 20, 1500, 900, $true) }
  $acc.OpenCurrentDatabase("$tmp\04_CASA_GE.mdb")       # apre da sola la maschera principale (StartupForm)
  $F = 'P04_CASA_TB00_Frm_01_GESTIONE'; $db = $acc.CurrentDb()
  if (-not $acc.CurrentProject.AllForms.Item($F).IsLoaded) { $acc.DoCmd.OpenForm($F) }
  $m = $acc.Forms.Item($F)
  function Uno($q) { $r = $db.OpenRecordset($q, 4); $v = $r.Fields.Item(0).Value; $r.Close(); $v }

  Prova 'le tabelle puntano al proprietario nella stessa cartella' { $x = @($db.TableDefs | Where-Object { $_.Connect -and $_.Connect -ne ";DATABASE=$tmp\04_CASA_DATI.mdb" }); if ($x.Count) { $x[0].Connect } else { $true } }
  Prova 'il codice è compilato' { $acc.IsCompiled }
  Prova 'nessuna tabella locale con dati nel gestore' { @($db.TableDefs | Where-Object { $_.Name -notlike 'MSys*' -and $_.Name -notlike '~*' -and $_.Name -notlike 'HELP_Tb*' -and -not $_.Connect }).Count -eq 0 }
  foreach ($q in @($db.QueryDefs | Where-Object { $_.Name -like 'P04_*QrySlc*' -and $_.Parameters.Count -eq 0 } | ForEach-Object { $_.Name })) { Prova "query $q" { $r = $db.OpenRecordset($q, 4); $r.Close(); $true } }

  $anno = Uno 'SELECT Max(ANNO) FROM P04_SPES_TB01_MOVIMENTI WHERE ATTIVO'
  $m.Controls.Item('cboAnno').Value = $anno; [void]$acc.Run('CambiaAnno')
  $schede = $m.Controls.Item('tabPag')
  for ($i = 0; $i -lt $schede.Pages.Count; $i++) {
    $titolo = $schede.Pages.Item($i).Caption
    Prova "pagina $titolo" { [void]$acc.Eval("VaiPagina($i)"); foreach ($c in $schede.Pages.Item($i).Controls) { if ($c.ControlType -eq 112 -and -not $c.SourceObject) { return "$($c.Name) vuota" } }; $true }
    Scatta ('{0:00}_{1}' -f $i, ($titolo -replace '\W', '_'))
  }
  for ($s = 0; $s -lt @("$($acc.Run('Servizi'))" -split '\|').Count; $s++) {
    Prova "servizio $($s + 1): pagine, cornice e stampe sue" {
      $x = "$s"; [void]$acc.Eval("ApriServizio($x)")
      for ($i = 0; $i -lt $schede.Pages.Count; $i++) { $g = $schede.Pages.Item($i); if ($g.Visible -ne ("$($g.Tag)".Split(' ')[0] -eq $x)) { return "linguetta $($g.Caption)" } }
      $b = $m.Controls.Item("cmdServ$x").Left - $m.Controls.Item('lblCornice').Left; if ($b -lt 0 -or $b -gt 60) { return "cornice spostata di $b" }
      $a = "$($acc.Eval("StampeServ($x)"))"; $k = $m.Controls.Item('cboStampa'); if ($k.RowSource -ne $a -or $k.Enabled -ne ($a -ne '')) { return 'stampe di un altro servizio' }
      $q = $acc.Run('QueryPagina'); $r = $db.OpenRecordset($q, 4); $r.Close(); $true }
  }
  function Conta($sf) { $r = $m.Controls.Item($sf).Form.RecordsetClone; if (-not $r.EOF) { $r.MoveLast() }; $r.RecordCount }
  Prova "elenco movimenti = movimenti attivi del $anno" { (Conta 'sfMovimenti') -eq (Uno "SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI WHERE ATTIVO AND ANNO=$anno") }
  foreach ($a in 'IMU', 'TARI', 'BOLL', 'ASSI') { Prova "storico $a filtrato per area" { (Conta "sfStorico_$a") -eq (Uno "SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI WHERE ATTIVO AND AREA='$a'") } }
  Prova 'confronto anni = somma dei movimenti' { [decimal](Uno 'SELECT Sum(TOTALE) FROM P04_SPES_TB01_QrySlc_04_CONFRONTO_ANNI') -eq [decimal](Uno 'SELECT Sum(USCITE) FROM P04_SPES_TB01_MOVIMENTI WHERE ATTIVO') }
  Prova 'confronto anni: le colonne fanno il totale' { [Math]::Abs([double](Uno 'SELECT Sum(IMU+TARI+BOLLI+ASSICURAZIONI+CARBURANTI+MANUTENZIONE+TRASPORTI+UTENZE+CASA+ALTRE-TOTALE) FROM P04_SPES_TB01_QrySlc_04_CONFRONTO_ANNI')) -lt 0.005 }
  Prova 'totali per voce = uscite dell''anno' { [decimal](Uno 'SELECT Sum(TOTALE) FROM P04_SPES_TB01_QrySlc_03_TOTALI_PER_VOCE') -eq [decimal](Uno "SELECT Sum(USCITE) FROM P04_SPES_TB01_MOVIMENTI WHERE ATTIVO AND ANNO=$anno") }
  Prova 'la ricerca trova in tutti gli anni' { $m.Controls.Item('txtCerca').Value = 'bollo'; [void]$acc.Run('CambiaCerca'); $x = Conta 'sfMovimenti'; [void]$acc.Run('AzzeraCerca'); ($x -ge 30) -and ((Conta 'sfMovimenti') -lt $x + 30) }

  # modifica passando dalla maschera
  Prova 'modifica dalla griglia: DATA_MOD aggiornata' { $g = $m.Controls.Item('sfMovimenti').Form; $id = $g.Controls.Item('DATA_OPER').Parent.Recordset.Fields.Item('ID').Value; $g.Controls.Item('BANCA').Value = 'PROVA'; $g.Dirty = $false; (Uno "SELECT DATA_MOD FROM P04_SPES_TB01_MOVIMENTI WHERE ID=$id") -gt (Get-Date).AddMinutes(-2) }
  $bene = Uno "SELECT Min(ID) FROM P04_SPES_TB03_BENI"
  $tab = @{ IMU = 'P04_IMU_TB01_RATE'; TARI = 'P04_TARI_TB01_RATE'; BOLL = 'P04_BOLL_TB01_BOLLI'; ASSI = 'P04_ASSI_TB01_POLIZZE' }
  foreach ($a in $tab.Keys) {
    $t = $tab[$a]
    $db.Execute("INSERT INTO $t (ANNO, ID_BENE, RATA, SCADENZA, IMPORTO, PAGATA, ATTIVO, [NOTE]) VALUES (2098, $bene, 1, #2098-06-16#, 100.50, False, True, 'NOTA DI PROVA')", 128); $id = Uno "SELECT ID FROM $t WHERE ANNO=2098"
    Prova "$a pagamento: movimento scritto e rata pagata" { $e = $acc.Eval("RegistraPagamento(""$a"", $id, #2098-06-10#)"); if ($e) { return $e }; $mov = Uno "SELECT ID_MOV FROM $t WHERE ID=$id"; (Uno "SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI AS M INNER JOIN $t AS R ON R.ID_MOV=M.ID WHERE M.ID=$mov AND M.USCITE=100.5 AND M.AREA='$a' AND M.ANNO=2098 AND R.PAGATA AND R.DATA_PAGAMENTO=#2098-06-10#") -eq 1 }
    Prova "$a pagata due volte: rifiutata, nessun movimento in più" { $p = Uno 'SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI'; $e = $acc.Eval("RegistraPagamento(""$a"", $id, #2098-06-10#)"); ($e -ne '') -and ((Uno 'SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI') -eq $p) }
    Prova "$a prepara anno: copia da pagare con le note, e la seconda volta niente" { $x = $acc.Eval("PreparaAnno(""$a"", 2099)"); $y = $acc.Eval("PreparaAnno(""$a"", 2099)"); ($x -eq 1) -and ($y -eq 0) -and ((Uno "SELECT Count(*) FROM $t WHERE ANNO=2099 AND NOT PAGATA AND ID_MOV Is Null AND SCADENZA=#2099-06-16# AND [NOTE]='NOTA DI PROVA'") -eq 1) }
  }
  Prova 'documenti: ogni pagamento IMU registrato ha il suo zip, e il file c''è' { $r = $db.OpenRecordset("SELECT ID FROM P04_IMU_TB01_RATE WHERE PAGATA AND ANNO<2098", 4); $x = $true; while (-not $r.EOF) { $id = $r.Fields.Item(0).Value; $p = [string]$acc.Eval("DocumentiRata(""IMU"", $id)"); if (-not $p -or -not (Test-Path -LiteralPath $p)) { $x = "rata ${id}: $p" }; $r.MoveNext() }; $r.Close(); $x }
  Prova 'documenti: pulsante in ogni pagina delle rate' { foreach ($a in $tab.Keys) { if ($m.Controls.Item("cmdDocumenti_$a").OnClick -ne "=CmdDocumenti(""$a"")") { return $a } }; $true }
  Prova 'le rate non pagate sono nello scadenzario' { (Uno 'SELECT Count(*) FROM P04_CASA_TB00_QrySlc_02_SCADENZE WHERE ANNO=2099') -eq 4 }
  Prova 'rifiutata una rata pagata senza data' { try { $db.Execute("UPDATE P04_TARI_TB01_RATE SET PAGATA=True WHERE ANNO=2099", 128); 'accettata' } catch { $true } }
  Prova 'rifiutata una rata doppia' { try { $db.Execute("INSERT INTO P04_IMU_TB01_RATE (ANNO, ID_BENE, RATA, SCADENZA, IMPORTO) VALUES (2098, $bene, 1, #2098-06-16#, 1)", 128); 'accettata' } catch { $true } }
  foreach ($r in 'P04_SPES_TB01_Rpt_01_TOTALI_ANNO', 'P04_SPES_TB01_Rpt_02_CONFRONTO_ANNI') {
    $pdf = Join-Path $(if ($Foto) { $Foto } else { $tmp }) "$r.pdf"
    Prova "report $r in PDF" { $acc.DoCmd.OutputTo(3, $r, 'PDF Format (*.pdf)', $pdf, $false); (Get-Item $pdf).Length -gt 5000 }
  }
  # help dinamico (regola 5.2.14): una pagina, una casella o un pulsante senza la sua voce fa fallire il collaudo
  $AIUTO = 'P04_CASA_TB00_Frm_03_HELP'
  Prova 'help: ogni pagina, casella e pulsante ha la sua voce' {
    for ($i = 0; $i -lt $schede.Pages.Count; $i++) { if ((Uno "SELECT Count(*) FROM HELP_TbVOCI WHERE PAG=$i AND CTL Is Null") -ne 1) { return "pagina $($schede.Pages.Item($i).Caption)" } }
    foreach ($c in $m.Controls) { if ($c.ControlType -in 104, 111 -or ($c.ControlType -eq 109 -and $c.Visible)) { if ((Uno "SELECT Count(*) FROM HELP_TbVOCI WHERE CTL='$($c.Name)'") -eq 0) { return $c.Name } } }; $true }
  Prova 'help: si apre con ? e segue la pagina' { [void]$acc.Eval('VaiPagina(2)'); [void]$acc.Eval($m.Controls.Item('cmdHelp').OnClick.Substring(1)); $x = $acc.Forms.Item($AIUTO).Controls.Item('txtVoce').Value; [void]$acc.Eval('VaiPagina(7)'); [void]$acc.Eval('HelpTimer()'); $y = $acc.Forms.Item($AIUTO).Controls.Item('txtVoce').Value; if ("$x|$y" -eq 'IMU|Confronto anni') { $true } else { "$x|$y" } }
  Prova 'help: ogni voce si mostra, colora e poi rimette i colori' {
    $h = $acc.Forms.Item($AIUTO); $movPrima = Uno 'SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI'
    for ($i = 1; $i -le (Uno 'SELECT Count(*) FROM HELP_TbVOCI'); $i++) {
      $ctl = Uno "SELECT CTL & '' FROM HELP_TbVOCI WHERE ID=$i"; $p = Uno "SELECT PAG FROM HELP_TbVOCI WHERE ID=$i"; $k = $null
      if ($ctl) { [void]$acc.Eval('HelpScolora()'); $k = $m.Controls.Item($ctl); $campo = if ($k.ControlType -eq 104) { 'ForeColor' } elseif ($k.ControlType -eq 112) { 'BorderColor' } else { 'BackColor' }; $prima = $k.$campo }
      [void]$acc.Eval("HelpVoce($i)"); $dove = $h.Controls.Item('lblDove').Caption
      if ($dove -like 'Non riesco*' -or ($p -ge 0 -and $schede.Value -ne $p)) { return "voce ${i}: $dove" }
      if ($k) { if ($k.$campo -eq $prima) { return "voce ${i}: $ctl non colorato" }; [void]$acc.Eval('HelpScolora()'); if ($k.$campo -ne $prima) { return "voce ${i}: $ctl resta colorato" } }
    }
    (Uno 'SELECT Count(*) FROM P04_SPES_TB01_MOVIMENTI') -eq $movPrima }
  Prova 'help: scrivendo in Cerca l''elenco si filtra, e la voce scelta porta al suo servizio' { $g = $acc.Forms.Item($AIUTO); $g.SetFocus(); $g.Controls.Item('txtFiltro').SetFocus(); $g.Controls.Item('txtFiltro').Text = 'targa'; $x = $g.Controls.Item('lstVoci').ListCount; [void]$acc.Eval("HelpVoce($($g.Controls.Item('lstVoci').ItemData(0)))"); $s = $g.Controls.Item('lstServizi').Value; [void]$acc.Eval('HelpPulisci()'); if ($x -eq 1 -and $s -eq '5. BENI E CATEGORIE' -and $schede.Value -eq 9) { $true } else { "$x $s" } }
  Prova 'help: ricerca e Apri nel gestore' { $x = $acc.Eval('HelpFiltra("prepara note")'); $z = $acc.Eval('HelpFiltra("xyzxyz")'); [void]$acc.Eval('HelpServizio("4. TOTALI")'); [void]$acc.Eval('HelpApriServizio()'); if ($x -ge 4 -and $z -eq 0 -and "$($schede.Pages.Item($schede.Value).Tag)" -eq '3') { $true } else { "$x $z $($schede.Value)" } }
  # ricerca a domanda, elenco completo e sinonimi: le prove passano dalla casella Cerca, come l'utente
  foreach ($d in "come pago l'imu?|Registra pagamento (IMU)", 'ho pagato il bollo|Registra pagamento (Bolli auto)', 'spazzatura|TARI', 'che cosa devo pagare|Scadenze', 'quanto ho speso in un anno|Totali per voce', 'esportare|Excel', 'imu xyzxyz|IMU') {
    Prova "help: domanda $d" { $q, $atteso = $d -split '\|'; $g = $acc.Forms.Item($AIUTO); $g.SetFocus(); $g.Controls.Item('txtFiltro').SetFocus(); $g.Controls.Item('txtFiltro').Text = $q; $x = $g.Controls.Item('txtVoce').Value; if ($x -eq $atteso -and $g.Controls.Item('lstVoci').Column(2, 0) -eq $atteso) { $true } else { "$x / $($g.Controls.Item('lstVoci').Column(2, 0))" } } }
  Prova 'help: TUTTI GLI ARGOMENTI mostra ogni voce e resta scelto' { $g = $acc.Forms.Item($AIUTO); [void]$acc.Eval('HelpServizio("TUTTI GLI ARGOMENTI")'); $x = $g.Controls.Item('lstVoci').ListCount; [void]$acc.Eval("HelpVoce($(Uno "SELECT ID FROM HELP_TbVOCI WHERE VOCE='TARI'"))"); $y = $g.Controls.Item('lstServizi').Value; if ($x -eq (Uno 'SELECT Count(*) FROM HELP_TbVOCI') -and $y -eq 'TUTTI GLI ARGOMENTI' -and $g.Controls.Item('txtVoce').Value -eq 'TARI') { $true } else { "$x $y" } }
  Prova 'help: ogni sinonimo trova la sua voce' { $r = $db.OpenRecordset('HELP_QrySlc03_FILE', 4); $ko = @(); while (-not $r.EOF) { $s = $r.Fields.Item('SINONIMO').Value; $v = $r.Fields.Item('VOCE').Value; [void]$acc.Run('HelpCerca', [ref]$s); if ((Uno "SELECT Count(*) FROM HELP_QrySlc04_TROVATE WHERE VOCE='$($v.Replace("'","''"))'") -eq 0) { $ko += "$s > $v" }; $r.MoveNext() }; $r.Close(); if ($ko) { $ko -join ', ' } else { $true } }
  Prova 'help: la griglia dei sinonimi si apre, si espande e si chiude scrivendo' { $g = $acc.Forms.Item($AIUTO); [void]$acc.Eval('HelpPulisci()'); [void]$acc.Eval('HelpSinonimi()'); $sf = $g.Controls.Item('sfSinonimi'); $x = $sf.Visible; $n = $sf.Form.RecordsetClone; $n.MoveLast(); $y = $n.RecordCount; [void]$acc.Eval('HelpEspandi(True)'); [void]$acc.Eval('HelpEspandi(False)'); $g.Controls.Item('txtFiltro').SetFocus(); $g.Controls.Item('txtFiltro').Text = 'tari'; if ($x -and $y -eq (Uno 'SELECT Count(*) FROM HELP_TbVOCI') -and -not $sf.Visible -and $g.Controls.Item('lstVoci').Visible) { $true } else { "$x $y $($sf.Visible)" } }
  Prova 'help: un sinonimo nuovo si trova subito, va nel file e si rilegge' {
    $n = $acc.Run('HelpSinLeggi'); $db.Execute("INSERT INTO HELP_TbSINONIMI (VOCE_ID, SINONIMO) SELECT ID, 'pappagallo; verde' FROM HELP_TbVOCI WHERE VOCE='TARI'", 128); [void]$acc.Run('HelpSinSalva')
    [IO.File]::AppendAllText("$base\ACCESS_SRC\HELP_SINONIMI.csv", "X;Y;VOCE TOLTA;prova`r`n"); $m = $acc.Run('HelpSinLeggi'); $q = 'pappagalli'; $x = $acc.Run('HelpCerca', [ref]$q); $v = Uno 'SELECT VOCE FROM HELP_QrySlc04_TROVATE'
    $db.Execute("DELETE FROM HELP_TbSINONIMI WHERE SINONIMO LIKE 'pappagallo*'", 128); [void]$acc.Run('HelpSinSalva'); $f = [IO.File]::ReadAllText("$base\ACCESS_SRC\HELP_SINONIMI.csv")
    if ($m -eq $n + 1 -and $x -eq 1 -and $v -eq 'TARI' -and $f -notmatch 'pappagallo' -and $f -match 'VOCE TOLTA') { $true } else { "$n $m $x $v" } }
  if ($Foto) { [void]$acc.Eval('HelpSinonimi()'); [void]$acc.Eval('HelpEspandi(True)'); Start-Sleep 1; $h = [IntPtr]$acc.Forms.Item($AIUTO).Hwnd; $r = New-Object Fin+R; [void][Fin]::GetWindowRect($h, [ref]$r); $b = New-Object Drawing.Bitmap ($r.Ri - $r.L), ($r.B - $r.T); $g = [Drawing.Graphics]::FromImage($b); $dc = $g.GetHdc(); [void][Fin]::PrintWindow($h, $dc, 2); $g.ReleaseHdc($dc); $g.Dispose(); $b.Save((Join-Path $Foto '12_sinonimi.png')); $b.Dispose(); [void]$acc.Eval('HelpPulisci()') }
  if ($Foto) { [void]$acc.Eval("HelpVoce($(Uno "SELECT ID FROM HELP_TbVOCI WHERE CTL='cmdPrepara_IMU'"))"); Scatta '10_help_gestore'; $h = [IntPtr]$acc.Forms.Item($AIUTO).Hwnd; $r = New-Object Fin+R; [void][Fin]::GetWindowRect($h, [ref]$r); $b = New-Object Drawing.Bitmap ($r.Ri - $r.L), ($r.B - $r.T); $g = [Drawing.Graphics]::FromImage($b); $dc = $g.GetHdc(); [void][Fin]::PrintWindow($h, $dc, 2); $g.ReleaseHdc($dc); $g.Dispose(); $b.Save((Join-Path $Foto '11_help.png')); $b.Dispose() }
  Prova 'Chiudi chiude la finestra' { $m.Controls.Item('cmdChiudi').SetFocus(); [void]$acc.Run('CmdChiudi'); -not $acc.CurrentProject.AllForms.Item($F).IsLoaded }
  Prova 'help: chiuso il gestore si chiude da solo' { Start-Sleep -Milliseconds 1500; -not $acc.CurrentProject.AllForms.Item($AIUTO).IsLoaded }
}
finally {
  $db = $null; $m = $null; $schede = $null
  try { $acc.CloseCurrentDatabase() } catch {}; try { $acc.Quit(2) } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($acc); $acc = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Start-Sleep -Milliseconds 500; Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
}
"ESITO: $(if ($script:ko) { "ERRORE, $($script:ko) prove fallite su $($script:n)" } else { "OK, $($script:n) prove" })"
exit [int]($script:ko -gt 0)