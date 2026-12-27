<#
 03_COLLAUDO.ps1 - prova il gestore 04_BANC_GE.mdb su una COPIA dei due database in una cartella temporanea: i dati veri non si toccano.
 Uso:  powershell -NoProfile -ExecutionPolicy Bypass -File 03_COLLAUDO.ps1 [-Foto <cartella>]
   -Foto  salva l'immagine di ogni pagina e i report (contengono dati personali: solo in una cartella fuori da git)
 Uscita: 0 tutto OK, 1 almeno una prova fallita.
#>
param([string]$Foto = '', [string]$Mdb = '')     # -Mdb <cartella>: prova un gestore costruito altrove
$ErrorActionPreference = 'Stop'
if (-not $Mdb) { $Mdb = Join-Path (Split-Path -Parent $PSScriptRoot) 'MDB' }
$tmp = Join-Path $env:TEMP ('BANC_TEST_' + [guid]::NewGuid().ToString('N')); New-Item -ItemType Directory $tmp | Out-Null
Copy-Item (Join-Path $Mdb '04_BANC_DATI.mdb'), (Join-Path $Mdb '04_BANC_GE.mdb') $tmp
$script:ko = 0; $script:n = 0
function Prova($nome, [scriptblock]$cosa) { $script:n++; try { $r = & $cosa; if ($r -eq $true) { "OK   $nome" } else { $script:ko++; "KO   $nome -> $r" } } catch { $script:ko++; "KO   $nome -> $($_.Exception.Message)" } }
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
  $acc.OpenCurrentDatabase("$tmp\04_BANC_GE.mdb")        # apre da sola la maschera principale (StartupForm)
  $F = 'P04_BANC_TB00_Frm_01_GESTIONE'; $db = $acc.CurrentDb()
  if (-not $acc.CurrentProject.AllForms.Item($F).IsLoaded) { $acc.DoCmd.OpenForm($F) }
  $m = $acc.Forms.Item($F); $schede = $m.Controls.Item('tabPag')
  function Uno($q) { $r = $db.OpenRecordset($q, 4); $v = $r.Fields.Item(0).Value; $r.Close(); $v }
  function Conta($sf) { $r = $m.Controls.Item($sf).Form.RecordsetClone; if (-not $r.EOF) { $r.MoveLast() }; $r.RecordCount }
  $conti = @(); $r = $db.OpenRecordset('SELECT CONTO FROM P04_BANC_TB01_CONTI ORDER BY ID', 4); while (-not $r.EOF) { $conti += $r.Fields.Item(0).Value; $r.MoveNext() }; $r.Close()

  Prova 'le tabelle puntano al proprietario nella stessa cartella' { @($db.TableDefs | Where-Object { $_.Connect -and $_.Connect -ne ";DATABASE=$tmp\04_BANC_DATI.mdb" }).Count -eq 0 }
  Prova 'nessuna tabella locale nel gestore' { @($db.TableDefs | Where-Object { $_.Name -notlike 'MSys*' -and $_.Name -notlike '~*' -and -not $_.Connect }).Count -eq 0 }
  Prova 'il codice è compilato' { $acc.IsCompiled }
  foreach ($q in @($db.QueryDefs | Where-Object { $_.Name -like 'P04_*' } | ForEach-Object { $_.Name })) { Prova "query $q" { $r = $db.OpenRecordset($q, 4); $r.Close(); $true } }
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
  $tot = 0; foreach ($c in $conti) { $tot += Uno "SELECT Count(*) FROM P04_${c}_TB01_MOVIMENTI" }
  Prova "Tutti i conti = somma delle tabelle ($tot)" { (Conta 'sfTutti') -eq $tot }
  Prova 'chiavi tutte diverse fra le banche' { (Uno 'SELECT Count(*) FROM (SELECT DISTINCT CHIAVE FROM P04_BANC_TB00_QrySlc_01_TUTTI)') -eq $tot }
  Prova 'la chiave comincia con il conto e la data' { (Uno "SELECT Count(*) FROM P04_BANC_TB00_QrySlc_01_TUTTI WHERE CHIAVE Not Like CONTO & '_' & Format(DATA_CONTABILE,'yyyymmdd') & '_??????????_##'") -eq 0 }
  foreach ($c in $conti) {
    $T = "P04_${c}_TB01_MOVIMENTI"; $id = Uno "SELECT Min(ID) FROM $T"
    Prova "$c chiave doppia rifiutata" { try { $db.Execute("INSERT INTO $T (CHIAVE, CONTO, ANNO, DATA_CONTABILE, DATA_VALUTA, USCITE, TIPO, DESCRIZIONE, ORIGINE, RIGA_ORIGINE) SELECT CHIAVE, CONTO, ANNO, DATA_CONTABILE, DATA_VALUTA, 1, TIPO, DESCRIZIONE, 'PROVA', 1 FROM $T WHERE ID=$id", 128); 'accettata' } catch { $true } }
    Prova "$c movimento di un altro conto rifiutato" { $altro = @($conti | Where-Object { $_ -ne $c })[0]; try { $db.Execute("UPDATE $T SET CONTO='$altro' WHERE ID=$id", 128); 'accettato' } catch { $true } }
    Prova "$c si aggiorna dalla maschera" { $g = $m.Controls.Item("sfMov_$c").Form; $k = $g.Controls.Item('CHIAVE').Value; $g.Controls.Item('NOTE').Value = 'PROVA'; $g.Dirty = $false; (Uno "SELECT DATA_MOD FROM $T WHERE CHIAVE='$k'") -gt (Get-Date).AddMinutes(-2) }
  }
  Prova 'anno 2022: solo movimenti del 2022' { [void]$acc.Eval('VaiPagina(1)'); $m.Controls.Item('cboAnno').Value = 2022; [void]$acc.Run('CambiaAnno'); (Conta 'sfTutti') -eq (Uno 'SELECT Count(*) FROM P04_BANC_TB00_QrySlc_01_TUTTI WHERE ANNO=2022') }
  Prova 'totali per tipo e per mese = movimenti' { $a = [decimal](Uno 'SELECT Sum(TOT_USCITE) FROM P04_BANC_TB00_QrySlc_04_TOTALI_PER_TIPO'); $b = [decimal](Uno 'SELECT Sum(TOT_USCITE) FROM P04_BANC_TB00_QrySlc_05_TOTALI_PER_MESE'); $c = [decimal](Uno 'SELECT Sum(USCITE) FROM P04_BANC_TB00_QrySlc_01_TUTTI WHERE ANNO=2022'); ($a -eq $c) -and ($b -eq $c) }
  Prova 'la ricerca per chiave trova un solo movimento' { $m.Controls.Item('cboAnno').Value = 0; [void]$acc.Run('CambiaAnno'); $m.Controls.Item('txtCerca').Value = (Uno 'SELECT Max(CHIAVE) FROM P04_BANC_TB00_QrySlc_01_TUTTI'); [void]$acc.Run('CambiaCerca'); $x = Conta 'sfTutti'; [void]$acc.Run('AzzeraCerca'); ($x -eq 1) -and ((Conta 'sfTutti') -eq $tot) }
  foreach ($r in 'P04_BANC_TB00_Rpt_01_TOTALI_PER_TIPO', 'P04_BANC_TB00_Rpt_02_TOTALI_PER_MESE') {
    $pdf = Join-Path $(if ($Foto) { $Foto } else { $tmp }) "$r.pdf"
    Prova "report $r in PDF" { $acc.DoCmd.OutputTo(3, $r, 'PDF Format (*.pdf)', $pdf, $false); (Get-Item $pdf).Length -gt 5000 }
  }
  Prova 'Chiudi chiude la finestra' { $m.Controls.Item('cmdChiudi').SetFocus(); [void]$acc.Run('CmdChiudi'); -not $acc.CurrentProject.AllForms.Item($F).IsLoaded }
}
finally {
  $db = $null; $m = $null; $schede = $null
  try { $acc.CloseCurrentDatabase() } catch {}; try { $acc.Quit(2) } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($acc); $acc = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Start-Sleep -Milliseconds 500; Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
"ESITO: $(if ($script:ko) { "ERRORE, $($script:ko) prove fallite su $($script:n)" } else { "OK, $($script:n) prove" })"
exit [int]($script:ko -gt 0)
