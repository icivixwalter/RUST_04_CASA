Option Compare Database
Option Explicit
' =====================================================================
'  P04_BANC_TB00_Mdl_02_COSTRUZIONE - costruisce maschere e report del gestore.
'  Serve solo a 02_CREA_GE.ps1, che alla fine lo toglie: nel gestore consegnato non c'e'.
'  Colonna di una griglia: "CAMPO|Etichetta|larghezza cm|tipo"
'    tipo: T testo, E euro, N numero, D data, K casella di spunta, C combinata dei tipi; con "!" il campo e' bloccato
' =====================================================================
Private Const BLU As Long = 8210719       ' RGB(31,73,125)
Private Const AZZURRO As Long = 16247773  ' RGB(221,235,247)
Private Const GRIGIO As Long = 15921906   ' RGB(242,242,242)
Private mPasso As String

Private Function cm(ByVal x As Double) As Long
    cm = CLng(x * 567)
End Function

Public Function CompilaTutto() As Boolean
    DoCmd.RunCommand acCmdCompileAndSaveAllModules
    CompilaTutto = Application.IsCompiled
End Function

' conti = "PST|Poste;FNC|Fineco;INT|Intesa"
Public Function CostruisciTutto(ByVal conti As String) As String
    Dim mov As Variant, tipi As Variant, mesi As Variant, c As Variant
    On Error GoTo ERR_
    ' cio' che viene dalla banca e' bloccato: si cambiano solo tipo, note, da verificare e attivo
    mov = Array("CHIAVE|Chiave|5.4|T!", "CONTO|Conto|1.4|T!", "DATA_CONTABILE|Data contabile|2.6|D!", "DATA_VALUTA|Data valuta|2.3|D!", "USCITE|Uscite|2.1|E!", "ENTRATE|Entrate|2.1|E!", "TIPO|Tipo|2.7|C", _
        "DESCRIZIONE|Descrizione|9|T!", "DESCRIZIONE_ESTESA|Descrizione estesa|6|T!", "NOTE|Note|4|T", "RIF_BANCA|Riferimento della banca|5|T!", "CARTA|Carta|2.2|T!", "DA_VERIFICARE|Da verificare|2.3|K", "ATTIVO|Attivo|1.3|K", "ORIGINE|File di origine|6|T!", "RIGA_ORIGINE|Riga|1.3|N!")
    tipi = Array("CONTO|Conto|1.6|T", "TIPO|Tipo|3|T", "DESCRIZIONE|Descrizione|6|T", "NUMERO|Numero|1.8|N", "TOT_USCITE|Uscite|3|E", "TOT_ENTRATE|Entrate|3|E")
    mesi = Array("CONTO|Conto|1.6|T", "ANNO|Anno|1.6|N", "MESE|Mese|1.6|N", "NUMERO|Numero|1.8|N", "TOT_USCITE|Uscite|3|E", "TOT_ENTRATE|Entrate|3|E", "DIFFERENZA|Differenza|3|E")
    For Each c In Split(conti, ";")
        Griglia "P04_" & Split(c, "|")(0) & "_TB01_Frm_01_MOVIMENTI", "P04_" & Split(c, "|")(0) & "_TB01_QrySlc_01_MOVIMENTI", mov, True, False
    Next
    Griglia "P04_BANC_TB00_Frm_02_RIEPILOGO", "P04_BANC_TB00_QrySlc_07_RIEPILOGO", Array("CONTO|Conto|1.6|T", "BANCA|Banca|2.2|T", "TITOLO|Titolo|6|T", "INTESTATARI|Intestatari|4.5|T", "NUMERO|Movimenti|2.1|N", "DAL|Dal|2.4|D", "AL|Al|2.4|D", "TOT_USCITE|Uscite|2.6|E", "TOT_ENTRATE|Entrate|2.6|E", "DIFFERENZA|Differenza|2.6|E"), False, False
    Griglia "P04_BANC_TB00_Frm_03_MOVIMENTI", "P04_BANC_TB00_QrySlc_03_MOVIMENTI", mov, False, False
    Griglia "P04_BANC_TB00_Frm_04_TOTALI_PER_TIPO", "P04_BANC_TB00_QrySlc_04_TOTALI_PER_TIPO", tipi, False, False
    Griglia "P04_BANC_TB00_Frm_05_TOTALI_PER_MESE", "P04_BANC_TB00_QrySlc_05_TOTALI_PER_MESE", mesi, False, False
    Griglia "P04_BANC_TB00_Frm_06_DA_VERIFICARE", "P04_BANC_TB00_QrySlc_06_DA_VERIFICARE", mov, False, False
    Griglia "P04_BANC_TB01_Frm_01_CONTI", "P04_BANC_TB01_QrySlc_01_CONTI", Array("CONTO|Conto|1.6|T!", "BANCA|Banca|3|T", "TITOLO|Titolo|8|T", "IBAN|IBAN|7|T", "NOTE|Note|6|T"), True, False
    Griglia "P04_BANC_TB02_Frm_01_INTESTATARI", "P04_BANC_TB02_QrySlc_01_INTESTATARI", Array("CONTO|Conto|1.6|T", "SIGLA|Sigla|4|T", "RUOLO|Ruolo|4|T", "NOTE|Note|8|T", "ATTIVO|Attivo|1.3|K"), True, True
    Griglia "P04_BANC_TB03_Frm_01_TIPI", "P04_BANC_TB03_QrySlc_01_TIPI", Array("ORDINE|Ordine|1.6|N", "TIPO|Tipo|3|T", "DESCRIZIONE|Descrizione|7|T", "MODELLI|Riconosciuto da|10|T", "NOTE|Note|4|T", "ATTIVO|Attivo|1.3|K"), True, True
    Griglia "P04_BANC_TB04_Frm_01_ESTRATTI", "P04_BANC_TB04_QrySlc_01_ESTRATTI", Array("CONTO|Conto|1.6|T!", "ORIGINE|File|8.5|T!", "DAL|Dal|2.3|D!", "AL|Al|2.3|D!", "SALDO_INIZIALE|Saldo iniziale|2.6|E!", "TOT_ENTRATE|Entrate|2.4|E!", "TOT_USCITE|Uscite|2.4|E!", "SALDO_FINALE|Saldo finale|2.6|E!", "RIGHE|Righe|1.4|N!", "AGGIUNTE|Aggiunte|1.8|N!", "NOTE|Note|4|T"), True, False
    MascheraPrincipale Split(conti, ";")
    ReportTabella "P04_BANC_TB00_Rpt_01_TOTALI_PER_TIPO", "P04_BANC_TB00_QrySlc_04_TOTALI_PER_TIPO", "=""Conti bancari - totali per tipo, "" & fPeriodo()", tipi
    ReportTabella "P04_BANC_TB00_Rpt_02_TOTALI_PER_MESE", "P04_BANC_TB00_QrySlc_05_TOTALI_PER_MESE", "=""Conti bancari - totali per mese, "" & fPeriodo()", mesi
    CostruisciTutto = "OK"
    Exit Function
ERR_:
    CostruisciTutto = "ERRORE [" & mPasso & "] " & Err.Number & ": " & Err.Description
End Function

Private Function Formato(ByVal t As String) As String
    Formato = Switch(t = "E", "#,##0.00", t = "N", "0", t = "D", "dd/mm/yyyy", True, "")
End Function

Private Sub Salva(ByVal tipo As Integer, ByVal tmp As String, ByVal nome As String)
    DoCmd.Close tipo, tmp, acSaveYes
    DoCmd.Rename nome, tipo, tmp
End Sub

' Una griglia a foglio dati. Nessuna riga si elimina: si toglie la spunta ad Attivo (regola d'oro 7)
Private Sub Griglia(ByVal nome As String, ByVal origine As String, ByVal colonne As Variant, ByVal modifica As Boolean, ByVal aggiungi As Boolean)
    Dim f As Form, i As Integer, p() As String, t As String, c As Control, e As Control, tipo As Integer
    mPasso = nome
    Set f = CreateForm()
    f.RecordSource = origine: f.Caption = nome: f.DefaultView = 2: f.AllowFormView = False
    f.AllowEdits = modifica: f.AllowAdditions = aggiungi: f.AllowDeletions = False
    f.DatasheetFontHeight = 9
    f.DatasheetAlternateBackColor = GRIGIO
    For i = LBound(colonne) To UBound(colonne)
        p = Split(colonne(i), "|"): t = Left(p(3), 1)
        If t = "C" And Not modifica Then t = "T"
        tipo = Switch(t = "K", acCheckBox, t = "C", acComboBox, True, acTextBox)
        Set c = CreateControl(f.Name, tipo, acDetail, "", p(0), cm(4), cm(i * 0.6), cm(3), cm(0.5))
        c.Name = p(0)
        If t = "C" Then
            c.RowSourceType = "Table/Query": c.RowSource = "P04_BANC_TB03_QrySlc_02_ELENCO": c.ColumnCount = 2: c.ColumnWidths = cm(3) & ";" & cm(6): c.ListWidth = cm(9.5)
            c.BoundColumn = 1: c.LimitToList = True: c.ListRows = 20
        ElseIf tipo = acTextBox Then
            If Len(Formato(t)) > 0 Then c.Format = Formato(t)
        End If
        If Right(p(3), 1) = "!" Then c.Locked = True
        Set e = CreateControl(f.Name, acLabel, acDetail, c.Name, "", 0, cm(i * 0.6), cm(3.5), cm(0.5))
        e.Caption = p(1)
        c.ColumnWidth = cm(Val(p(2)))
    Next
    If modifica Then f.BeforeUpdate = "=TimbraModifica([Form])"
    Salva acForm, f.Name, nome
End Sub

Private Sub Etichetta(f As Form, ByVal sez As Integer, ByVal testo As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal colore As Long, ByVal corpo As Integer, Optional ByVal pagina As String = "")
    Dim c As Control
    Set c = CreateControl(f.Name, acLabel, sez, pagina, "", cm(x), cm(y), cm(w), cm(h))
    c.Caption = testo: c.ForeColor = colore: c.FontSize = corpo: c.FontBold = True
End Sub

Private Sub Pulsante(f As Form, ByVal nome As String, ByVal testo As String, ByVal azione As String, ByVal x As Double, ByVal w As Double)
    Dim c As Control
    Set c = CreateControl(f.Name, acCommandButton, acHeader, "", "", cm(x), cm(0.25), cm(w), cm(0.7))
    c.Name = nome: c.Caption = testo: c.OnClick = azione: c.FontSize = 9
End Sub

' Griglia dentro una pagina: resta vuota, la carica MostraPagina leggendo il Tag
Private Sub Sotto(f As Form, ByVal nome As String, ByVal tag As String, ByVal pagina As String, ByVal y As Double, ByVal h As Double, ByVal verticale As Integer)
    Dim c As Control
    Set c = CreateControl(f.Name, acSubform, acDetail, pagina, "", cm(0.5), cm(y), cm(28), cm(h))
    c.Name = nome: c.Tag = tag
    c.HorizontalAnchor = acHorizontalAnchorBoth: c.VerticalAnchor = verticale
End Sub

Private Sub MascheraPrincipale(ByVal conti As Variant)
    Dim f As Form, c As Control, t As Control, titoli As String, tt As Variant, i As Integer, n As Integer, sv As Variant, lg As Double
    mPasso = "maschera principale"
    Set f = CreateForm()
    f.Caption = "Conti bancari": f.DefaultView = 0: f.Width = cm(29): f.AutoCenter = True
    f.RecordSelectors = False: f.NavigationButtons = False: f.DividingLines = False: f.ScrollBars = 0
    DoCmd.RunCommand acCmdFormHdrFtr
    f.Section(acHeader).BackColor = BLU: f.Section(acHeader).Height = cm(2.8): f.Section(acFooter).Height = 0
    f.Section(acDetail).BackColor = GRIGIO: f.Section(acDetail).Height = cm(15)
    Etichetta f, acHeader, "CONTI BANCARI", 0.3, 0.2, 6, 0.8, vbWhite, 16
    Etichetta f, acHeader, "Anno", 6.8, 0.35, 1.2, 0.5, vbWhite, 10
    Set c = CreateControl(f.Name, acComboBox, acHeader, "", "", cm(8.1), cm(0.3), cm(2), cm(0.6))
    c.Name = "cboAnno": c.RowSourceType = "Table/Query": c.ColumnCount = 2: c.ColumnWidths = "0;" & cm(2): c.LimitToList = True: c.ListRows = 26: c.AfterUpdate = "=CambiaAnno()"
    Etichetta f, acHeader, "Cerca", 10.6, 0.35, 1.3, 0.5, vbWhite, 10
    Set c = CreateControl(f.Name, acTextBox, acHeader, "", "", cm(12), cm(0.3), cm(5), cm(0.6))
    c.Name = "txtCerca": c.AfterUpdate = "=CambiaCerca()": c.ControlTipText = "Cerca in chiave, tipo, descrizione e note, nell'anno scelto"
    Pulsante f, "cmdAzzera", "Azzera", "=AzzeraCerca()", 17.2, 1.8
    Etichetta f, acHeader, "Stampa", 19.3, 0.35, 1.5, 0.5, vbWhite, 10
    Set c = CreateControl(f.Name, acComboBox, acHeader, "", "", cm(20.9), cm(0.3), cm(3.8), cm(0.6))
    c.Name = "cboStampa": c.RowSourceType = "Value List": c.ColumnCount = 2: c.ColumnWidths = "0;" & cm(6): c.ListWidth = cm(6): c.LimitToList = True: c.AfterUpdate = "=StampaScelta()"
    Pulsante f, "cmdExcel", "Excel", "=CmdExcel()", 25.1, 1.6
    Pulsante f, "cmdChiudi", "Chiudi", "=CmdChiudi()", 26.8, 1.8
    Set c = CreateControl(f.Name, acTextBox, acHeader, "", "", cm(0.3), cm(1.2), cm(28.3), cm(0.55))
    c.Name = "txtRiepilogo": c.ControlSource = "=fRiepilogo()": c.BackStyle = 0: c.BorderStyle = 0: c.ForeColor = AZZURRO: c.Locked = True: c.TabStop = False: c.FontSize = 9

    ' menu dei servizi, fisso: la cornice gialla (sotto i pulsanti) segna quello aperto
    sv = Split(Servizi(), "|"): lg = 28.3 / (UBound(sv) + 1)
    Set c = CreateControl(f.Name, acLabel, acHeader, "", "", 0, cm(1.87), cm(lg - 0.04), cm(0.86))
    c.Name = "lblCornice": c.Caption = " ": c.BackStyle = 1: c.BackColor = RGB(255, 213, 79): c.Tag = cm(0.08)
    For i = 0 To UBound(sv)
        Set c = CreateControl(f.Name, acCommandButton, acHeader, "", "", cm(0.3 + i * lg), cm(1.95), cm(lg - 0.2), cm(0.7))
        c.Name = "cmdServ" & i: c.Caption = sv(i): c.OnClick = "=ApriServizio(" & i & ")": c.FontBold = True: c.ForeColor = BLU: c.FontSize = 9
    Next

    titoli = "Riepilogo|Tutti i conti"
    For i = 0 To UBound(conti): titoli = titoli & "|" & Split(conti(i), "|")(1): Next
    tt = Split(titoli & "|Totali per tipo|Totali per mese|Da verificare|Conti e intestatari|Tipi di operazione|File importati", "|")
    Set t = CreateControl(f.Name, acTabCtl, acDetail, "", "", cm(0.2), cm(0.2), cm(28.6), cm(14.6))
    t.Name = "tabPag": t.HorizontalAnchor = acHorizontalAnchorBoth: t.VerticalAnchor = acVerticalAnchorBoth
    For i = 2 To UBound(tt): t.Pages.Add: Next
    For i = 0 To UBound(tt): t.Pages(i).Caption = tt(i): Next
    t.OnChange = "=MostraPagina()"
    n = 3 + UBound(conti)       ' prima pagina dopo quelle dei conti
    Sotto f, "sfRiepilogo", "P04_BANC_TB00_Frm_02_RIEPILOGO", t.Pages(0).Name, 1.2, 13.3, acVerticalAnchorBoth
    Sotto f, "sfTutti", "P04_BANC_TB00_Frm_03_MOVIMENTI", t.Pages(1).Name, 1.2, 13.3, acVerticalAnchorBoth
    ' il Tag dice il servizio della pagina (da 0) e, con MOV, che la ricerca vale li'
    t.Pages(0).Tag = "0": t.Pages(1).Tag = "0 MOV"
    t.Pages(n).Tag = "1": t.Pages(n + 1).Tag = "1": t.Pages(n + 2).Tag = "2": t.Pages(n + 5).Tag = "2 SENZA_ANNO"
    t.Pages(n + 3).Tag = "3 SENZA_ANNO": t.Pages(n + 4).Tag = "3 SENZA_ANNO"
    For i = 0 To UBound(conti)
        Sotto f, "sfMov_" & Split(conti(i), "|")(0), "P04_" & Split(conti(i), "|")(0) & "_TB01_Frm_01_MOVIMENTI", t.Pages(2 + i).Name, 1.2, 13.3, acVerticalAnchorBoth
        t.Pages(2 + i).Tag = "0 MOV"
    Next
    Sotto f, "sfTipo", "P04_BANC_TB00_Frm_04_TOTALI_PER_TIPO", t.Pages(n).Name, 1.2, 13.3, acVerticalAnchorBoth
    Sotto f, "sfMese", "P04_BANC_TB00_Frm_05_TOTALI_PER_MESE", t.Pages(n + 1).Name, 1.2, 13.3, acVerticalAnchorBoth
    Sotto f, "sfVerifica", "P04_BANC_TB00_Frm_06_DA_VERIFICARE", t.Pages(n + 2).Name, 1.2, 13.3, acVerticalAnchorBoth
    Etichetta f, acDetail, "Coordinate bancarie", 0.5, 1.25, 8, 0.6, BLU, 11, t.Pages(n + 3).Name
    Sotto f, "sfConti", "P04_BANC_TB01_Frm_01_CONTI", t.Pages(n + 3).Name, 2, 4.5, acVerticalAnchorTop
    Etichetta f, acDetail, "Intestatari", 0.5, 6.9, 8, 0.6, BLU, 11, t.Pages(n + 3).Name
    Sotto f, "sfIntestatari", "P04_BANC_TB02_Frm_01_INTESTATARI", t.Pages(n + 3).Name, 7.6, 6.9, acVerticalAnchorBoth
    Sotto f, "sfTipi", "P04_BANC_TB03_Frm_01_TIPI", t.Pages(n + 4).Name, 1.2, 13.3, acVerticalAnchorBoth
    Sotto f, "sfEstratti", "P04_BANC_TB04_Frm_01_ESTRATTI", t.Pages(n + 5).Name, 1.2, 13.3, acVerticalAnchorBoth
    f.OnLoad = "=Avvio()"
    Salva acForm, f.Name, "P04_BANC_TB00_Frm_01_GESTIONE"
End Sub

' Report a tabella con il totale delle colonne in euro
Private Sub ReportTabella(ByVal nome As String, ByVal origine As String, ByVal titolo As String, ByVal colonne As Variant)
    Dim r As Report, i As Integer, p() As String, x As Double, w As Double, c As Control, larghezza As Double
    mPasso = nome
    Set r = CreateReport()
    r.RecordSource = origine: r.Caption = nome
    r.Printer.LeftMargin = cm(1): r.Printer.RightMargin = cm(1): r.Printer.TopMargin = cm(1): r.Printer.BottomMargin = cm(1)
    DoCmd.RunCommand acCmdReportHdrFtr
    larghezza = 18.5
    Set c = CreateReportControl(r.Name, acTextBox, acHeader, "", "", 0, 0, cm(larghezza), cm(0.9))
    c.ControlSource = titolo: c.FontSize = 14: c.FontBold = True: c.ForeColor = BLU: c.BorderStyle = 0
    For i = LBound(colonne) To UBound(colonne)
        p = Split(colonne(i), "|"): w = Val(p(2))
        Set c = CreateReportControl(r.Name, acLabel, acPageHeader, "", "", cm(x), 0, cm(w - 0.05), cm(0.5))
        c.Caption = p(1): c.FontBold = True: c.FontSize = 9: If p(3) = "E" Or p(3) = "N" Then c.TextAlign = 3
        Set c = CreateReportControl(r.Name, acTextBox, acDetail, "", p(0), cm(x), 0, cm(w - 0.05), cm(0.5))
        c.FontSize = 9: c.BorderStyle = 0: If Len(Formato(p(3))) > 0 Then c.Format = Formato(p(3)): c.TextAlign = 3
        If p(3) = "E" Then
            Set c = CreateReportControl(r.Name, acTextBox, acFooter, "", "", cm(x), cm(0.1), cm(w - 0.05), cm(0.5))
            c.ControlSource = "=Sum([" & p(0) & "])": c.Format = "#,##0.00": c.FontSize = 9: c.FontBold = True: c.TextAlign = 3: c.BorderStyle = 0
        End If
        x = x + w
    Next
    Set c = CreateReportControl(r.Name, acTextBox, acPageFooter, "", "", 0, 0, cm(larghezza), cm(0.45))
    c.ControlSource = "=""Stampato il "" & Format(Date(),""dd/mm/yyyy"") & ""  -  pagina "" & [Page] & "" di "" & [Pages]": c.FontSize = 7: c.BorderStyle = 0
    r.Section(acHeader).Height = cm(1): r.Section(acHeader).BackColor = vbWhite: r.Section(acPageHeader).BackColor = AZZURRO: r.Section(acFooter).Height = cm(0.7)
    r.Section(acPageHeader).Height = cm(0.6): r.Section(acDetail).Height = cm(0.52): r.Section(acPageFooter).Height = cm(0.5)
    r.Width = cm(larghezza)
    Salva acReport, r.Name, nome
End Sub
