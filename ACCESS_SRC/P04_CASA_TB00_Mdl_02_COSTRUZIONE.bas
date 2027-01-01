Option Compare Database
Option Explicit
' =====================================================================
'  P04_CASA_TB00_Mdl_02_COSTRUZIONE - costruisce maschere e report del gestore.
'  Serve solo a 02_CREA_GE.ps1, che alla fine lo toglie: nel gestore consegnato non c'e'.
'  Colonna di una griglia: "CAMPO|Etichetta|larghezza cm|tipo|origine"
'    tipo: T testo, E euro, N numero, D data, K casella di spunta,
'          C combinata (origine = query#colonne#larghezze), V elenco di valori
' =====================================================================
Private Const BLU As Long = 8210719       ' RGB(31,73,125)
Private Const AZZURRO As Long = 16247773  ' RGB(221,235,247)
Private Const GRIGIO As Long = 15921906   ' RGB(242,242,242)
Private Const COMBO_BENI As String = "|C|P04_SPES_TB03_QrySlc_02_ELENCO#3#0;2500;2500"
Private mPasso As String

Private Function cm(ByVal x As Double) As Long
    cm = CLng(x * 567)
End Function

Public Function CompilaTutto() As Boolean
    DoCmd.RunCommand acCmdCompileAndSaveAllModules
    CompilaTutto = Application.IsCompiled
End Function

Public Function CostruisciTutto() As String
    On Error GoTo ERR_
    Dim mov As Variant, m As Variant, extra As String
    mov = Array("DATA_OPER|Data|2.3|D", "ANNO|Anno|1.3|N", "COD_SPESA|Codice|2.8|C|P04_SPES_TB02_QrySlc_02_ELENCO#3#2200;2200;4000", "DESCRIZIONE|Descrizione|6.5|T", _
        "USCITE|Uscite|2.2|E", "ENTRATE|Entrate|2.2|E", "AREA|Area|1.5|V|""SPES"";""IMU"";""TARI"";""BOLL"";""ASSI""", "ID_BENE|Bene|2.8" & COMBO_BENI, _
        "TIPO_OPER|Operazione|2.4|C|P04_SPES_TB04_QrySlc_01_ELENCO#2#1500;5000", "BANCA|Banca|2.6|T", "ALLEGATO|Zip documenti|5|T", "NOTE|Note|6|T", "RIFERIMENTO|Riferimento|2.8|T", "VACANZA|Vacanza|3.5|T", _
        "DA_VERIFICARE|Da verificare|2|K", "ATTIVO|Attivo|1.3|K")
    GrigliaMov "P04_SPES_TB01_Frm_01_MOVIMENTI", "P04_SPES_TB01_QrySlc_01_MOVIMENTI", mov, True
    GrigliaMov "P04_SPES_TB01_Frm_02_STORICO", "P04_SPES_TB01_QrySlc_02_STORICO", mov, False
    GrigliaMov "P04_SPES_TB01_Frm_05_DA_VERIFICARE", "P04_SPES_TB01_QrySlc_05_DA_VERIFICARE", mov, False
    Griglia "P04_SPES_TB01_Frm_03_TOTALI_PER_VOCE", "P04_SPES_TB01_QrySlc_03_TOTALI_PER_VOCE", Array("GRUPPO|Gruppo|3.5|T", "COD_SPESA|Codice|3|T", "DESCRIZIONE|Descrizione|9|T", "NUMERO|Numero|1.8|N", "TOTALE|Totale|2.8|E"), False, False
    Griglia "P04_SPES_TB01_Frm_04_CONFRONTO_ANNI", "P04_SPES_TB01_QrySlc_04_CONFRONTO_ANNI", ColonneAnni(), False, False
    Griglia "P04_CASA_TB00_Frm_02_SCADENZE", "P04_CASA_TB00_QrySlc_02_SCADENZE", Array("SCADENZA|Scadenza|2.4|D", "STATO|Stato|3.6|T", "AREA|Area|1.6|T", "BENE|Bene|3.5|T", "ANNO|Anno|1.4|N", "RATA|Rata|1.3|N", "IMPORTO|Importo|2.4|E", "NOTE|Note|8|T"), False, False
    Griglia "P04_SPES_TB02_Frm_01_CATEGORIE", "P04_SPES_TB02_QrySlc_01_CATEGORIE", Array("COD_SPESA|Codice|3|T", "DESCRIZIONE|Descrizione|5|T", "GRUPPO|Gruppo|3|V|""ALTRE"";""ASSICURAZIONI"";""BOLLI"";""CARBURANTI"";""CASA"";""IMPOSTE"";""MANUTENZIONE"";""TRASPORTI"";""UTENZE""", "AREA|Area|1.6|V|""SPES"";""IMU"";""TARI"";""BOLL"";""ASSI""", "ATTIVO|Attivo|1.3|K"), True, True
    Griglia "P04_SPES_TB03_Frm_01_BENI", "P04_SPES_TB03_QrySlc_01_BENI", Array("TIPO|Tipo|2.4|V|""AUTO"";""IMMOBILE""", "NOME|Nome|4|T", "IDENTIFICATIVO|Targa / dati catastali|4|T", "NOTE|Note|5|T", "ATTIVO|Attivo|1.3|K"), True, True
    For Each m In Array("IMU", "TARI", "BOLL", "ASSI")
        If m = "ASSI" Then extra = "COMPAGNIA|Compagnia|3|T~NUM_POLIZZA|N. polizza|3|T~" Else extra = ""
        Griglia "P04_" & m & "_TB01_Frm_01_RATE", "P04_" & m & "_TB01_QrySlc_01_RATE", Split("ANNO|Anno|1.4|N~ID_BENE|Bene|3.2" & COMBO_BENI & "~RATA|Rata|1.2|N~SCADENZA|Scadenza|2.4|D~IMPORTO|Importo|2.4|E~" & extra & "PAGATA|Pagata|1.5|K~DATA_PAGAMENTO|Pagata il|2.4|D~NOTE|Note|6|T~ATTIVO|Attivo|1.3|K", "~"), True, True
    Next
    MascheraPrincipale
    MascheraHelp
    ReportTabella "P04_SPES_TB01_Rpt_01_TOTALI_ANNO", "P04_SPES_TB01_QrySlc_03_TOTALI_PER_VOCE", "=""Spese di casa - totali per voce, anno "" & fAnno()", _
        Array("GRUPPO|Gruppo|3.5|T", "COD_SPESA|Codice|3|T", "DESCRIZIONE|Descrizione|8|T", "NUMERO|Numero|1.5|N", "TOTALE|Totale|2.6|E"), False
    ReportTabella "P04_SPES_TB01_Rpt_02_CONFRONTO_ANNI", "P04_SPES_TB01_QrySlc_04_CONFRONTO_ANNI", "=""Spese di casa - confronto degli anni""", ColonneAnni(), True
    CostruisciTutto = "OK"
    Exit Function
ERR_:
    CostruisciTutto = "ERRORE [" & mPasso & "] " & Err.Number & ": " & Err.Description
End Function

Private Function ColonneAnni() As Variant
    ColonneAnni = Array("ANNO|Anno|1.4|N", "IMU|IMU|2|E", "TARI|TARI|2|E", "BOLLI|Bolli|2|E", "ASSICURAZIONI|Assicuraz.|2.2|E", "CARBURANTI|Carburanti|2.2|E", _
        "MANUTENZIONE|Manutenz.|2.2|E", "TRASPORTI|Trasporti|2.2|E", "UTENZE|Utenze|2.2|E", "CASA|Casa|2|E", "ALTRE|Altre|2.2|E", "TOTALE|Totale|2.2|E", "TOT_ENTRATE|Entrate|2.2|E")
End Function

Private Function Formato(ByVal t As String) As String
    Formato = Switch(t = "E", "#,##0.00", t = "N", "0", t = "D", "dd/mm/yyyy", True, "")
End Function

Private Function Larg(ByVal s As String) As Double
    Larg = Val(s)      ' Val legge sempre il punto come decimale
End Function

Private Sub Salva(ByVal tipo As Integer, ByVal tmp As String, ByVal nome As String)
    DoCmd.Close tipo, tmp, acSaveYes
    DoCmd.Rename nome, tipo, tmp
End Sub

' Una griglia a foglio dati. Nessuna riga si elimina: si toglie la spunta ad Attivo (regola d'oro 7)
Private Sub Griglia(ByVal nome As String, ByVal origine As String, ByVal colonne As Variant, ByVal modifica As Boolean, ByVal aggiungi As Boolean, Optional ByVal movimenti As Boolean = False)
    Dim f As Form, i As Integer, p() As String, ex() As String, c As Control, e As Control, tipo As Integer
    mPasso = nome
    Set f = CreateForm()
    f.RecordSource = origine: f.Caption = nome: f.DefaultView = 2: f.AllowFormView = False
    f.AllowEdits = modifica: f.AllowAdditions = aggiungi: f.AllowDeletions = False
    f.DatasheetFontHeight = 9
    f.DatasheetAlternateBackColor = GRIGIO
    For i = LBound(colonne) To UBound(colonne)
        p = Split(colonne(i) & "||||", "|")
        tipo = Switch(p(3) = "K", acCheckBox, p(3) = "C" Or p(3) = "V", acComboBox, True, acTextBox)
        Set c = CreateControl(f.Name, tipo, acDetail, "", p(0), cm(4), cm(i * 0.6), cm(3), cm(0.5))
        c.Name = p(0)
        If tipo = acComboBox Then
            If p(3) = "C" Then
                ex = Split(p(4), "#")
                c.RowSourceType = "Table/Query": c.RowSource = ex(0): c.ColumnCount = CInt(ex(1)): c.ColumnWidths = ex(2): c.ListWidth = cm(14)
            Else
                c.RowSourceType = "Value List": c.RowSource = p(4)
            End If
            c.BoundColumn = 1: c.LimitToList = True: c.ListRows = 20
        ElseIf tipo = acTextBox Then
            If Len(Formato(p(3))) > 0 Then c.Format = Formato(p(3))
        End If
        Set e = CreateControl(f.Name, acLabel, acDetail, c.Name, "", 0, cm(i * 0.6), cm(3.5), cm(0.5))
        e.Caption = p(1)
        c.ColumnWidth = cm(Larg(p(2)))
        If p(0) = "ALLEGATO" Then c.OnDblClick = "=ApriDocumenti([ALLEGATO])": c.ControlTipText = "Doppio clic: apre lo zip o il documento"
        If p(0) = "ANNO" And aggiungi Then c.DefaultValue = "=fAnno()"
    Next
    If modifica Then f.BeforeUpdate = "=TimbraModifica([Form])"
    If movimenti Then
        f!COD_SPESA.AfterUpdate = "=AreaDaCategoria([Form])"
        If aggiungi Then f!DATA_OPER.DefaultValue = "=Date()": f!ANNO.DefaultValue = "=Year(Date())": f!DATA_OPER.AfterUpdate = "=AnnoDaData([Form])"
    End If
    Salva acForm, f.Name, nome
End Sub

Private Sub GrigliaMov(ByVal nome As String, ByVal origine As String, ByVal colonne As Variant, ByVal aggiungi As Boolean)
    Griglia nome, origine, colonne, True, aggiungi, True
End Sub

Private Function Etichetta(f As Form, ByVal sez As Integer, ByVal testo As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal colore As Long, ByVal corpo As Integer, Optional ByVal pagina As String = "") As Control
    Dim c As Control
    Set c = CreateControl(f.Name, acLabel, sez, pagina, "", cm(x), cm(y), cm(w), cm(h))
    c.Caption = testo: c.ForeColor = colore: c.FontSize = corpo: c.FontBold = True
    Set Etichetta = c
End Function

Private Sub Pulsante(f As Form, ByVal sez As Integer, ByVal nome As String, ByVal testo As String, ByVal azione As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, Optional ByVal pagina As String = "")
    Dim c As Control
    Set c = CreateControl(f.Name, acCommandButton, sez, pagina, "", cm(x), cm(y), cm(w), cm(0.7))
    c.Name = nome: c.Caption = testo: c.OnClick = azione: c.FontSize = 9
End Sub

' Griglia dentro una pagina: resta vuota, la carica MostraPagina leggendo il Tag
Private Sub Sotto(f As Form, ByVal nome As String, ByVal tag As String, ByVal pagina As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal verticale As Integer)
    Dim c As Control
    Set c = CreateControl(f.Name, acSubform, acDetail, pagina, "", cm(x), cm(y), cm(w), cm(h))
    c.Name = nome: c.Tag = tag
    c.HorizontalAnchor = acHorizontalAnchorBoth: c.VerticalAnchor = verticale
End Sub

Private Sub MascheraPrincipale()
    Dim f As Form, c As Control, t As Control, titoli As Variant, i As Integer, p As String, m As Variant, sv As Variant, lg As Double
    mPasso = "maschera principale"
    Set f = CreateForm()
    f.Caption = "Spese di casa": f.DefaultView = 0: f.Width = cm(29): f.AutoCenter = True
    f.RecordSelectors = False: f.NavigationButtons = False: f.DividingLines = False: f.ScrollBars = 0
    DoCmd.RunCommand acCmdFormHdrFtr
    f.Section(acHeader).BackColor = BLU: f.Section(acHeader).Height = cm(2.8): f.Section(acFooter).Height = 0
    f.Section(acDetail).BackColor = GRIGIO: f.Section(acDetail).Height = cm(15.5)
    Etichetta f, acHeader, "SPESE DI CASA", 0.3, 0.2, 6, 0.8, vbWhite, 16
    Etichetta f, acHeader, "Anno", 6.8, 0.35, 1.2, 0.5, vbWhite, 10
    Set c = CreateControl(f.Name, acComboBox, acHeader, "", "", cm(8.1), cm(0.3), cm(2), cm(0.6))
    c.Name = "cboAnno": c.RowSourceType = "Table/Query": c.LimitToList = True: c.ListRows = 26: c.AfterUpdate = "=CambiaAnno()"
    Etichetta f, acHeader, "Cerca", 10.6, 0.35, 1.3, 0.5, vbWhite, 10
    Set c = CreateControl(f.Name, acTextBox, acHeader, "", "", cm(12), cm(0.3), cm(5), cm(0.6))
    c.Name = "txtCerca": c.AfterUpdate = "=CambiaCerca()": c.ControlTipText = "Cerca in codice, descrizione, riferimento e note di tutti gli anni"
    Pulsante f, acHeader, "cmdAzzera", "Azzera", "=AzzeraCerca()", 17.2, 0.25, 1.8
    Etichetta f, acHeader, "Stampa", 19.3, 0.35, 1.5, 0.5, vbWhite, 10
    Set c = CreateControl(f.Name, acComboBox, acHeader, "", "", cm(20.9), cm(0.3), cm(3), cm(0.6))
    c.Name = "cboStampa": c.RowSourceType = "Value List": c.ColumnCount = 2: c.ColumnWidths = "0;" & cm(6): c.ListWidth = cm(6): c.LimitToList = True: c.AfterUpdate = "=StampaScelta()"
    Pulsante f, acHeader, "cmdExcel", "Excel", "=CmdExcel()", 24.2, 0.25, 1.5
    Pulsante f, acHeader, "cmdHelp", "?", "=HelpApri()", 25.9, 0.25, 0.8
    f!cmdHelp.FontBold = True: f!cmdHelp.FontSize = 12: f!cmdHelp.ControlTipText = "Aiuto collegato al gestore"
    Pulsante f, acHeader, "cmdChiudi", "Chiudi", "=CmdChiudi()", 26.8, 0.25, 1.8
    Set c = CreateControl(f.Name, acTextBox, acHeader, "", "", cm(0.3), cm(1.2), cm(28.3), cm(0.55))
    c.Name = "txtRiepilogo": c.ControlSource = "=fRiepilogo()": c.BackStyle = 0: c.BorderStyle = 0: c.ForeColor = AZZURRO: c.Locked = True: c.TabStop = False: c.FontSize = 10

    ' menu dei servizi, fisso: la cornice gialla (sotto i pulsanti) segna quello aperto
    sv = Split(Servizi(), "|"): lg = 28.3 / (UBound(sv) + 1)
    Set c = CreateControl(f.Name, acLabel, acHeader, "", "", 0, cm(1.87), cm(lg - 0.04), cm(0.86))
    c.Name = "lblCornice": c.Caption = " ": c.BackStyle = 1: c.BackColor = RGB(255, 213, 79): c.Tag = cm(0.08)
    For i = 0 To UBound(sv)
        Set c = CreateControl(f.Name, acCommandButton, acHeader, "", "", cm(0.3 + i * lg), cm(1.95), cm(lg - 0.2), cm(0.7))
        c.Name = "cmdServ" & i: c.Caption = sv(i): c.OnClick = "=ApriServizio(" & i & ")": c.FontBold = True: c.ForeColor = BLU: c.FontSize = 9
    Next

    titoli = Array("Scadenze", "Movimenti", "IMU", "TARI", "Bolli auto", "Assicurazioni", "Totali per voce", "Confronto anni", "Da verificare", "Beni e categorie")
    Set t = CreateControl(f.Name, acTabCtl, acDetail, "", "", cm(0.2), cm(0.2), cm(28.6), cm(15.1))
    t.Name = "tabPag": t.HorizontalAnchor = acHorizontalAnchorBoth: t.VerticalAnchor = acVerticalAnchorBoth
    For i = 2 To UBound(titoli): t.Pages.Add: Next
    For i = 0 To UBound(titoli): t.Pages(i).Caption = titoli(i): Next
    ' servizio di ogni pagina, nell'ordine dei titoli
    p = "0,0,1,1,2,2,3,3,0,4 SENZA_ANNO"
    For i = 0 To UBound(titoli): t.Pages(i).Tag = Split(p, ",")(i): Next
    t.OnChange = "=MostraPagina()"
    Sotto f, "sfScadenze", "P04_CASA_TB00_Frm_02_SCADENZE", t.Pages(0).Name, 0.5, 1.2, 28, 13.8, acVerticalAnchorBoth
    Sotto f, "sfMovimenti", "P04_SPES_TB01_Frm_01_MOVIMENTI", t.Pages(1).Name, 0.5, 1.2, 28, 13.8, acVerticalAnchorBoth
    i = 2
    For Each m In Array("IMU", "TARI", "BOLL", "ASSI")
        p = t.Pages(i).Name
        Etichetta f, acDetail, "Rate e scadenze", 0.5, 1.25, 6, 0.6, BLU, 11, p
        Pulsante f, acDetail, "cmdPaga_" & m, "Registra pagamento", "=CmdPaga(""" & m & """)", 7, 1.2, 4, p
        Pulsante f, acDetail, "cmdPrepara_" & m, "Prepara anno", "=CmdPrepara(""" & m & """)", 11.2, 1.2, 3.2, p
        Pulsante f, acDetail, "cmdDocumenti_" & m, "Apri documenti", "=CmdDocumenti(""" & m & """)", 14.6, 1.2, 3.4, p
        f.Controls("cmdDocumenti_" & m).ControlTipText = "Apre lo zip con F24, ricevuta e calcolo della rata scelta. Non cambia i dati"
        Sotto f, "sfRate_" & m, "P04_" & m & "_TB01_Frm_01_RATE", p, 0.5, 2.1, 28, 5, acVerticalAnchorTop
        Etichetta f, acDetail, "Pagamenti di tutti gli anni", 0.5, 7.4, 8, 0.6, BLU, 11, p
        Set c = CreateControl(f.Name, acTextBox, acDetail, p, "", cm(9), cm(7.4), cm(1.5), cm(0.5))
        c.Name = "txtArea_" & m: c.ControlSource = "=""" & m & """": c.Visible = False
        Sotto f, "sfStorico_" & m, "P04_SPES_TB01_Frm_02_STORICO|txtArea_" & m & "|AREA", p, 0.5, 8.1, 28, 6.9, acVerticalAnchorBoth
        i = i + 1
    Next
    Sotto f, "sfTotali", "P04_SPES_TB01_Frm_03_TOTALI_PER_VOCE", t.Pages(6).Name, 0.5, 1.2, 28, 13.8, acVerticalAnchorBoth
    Sotto f, "sfAnni", "P04_SPES_TB01_Frm_04_CONFRONTO_ANNI", t.Pages(7).Name, 0.5, 1.2, 28, 13.8, acVerticalAnchorBoth
    Sotto f, "sfVerifica", "P04_SPES_TB01_Frm_05_DA_VERIFICARE", t.Pages(8).Name, 0.5, 1.2, 28, 13.8, acVerticalAnchorBoth
    Etichetta f, acDetail, "Automobili e immobili", 0.5, 1.25, 8, 0.6, BLU, 11, t.Pages(9).Name
    Sotto f, "sfBeni", "P04_SPES_TB03_Frm_01_BENI", t.Pages(9).Name, 0.5, 2, 28, 5, acVerticalAnchorTop
    Etichetta f, acDetail, "Categorie di spesa", 0.5, 7.4, 8, 0.6, BLU, 11, t.Pages(9).Name
    Sotto f, "sfCategorie", "P04_SPES_TB02_Frm_01_CATEGORIE", t.Pages(9).Name, 0.5, 8.1, 28, 6.9, acVerticalAnchorBoth
    f.OnLoad = "=Avvio()"
    Salva acForm, f.Name, "P04_CASA_TB00_Frm_01_GESTIONE"
End Sub

' Finestra dell'help (regola 5.2.14): resta aperta accanto al gestore; il codice sta in P04_CASA_TB00_Mdl_03_HELP
Private Sub MascheraHelp()
    Dim f As Form, c As Control, n As Variant, p() As String
    mPasso = "help"
    Set f = CreateForm()
    f.Caption = "Aiuto - Spese di casa": f.DefaultView = 0: f.PopUp = True: f.Width = cm(13): f.Section(acDetail).Height = cm(15): f.Section(acDetail).BackColor = GRIGIO
    f.RecordSelectors = False: f.NavigationButtons = False: f.DividingLines = False: f.ScrollBars = 0
    Etichetta f, acDetail, "Cerca", 0.2, 0.25, 1.3, 0.5, BLU, 10
    ' nome|tipo|x|y|larghezza|altezza
    For Each n In Array("txtFiltro|T|1.6|0.2|9.6|0.6", "lstServizi|L|0.2|1.6|7.6|3.1", "lstVoci|L|0.2|4.8|12.6|4.4", "txtVoce|T|0.2|9.4|12.6|0.65", "txtCambia|T|3.4|10.2|2|0.5", "txtTesto|T|0.2|11.5|12.6|3.3")
        p = Split(n, "|")
        Set c = CreateControl(f.Name, IIf(p(1) = "L", acListBox, acTextBox), acDetail, "", "", cm(Val(p(2))), cm(Val(p(3))), cm(Val(p(4))), cm(Val(p(5))))
        c.Name = p(0): c.FontSize = 10
        If p(1) = "T" And p(0) <> "txtFiltro" Then c.Locked = True
    Next
    f!txtFiltro.OnChange = "=HelpScrive()": f!txtFiltro.ControlTipText = "Una domanda o pezzi di parola: come pago l'imu, targa, excel"
    f!lstServizi.RowSource = "HELP_QrySlc07_SERVIZI": f!lstServizi.AfterUpdate = "=HelpServizio([lstServizi])"
    f!lstVoci.ColumnCount = 3: f!lstVoci.ColumnWidths = "0;" & cm(4.6) & ";" & cm(7.4): f!lstVoci.BoundColumn = 1: f!lstVoci.FontSize = 9: f!lstVoci.AfterUpdate = "=HelpVoce([lstVoci])"
    f!txtVoce.FontSize = 12: f!txtVoce.FontBold = True: f!txtCambia.FontBold = True: f!txtTesto.ScrollBars = 2
    Pulsante f, acDetail, "cmdPulisci", "X", "=HelpPulisci()", 11.4, 0.15, 1.4
    Pulsante f, acDetail, "cmdApri", "Apri nel gestore", "=HelpApriServizio()", 8.2, 1.6, 4.6
    Pulsante f, acDetail, "cmdSinonimi", "Sinonimi", "=HelpSinonimi()", 8.2, 2.5, 4.6
    Pulsante f, acDetail, "cmdEspandi", "Apri tutti", "=HelpEspandi(True)", 8.2, 3.4, 2.2
    Pulsante f, acDetail, "cmdRiduci", "Chiudi tutti", "=HelpEspandi(False)", 10.5, 3.4, 2.3
    Set c = CreateControl(f.Name, acSubform, acDetail, "", "", cm(0.2), cm(4.8), cm(12.6), cm(10))
    c.Name = "sfSinonimi": c.SourceObject = "AAA_HELP_Frm03_ARGOMENTI"
    For Each n In Array("cmdEspandi", "cmdRiduci", "sfSinonimi"): f.Controls(n).Visible = False: Next
    Etichetta(f, acDetail, " ", 0.2, 0.95, 12.6, 0.5, BLU, 9).Name = "lblTrovate"
    Etichetta f, acDetail, "Cambia i dati?", 0.2, 10.25, 3.1, 0.5, BLU, 10
    Etichetta(f, acDetail, " ", 0.2, 10.85, 12.6, 0.5, vbBlue, 9).Name = "lblDove"
    f.OnLoad = "=HelpCarica()": f.OnUnload = "=HelpScolora()": f.OnTimer = "=HelpTimer()": f.TimerInterval = 500
    Salva acForm, f.Name, "P04_CASA_TB00_Frm_03_HELP"
End Sub

' Report a tabella con il totale delle colonne in euro
Private Sub ReportTabella(ByVal nome As String, ByVal origine As String, ByVal titolo As String, ByVal colonne As Variant, ByVal orizzontale As Boolean)
    Dim r As Report, i As Integer, p() As String, x As Double, w As Double, c As Control, larghezza As Double
    mPasso = nome
    Set r = CreateReport()
    r.RecordSource = origine: r.Caption = nome
    If orizzontale Then r.Printer.Orientation = acPRORLandscape
    r.Printer.LeftMargin = cm(1): r.Printer.RightMargin = cm(1): r.Printer.TopMargin = cm(1): r.Printer.BottomMargin = cm(1)
    DoCmd.RunCommand acCmdReportHdrFtr
    For i = LBound(colonne) To UBound(colonne): larghezza = larghezza + Larg(Split(colonne(i), "|")(2)): Next
    Set c = CreateReportControl(r.Name, acTextBox, acHeader, "", "", 0, 0, cm(larghezza), cm(0.9))
    c.ControlSource = titolo: c.FontSize = 14: c.FontBold = True: c.ForeColor = BLU: c.BorderStyle = 0
    For i = LBound(colonne) To UBound(colonne)
        p = Split(colonne(i), "|"): w = Larg(p(2))
        Set c = CreateReportControl(r.Name, acLabel, acPageHeader, "", "", cm(x), 0, cm(w - 0.05), cm(0.5))
        c.Caption = p(1): c.FontBold = True: c.FontSize = 8: If p(3) = "E" Or p(3) = "N" Then c.TextAlign = 3
        Set c = CreateReportControl(r.Name, acTextBox, acDetail, "", p(0), cm(x), 0, cm(w - 0.05), cm(0.45))
        c.FontSize = 8: c.BorderStyle = 0: If Len(Formato(p(3))) > 0 Then c.Format = Formato(p(3)): c.TextAlign = 3
        If p(3) = "E" Then
            Set c = CreateReportControl(r.Name, acTextBox, acFooter, "", "", cm(x), cm(0.1), cm(w - 0.05), cm(0.5))
            c.ControlSource = "=Sum([" & p(0) & "])": c.Format = "#,##0.00": c.FontSize = 8: c.FontBold = True: c.TextAlign = 3: c.BorderStyle = 0
        End If
        x = x + w
    Next
    Set c = CreateReportControl(r.Name, acTextBox, acPageFooter, "", "", 0, 0, cm(larghezza), cm(0.45))
    c.ControlSource = "=""Stampato il "" & Format(Date(),""dd/mm/yyyy"") & ""  -  pagina "" & [Page] & "" di "" & [Pages]": c.FontSize = 7: c.BorderStyle = 0
    r.Section(acHeader).Height = cm(1): r.Section(acHeader).BackColor = vbWhite: r.Section(acPageHeader).BackColor = AZZURRO: r.Section(acFooter).Height = cm(0.7)
    r.Section(acPageHeader).Height = cm(0.6): r.Section(acDetail).Height = cm(0.47): r.Section(acPageFooter).Height = cm(0.5)
    r.Width = cm(larghezza)
    Salva acReport, r.Name, nome
End Sub