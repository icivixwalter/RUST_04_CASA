Option Compare Database
Option Explicit
' =====================================================================
'  P04_CASA_TB00_Mdl_01_CORE - il codice del gestore 04_CASA_GE.mdb
'  Anno e ricerca correnti, collegamento al proprietario, pagamento delle rate.
'  Le query sono oggetti del database (regola 5.1.7): qui si chiamano per nome.
' =====================================================================
Private Const DATI_NOME As String = "04_CASA_DATI.mdb"
Private Const FRM As String = "P04_CASA_TB00_Frm_01_GESTIONE"
Private mAnno As Integer
Private mCerca As String
Private mBlocca As Boolean      ' vero mentre VaiPagina cambia le linguette
Private mUlt(0 To 9) As Integer  ' ultima pagina vista di ogni servizio, piu' uno (0 = mai aperto)

' Anno di lavoro (all'avvio quello di oggi): lo usano le query
Public Function fAnno() As Integer
    If mAnno = 0 Then mAnno = Year(Date)
    fAnno = mAnno
End Function

' Testo cercato: se non e' vuoto l'elenco dei movimenti cerca in tutti gli anni
Public Function fCerca() As String
    fCerca = mCerca
End Function

Public Function ImpostaAnno(ByVal anno As Variant) As Integer
    If IsNumeric(anno) Then mAnno = CInt(anno)
    ImpostaAnno = fAnno()
End Function

Public Function ImpostaCerca(ByVal testo As Variant) As String
    mCerca = Trim(Nz(testo, ""))
    ImpostaCerca = mCerca
End Function

' ---------------------------------------------------------------------
' Le tabelle devono puntare al proprietario nella STESSA cartella del gestore: se la cartella
' e' stata spostata (casa, ufficio) si ricollegano da sole. Restituisce "" oppure il motivo dell'errore.
Public Function Ricollega() As String
    Dim db As DAO.Database, td As DAO.TableDef, percorso As String
    On Error GoTo ERR_
    percorso = CurrentProject.Path & "\" & DATI_NOME
    If Len(Dir(percorso)) = 0 Then Ricollega = "Manca il database dei dati: " & percorso: Exit Function
    Set db = CurrentDb
    For Each td In db.TableDefs
        If Len(td.Connect) > 0 And StrComp(td.Connect, ";DATABASE=" & percorso, vbTextCompare) <> 0 Then
            td.Connect = ";DATABASE=" & percorso
            td.RefreshLink
        End If
    Next
    Exit Function
ERR_:
    Ricollega = "Collegamento non riuscito: " & Err.Description
End Function

' Apertura della maschera principale
Public Function Avvio() As Boolean
    Dim s As String
    s = Ricollega()
    If Len(s) > 0 Then MsgBox s, vbExclamation, "Spese di casa": Exit Function
    Forms(FRM)!cboAnno.RowSource = "P04_CASA_TB00_QrySlc_01_ANNI"
    Forms(FRM)!cboAnno = fAnno()
    Avvio = ApriServizio(0)
End Function

' Carica le griglie della pagina aperta. Il Tag del controllo dice quale maschera, poi il campo che la collega:
' una pagina si carica solo quando si apre, cosi' l'avvio e' veloce.
Public Function MostraPagina() As Boolean
    If mBlocca Then Exit Function
    Dim f As Form, c As Control, p() As String
    Set f = Forms(FRM)
    For Each c In f!tabPag.Pages(f!tabPag.Value).Controls
        If c.ControlType = acSubform Then
            If Len(c.SourceObject) = 0 Then
                p = Split(c.Tag & "||", "|")
                c.SourceObject = p(0)
                c.LinkMasterFields = p(1)
                c.LinkChildFields = p(2)
            Else
                c.Form.Requery
            End If
        End If
    Next
    AdattaServizio f
    f!txtRiepilogo.Requery
    MostraPagina = True
End Function

' ---------------------------------------------------------------------
'  FINESTRA UNICA (regola 5.2.13): menu dei servizi fisso, sotto le pagine del servizio scelto.
'  Il Tag di una pagina comincia con il numero del suo servizio (da 0). Un servizio nuovo si aggiunge in Servizi.
' ---------------------------------------------------------------------
Public Function Servizi() As String
    Servizi = "1. SCADENZE E MOVIMENTI|2. IMU E TARI|3. BOLLI E ASSICURAZIONI|4. TOTALI|5. BENI E CATEGORIE"
End Function

' Stampe di un servizio: "report;titolo;report;titolo"; "" = nessuna, la casella si spegne
Public Function StampeServ(ByVal s As Integer) As String
    Select Case s
        Case 0, 3: StampeServ = "P04_SPES_TB01_Rpt_01_TOTALI_ANNO;Totali dell'anno;P04_SPES_TB01_Rpt_02_CONFRONTO_ANNI;Confronto degli anni"
    End Select
End Function

' Pulsante del menu: si torna all'ultima pagina vista in quel servizio
Public Function ApriServizio(ByVal s As Integer) As Boolean
    Dim i As Integer
    If mUlt(s) > 0 Then ApriServizio = VaiPagina(mUlt(s) - 1): Exit Function
    For i = 0 To Forms(FRM)!tabPag.Pages.Count - 1
        If Val(Forms(FRM)!tabPag.Pages(i).Tag) = s Then ApriServizio = VaiPagina(i): Exit Function
    Next
End Function

' Apre la pagina i: si vedono solo le linguette del suo servizio
Public Function VaiPagina(ByVal i As Integer) As Boolean
    Dim f As Form, j As Integer, s As Integer
    On Error GoTo ERR_
    Set f = Forms(FRM)
    s = Val(f!tabPag.Pages(i).Tag)
    mBlocca = True
    f.Controls("cmdServ" & s).SetFocus           ' una pagina con il cursore dentro non si puo' nascondere
    f!tabPag.Pages(i).Visible = True
    f!tabPag.Value = i
    For j = 0 To f!tabPag.Pages.Count - 1
        f!tabPag.Pages(j).Visible = (Val(f!tabPag.Pages(j).Tag) = s)
    Next
    mBlocca = False
    VaiPagina = MostraPagina()
    Exit Function
ERR_:
    mBlocca = False
    MsgBox "Pagina non aperta: " & Err.Description, vbExclamation, "Spese di casa"
End Function

' Cornice gialla sul servizio aperto; stampe, Excel e anno solo dove servono
Private Sub AdattaServizio(f As Form)
    Dim s As Integer
    s = Val(f!tabPag.Pages(f!tabPag.Value).Tag)
    mUlt(s) = f!tabPag.Value + 1
    f!lblCornice.Left = f.Controls("cmdServ" & s).Left - f!lblCornice.Tag
    f!cboStampa.RowSource = StampeServ(s)
    Accendi f!cboStampa, Len(StampeServ(s)) > 0, s
    Accendi f!cboAnno, InStr(f!tabPag.Pages(f!tabPag.Value).Tag, "SENZA_ANNO") = 0, s
End Sub

' Una casella con il cursore non si puo' spegnere: prima il cursore va sul menu
Private Sub Accendi(c As Control, ByVal si As Boolean, ByVal s As Integer)
    On Error Resume Next
    c.Enabled = si
    If Err.Number <> 0 Then Err.Clear: Forms(FRM).Controls("cmdServ" & s).SetFocus: c.Enabled = si
End Sub

Public Function StampaScelta() As Boolean
    Dim r As String
    r = Nz(Forms(FRM)!cboStampa, "")
    Forms(FRM)!cboStampa = Null
    If Len(r) > 0 Then StampaScelta = CmdStampa(r)
End Function

Public Function CambiaAnno() As Boolean
    ImpostaAnno Forms(FRM)!cboAnno
    CambiaAnno = MostraPagina()
End Function

Public Function CambiaCerca() As Boolean
    ImpostaCerca Forms(FRM)!txtCerca
    If Len(mCerca) > 0 Then CambiaCerca = VaiPagina(1) Else CambiaCerca = MostraPagina()
End Function

Public Function AzzeraCerca() As Boolean
    Forms(FRM)!txtCerca = Null
    AzzeraCerca = CambiaCerca()
End Function

' Riga di riepilogo sotto il titolo
Public Function fRiepilogo() As String
    Dim rs As DAO.Recordset, s As String
    On Error GoTo ERR_
    s = "Anno " & fAnno() & ": nessun movimento"
    Set rs = CurrentDb.OpenRecordset("P04_SPES_TB01_QrySlc_04_CONFRONTO_ANNI", dbOpenSnapshot)
    rs.FindFirst "ANNO=" & fAnno()
    If Not rs.NoMatch Then s = "Anno " & fAnno() & ":  uscite " & Euro(rs!TOTALE) & "   entrate " & Euro(rs!TOT_ENTRATE) & _
        "   |   IMU " & Euro(rs!IMU) & "   TARI " & Euro(rs!TARI) & "   Bolli " & Euro(rs!BOLLI) & "   Assicurazioni " & Euro(rs!ASSICURAZIONI)
    rs.Close
    fRiepilogo = s & "   |   ultimo movimento registrato: " & Nz(DMax("DATA_OPER", "P04_SPES_TB01_MOVIMENTI", "ATTIVO"), "-")
    Exit Function
ERR_:
    fRiepilogo = "Riepilogo non disponibile: " & Err.Description
End Function

Private Function Euro(ByVal v As Variant) As String
    Euro = Format(Nz(v, 0), "#,##0.00")
End Function

' ---------------------------------------------------------------------
' Prima di salvare una riga: data di modifica
Public Function TimbraModifica(f As Form) As Boolean
    f!DATA_MOD = Now()
    TimbraModifica = True
End Function

' Movimento nuovo: l'anno segue la data
Public Function AnnoDaData(f As Form) As Boolean
    If f.NewRecord And IsDate(f!DATA_OPER) Then f!ANNO = Year(f!DATA_OPER)
    AnnoDaData = True
End Function

' Scelta la categoria, l'area segue (BOLLI -> BOLL, ASSICURAZ -> ASSI); IMU e TARI si scelgono a mano
Public Function AreaDaCategoria(f As Form) As Boolean
    Dim a As String
    a = Nz(DLookup("AREA", "P04_SPES_TB02_CATEGORIE", "COD_SPESA='" & Replace(Nz(f!COD_SPESA, ""), "'", "''") & "'"), "SPES")
    If a <> "SPES" Or Nz(f!AREA, "") = "" Then f!AREA = a
    AreaDaCategoria = True
End Function

' ---------------------------------------------------------------------
' Paga una rata: scrive il movimento e segna la rata pagata, tutto o niente. Restituisce "" oppure il motivo dell'errore.
Public Function RegistraPagamento(ByVal area As String, ByVal idRata As Long, ByVal quando As Date) As String
    Dim ws As DAO.Workspace, db As DAO.Database, q As DAO.QueryDef, rs As DAO.Recordset, idMov As Long, inTx As Boolean

    On Error GoTo ERR_
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    ws.BeginTrans: inTx = True
    Set q = db.QueryDefs("P04_" & area & "_TB01_QrySlc_02_RATA")
    q.Parameters("pId") = idRata
    Set rs = q.OpenRecordset(dbOpenSnapshot)
    If rs.EOF Then Err.Raise vbObjectError + 1, , "Rata non trovata"
    If rs!PAGATA Then Err.Raise vbObjectError + 2, , "La rata risulta gia' pagata"
    Set q = db.QueryDefs("P04_SPES_TB01_QryIns_01_PAGAMENTO")
    q.Parameters("pAnno") = Year(quando)
    q.Parameters("pData") = quando
    q.Parameters("pCod") = rs!COD_SPESA
    q.Parameters("pDescr") = NomeArea(area) & ": " & rs!BENE & " - anno " & rs!ANNO & " rata " & rs!RATA
    q.Parameters("pImporto") = rs!IMPORTO
    q.Parameters("pArea") = area
    q.Parameters("pBene") = rs!ID_BENE
    q.Execute dbFailOnError
    idMov = db.OpenRecordset("SELECT @@IDENTITY")(0)
    Set q = db.QueryDefs("P04_" & area & "_TB01_QryUpd_01_PAGATA")
    q.Parameters("pId") = idRata
    q.Parameters("pData") = quando
    q.Parameters("pMov") = idMov
    q.Execute dbFailOnError
    If q.RecordsAffected <> 1 Then Err.Raise vbObjectError + 3, , "Rata non aggiornata"
    ws.CommitTrans: inTx = False

    Exit Function
ERR_:
    RegistraPagamento = Err.Description
    If inTx Then ws.Rollback
End Function

Private Function NomeArea(ByVal area As String) As String
    NomeArea = Switch(area = "BOLL", "BOLLO", area = "ASSI", "ASSICURAZIONE", True, area)
End Function

' Copia le rate dell'anno prima nell'anno indicato, con le note (scadenza + 1 anno, da pagare); quelle che ci sono gia' restano com'erano
Public Function PreparaAnno(ByVal area As String, ByVal anno As Integer) As Long
    Dim db As DAO.Database, q As DAO.QueryDef
    Set db = CurrentDb
    Set q = db.QueryDefs("P04_" & area & "_TB01_QryIns_01_PREPARA_ANNO")
    q.Parameters("pAnno") = anno
    q.Execute dbFailOnError
    PreparaAnno = q.RecordsAffected
End Function

' --- pulsanti delle pagine IMU, TARI, Bolli, Assicurazioni ---
Public Function CmdPaga(ByVal area As String) As Boolean
    Dim f As Form, quando As Variant, s As String
    On Error GoTo ERR_
    Set f = Forms(FRM).Controls("sfRate_" & area).Form
    If f.Dirty Then f.Dirty = False
    If f.NewRecord Or IsNull(f!ID) Then MsgBox "Scegliere prima una rata.", vbInformation, "Spese di casa": Exit Function
    s = InputBox("Data del pagamento di " & Euro(f!IMPORTO) & " euro:", "Registra pagamento", Format(Date, "dd/mm/yyyy"))
    If Len(s) = 0 Then Exit Function
    If Not IsDate(s) Then MsgBox "Data non valida: " & s, vbExclamation, "Spese di casa": Exit Function
    quando = CDate(s)
    s = RegistraPagamento(area, f!ID, quando)
    If Len(s) > 0 Then MsgBox "Pagamento non registrato: " & s, vbExclamation, "Spese di casa": Exit Function
    CmdPaga = MostraPagina()
    Exit Function
ERR_:
    MsgBox "Pagamento non registrato: " & Err.Description, vbExclamation, "Spese di casa"
End Function

' Percorso dei documenti di una rata: sta nel movimento del pagamento (ALLEGATO). "" = non c'e'
Public Function DocumentiRata(ByVal area As String, ByVal idRata As Long) As String
    Dim q As DAO.QueryDef, rs As DAO.Recordset
    Set q = CurrentDb.QueryDefs("P04_" & area & "_TB01_QrySlc_02_RATA")
    q.Parameters("pId") = idRata
    Set rs = q.OpenRecordset(dbOpenSnapshot)
    If Not rs.EOF Then DocumentiRata = Nz(DLookup("ALLEGATO", "P04_SPES_TB01_MOVIMENTI", "ID=" & Nz(rs!ID_MOV, 0)), "")
    rs.Close
End Function

' Apre lo zip (o il documento) con il programma di Windows; se manca lo dice
Public Function ApriDocumenti(ByVal percorso As Variant) As Boolean
    Dim s As String
    On Error GoTo ERR_
    s = Trim(Nz(percorso, ""))
    If Len(s) = 0 Then MsgBox "Nessun documento collegato. Il percorso dello zip si scrive nella colonna Zip documenti del pagamento.", vbInformation, "Spese di casa": Exit Function
    If Not CreateObject("Scripting.FileSystemObject").FileExists(s) Then MsgBox "Il file non c'e': " & s, vbExclamation, "Spese di casa": Exit Function
    Shell "explorer.exe """ & s & """", vbNormalFocus
    ApriDocumenti = True
    Exit Function
ERR_:
    MsgBox "Documenti non aperti: " & Err.Description, vbExclamation, "Spese di casa"
End Function

Public Function CmdDocumenti(ByVal area As String) As Boolean
    Dim f As Form
    On Error GoTo ERR_
    Set f = Forms(FRM).Controls("sfRate_" & area).Form
    If f.NewRecord Or IsNull(f!ID) Then MsgBox "Scegliere prima una rata.", vbInformation, "Spese di casa": Exit Function
    CmdDocumenti = ApriDocumenti(DocumentiRata(area, f!ID))
    Exit Function
ERR_:
    MsgBox "Documenti non aperti: " & Err.Description, vbExclamation, "Spese di casa"
End Function

Public Function CmdPrepara(ByVal area As String) As Boolean
    On Error GoTo ERR_
    If MsgBox("Copio le rate del " & fAnno() - 1 & " nel " & fAnno() & ", con le stesse note, da pagare e con la scadenza spostata di un anno?", vbQuestion + vbYesNo, "Prepara anno") <> vbYes Then Exit Function
    MsgBox "Rate aggiunte: " & PreparaAnno(area, fAnno()), vbInformation, "Prepara anno"
    CmdPrepara = MostraPagina()
    Exit Function
ERR_:
    MsgBox "Rate non preparate: " & Err.Description, vbExclamation, "Spese di casa"
End Function

Public Function CmdStampa(ByVal nome As String) As Boolean
    On Error GoTo ERR_
    DoCmd.OpenReport nome, acViewPreview
    CmdStampa = True
    Exit Function
ERR_:
    If Err.Number <> 2501 Then MsgBox Err.Description, vbExclamation, "Spese di casa"
End Function

' Query mostrata nella pagina aperta (la prima griglia): e' quella che va in Excel
Public Function QueryPagina() As String
    Dim c As Control, t As Object
    Set t = Forms(FRM)!tabPag
    For Each c In t.Pages(t.Value).Controls
        If c.ControlType = acSubform Then QueryPagina = c.Form.RecordSource: Exit Function
    Next
End Function

' Esporta in Excel la pagina aperta (anno e ricerca correnti)
Public Function CmdExcel() As Boolean
    On Error GoTo ERR_
    DoCmd.OutputTo acOutputQuery, QueryPagina(), acFormatXLSX, , True
    CmdExcel = True
    Exit Function
ERR_:
    If Err.Number <> 2501 Then MsgBox Err.Description, vbExclamation, "Spese di casa"
End Function

Public Function CmdChiudi() As Boolean
    DoCmd.Close acForm, FRM
    CmdChiudi = True
End Function