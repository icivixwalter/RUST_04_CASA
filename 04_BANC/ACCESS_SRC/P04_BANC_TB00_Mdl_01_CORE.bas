Option Compare Database
Option Explicit
' =====================================================================
'  P04_BANC_TB00_Mdl_01_CORE - il codice del gestore 04_BANC_GE.mdb
'  Anno e ricerca correnti, collegamento al proprietario, pulsanti.
'  Le query sono oggetti del database (regola 5.1.7): qui si chiamano per nome.
' =====================================================================
Private Const DATI_NOME As String = "04_BANC_DATI.mdb"
Private Const FRM As String = "P04_BANC_TB00_Frm_01_GESTIONE"
Private Const TIT As String = "Conti bancari"
Private mAnno As Integer
Private mCerca As String
Private mBlocca As Boolean      ' vero mentre VaiPagina cambia le linguette
Private mUlt(0 To 9) As Integer  ' ultima pagina vista di ogni servizio, piu' uno (0 = mai aperto)

' Anno di lavoro: 0 = tutti (all'avvio). Lo usano le query
Public Function fAnno() As Integer
    fAnno = mAnno
End Function

' Testo cercato nei movimenti; vuoto = nessun filtro
Public Function fCerca() As String
    fCerca = mCerca
End Function

Public Function fPeriodo() As String
    fPeriodo = IIf(mAnno = 0, "tutti gli anni", "anno " & mAnno)
End Function

' Intestatari di un conto: "ARC_LGN + RSS_VTR"
Public Function fIntestatari(ByVal conto As Variant) As String
    Dim rs As DAO.Recordset, s As String
    Set rs = CurrentDb.OpenRecordset("P04_BANC_TB02_QrySlc_01_INTESTATARI", dbOpenSnapshot)
    Do Until rs.EOF
        If rs!ATTIVO And rs!CONTO = conto Then s = s & IIf(Len(s) > 0, " + ", "") & rs!SIGLA
        rs.MoveNext
    Loop
    rs.Close
    fIntestatari = s
End Function

' Le tabelle devono puntare al proprietario nella STESSA cartella del gestore: se la cartella
' e' stata spostata si ricollegano da sole. Restituisce "" oppure il motivo dell'errore.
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
    If Len(s) > 0 Then MsgBox s, vbExclamation, TIT: Exit Function
    Forms(FRM)!cboAnno.RowSource = "P04_BANC_TB00_QrySlc_02_ANNI"
    Forms(FRM)!cboAnno = fAnno()
    Avvio = ApriServizio(0)
End Function

' Carica la griglia della pagina aperta; il Tag del controllo dice quale maschera
Public Function MostraPagina() As Boolean
    If mBlocca Then Exit Function
    Dim f As Form, c As Control
    Set f = Forms(FRM)
    For Each c In f!tabPag.Pages(f!tabPag.Value).Controls
        If c.ControlType = acSubform Then
            If Len(c.SourceObject) = 0 Then c.SourceObject = c.Tag Else c.Form.Requery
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
    Servizi = "1. CONTI E MOVIMENTI|2. TOTALI|3. CONTROLLI|4. IMPOSTAZIONI"
End Function

' Stampe di un servizio: "report;titolo;report;titolo"; "" = nessuna, la casella si spegne
Public Function StampeServ(ByVal s As Integer) As String
    Select Case s
        Case 0, 1: StampeServ = "P04_BANC_TB00_Rpt_01_TOTALI_PER_TIPO;Totali per tipo;P04_BANC_TB00_Rpt_02_TOTALI_PER_MESE;Totali per mese"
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
    MsgBox "Pagina non aperta: " & Err.Description, vbExclamation, "Conti bancari"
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
    mAnno = Nz(Forms(FRM)!cboAnno, 0)
    CambiaAnno = MostraPagina()
End Function

' La ricerca vale nella pagina aperta; da una pagina senza movimenti si passa a "Tutti i conti"
Public Function CambiaCerca() As Boolean
    Dim f As Form
    Set f = Forms(FRM)
    mCerca = Trim(Nz(f!txtCerca, ""))
    If Len(mCerca) > 0 And InStr(f!tabPag.Pages(f!tabPag.Value).Tag, "MOV") = 0 Then CambiaCerca = VaiPagina(1) Else CambiaCerca = MostraPagina()
End Function

Public Function AzzeraCerca() As Boolean
    Forms(FRM)!txtCerca = Null
    AzzeraCerca = CambiaCerca()
End Function

' Riga sotto il titolo: movimenti e totali di ogni conto nel periodo scelto
Public Function fRiepilogo() As String
    Dim rs As DAO.Recordset, s As String
    On Error GoTo ERR_
    Set rs = CurrentDb.OpenRecordset("P04_BANC_TB00_QrySlc_07_RIEPILOGO", dbOpenSnapshot)
    Do Until rs.EOF
        s = s & "   |   " & rs!BANCA & ": " & rs!NUMERO & " mov., uscite " & Euro(rs!TOT_USCITE) & ", entrate " & Euro(rs!TOT_ENTRATE)
        rs.MoveNext
    Loop
    rs.Close
    fRiepilogo = UCase(Left(fPeriodo(), 1)) & Mid(fPeriodo(), 2) & s
    Exit Function
ERR_:
    fRiepilogo = "Riepilogo non disponibile: " & Err.Description
End Function

Private Function Euro(ByVal v As Variant) As String
    Euro = Format(Nz(v, 0), "#,##0.00")
End Function

' Prima di salvare una riga: data di modifica
Public Function TimbraModifica(f As Form) As Boolean
    f!DATA_MOD = Now()
    TimbraModifica = True
End Function

Public Function CmdStampa(ByVal nome As String) As Boolean
    On Error GoTo ERR_
    DoCmd.OpenReport nome, acViewPreview
    CmdStampa = True
    Exit Function
ERR_:
    If Err.Number <> 2501 Then MsgBox Err.Description, vbExclamation, TIT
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
    If Err.Number <> 2501 Then MsgBox Err.Description, vbExclamation, TIT
End Function

Public Function CmdChiudi() As Boolean
    DoCmd.Close acForm, FRM
    CmdChiudi = True
End Function
