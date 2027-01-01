Option Compare Database
Option Explicit
' =====================================================================
'  P04_CASA_TB00_Mdl_03_HELP - l'help dinamico del gestore (regola 5.2.14)
'  Testi in ACCESS_SRC\P04_CASA_HELP.json, caricati nella tabella HELP_TbVOCI da 02_CREA_GE.ps1.
'  Porta il gestore sulla pagina scelta e colora caselle e pulsanti. Non preme niente e non cambia i dati.
' =====================================================================
Private Const FRM As String = "P04_CASA_TB00_Frm_01_GESTIONE"
Private Const HLP As String = "P04_CASA_TB00_Frm_03_HELP"
Private Const TUTTI As String = "TUTTI GLI ARGOMENTI"
Private mPag As Integer          ' pagina del gestore vista l'ultima volta
Private mCol As Collection       ' controlli colorati, con i colori di prima

Public Function HelpApri() As Boolean
    DoCmd.OpenForm HLP
    HelpApri = True
End Function

' Apertura: accanto al bordo destro del gestore, sulla voce della pagina aperta
Public Function HelpCarica() As Boolean
    Dim h As Form
    Set h = Forms(HLP): Set mCol = New Collection: mPag = -1
    HelpSinLeggi
    HelpServizio "IN GENERALE"
    If CurrentProject.AllForms(FRM).IsLoaded Then
        If Forms(FRM).WindowWidth > h.WindowWidth Then h.Move Forms(FRM).WindowLeft + Forms(FRM).WindowWidth - h.WindowWidth, 2600
        HelpSegui
    End If
    HelpCarica = True
End Function

' Ogni mezzo secondo: se nel gestore cambia la pagina l'help la segue; se il gestore si chiude, si chiude anche l'help
Public Function HelpTimer() As Boolean
    If Not CurrentProject.AllForms(FRM).IsLoaded Then DoCmd.Close acForm, HLP: Exit Function
    If Len(Nz(Forms(HLP)!lblTrovate.Tag, "")) = 0 Then HelpSegui
    HelpTimer = True
End Function

Private Sub HelpSegui()
    Dim p As Integer, n As Variant
    p = Forms(FRM)!tabPag.Value
    If p = mPag Then Exit Sub
    mPag = p
    n = DLookup("ID", "HELP_TbVOCI", "PAG=" & p & " AND CTL Is Null")
    If IsNull(n) Then Exit Sub
    If Nz(Forms(HLP)!lstServizi, "") <> TUTTI Then HelpServizio DLookup("ATTIVITA", "HELP_TbVOCI", "ID=" & n)
    Dettaglio CLng(n), False
End Sub

' Elenco delle voci di un servizio, o di tutti; toglie la ricerca
Public Function HelpServizio(ByVal s As Variant) As Boolean
    Dim h As Form
    If IsNull(s) Then Exit Function
    Set h = Forms(HLP)
    h!lblTrovate.Tag = "": h!lblTrovate.Caption = "Scegli una voce: il gestore la mostra"
    h!txtFiltro = Null
    h!lstServizi = s
    If s = TUTTI Then h!lstVoci.RowSource = "HELP_QrySlc06_TUTTE" Else h!lstVoci.RowSource = "SELECT ID, GRUPPO, VOCE FROM HELP_TbVOCI WHERE ATTIVITA='" & Replace(s, "'", "''") & "' ORDER BY ID"
    If h!lstVoci.ListCount > 0 Then Dettaglio CLng(h!lstVoci.ItemData(0)), False
    HelpServizio = True
End Function

' Ricerca a ogni lettera, fra le voci di tutti i servizi: anche una domanda (HelpCerca, modulo HELP_Mdl01_SINONIMI)
Public Function HelpScrive() As Boolean
    HelpScrive = HelpFiltra(Forms(HLP)!txtFiltro.Text) >= 0
End Function

Public Function HelpFiltra(ByVal testo As String) As Long
    Dim h As Form, n As Long
    Set h = Forms(HLP)
    SinonimiVista False
    n = HelpCerca(testo)
    If n < 0 Then                               ' niente da cercare: il timer torna alla pagina aperta
        If h!lblTrovate.Tag <> "" Then h!lblTrovate.Tag = "": h!lblTrovate.Caption = "Scegli una voce: il gestore la mostra": mPag = -1
        Exit Function
    End If
    HelpFiltra = n
    h!lblTrovate.Tag = "RICERCA"
    h!lblTrovate.Caption = IIf(n = 0, "Nessuna voce: prova con una parola sola o più corta", "Voci trovate: " & n & ", la migliore in cima")
    h!lstVoci.RowSource = "HELP_QrySlc04_TROVATE": h!lstVoci.Requery
    If n > 0 Then Dettaglio HelpPrima(), False Else h!txtVoce = Null: h!txtCambia = Null: h!txtTesto = Null
End Function

' Pulsante Sinonimi: al posto delle voci la griglia degli argomenti, ognuno con i suoi sinonimi (+ apre, - chiude)
Public Function HelpSinonimi() As Boolean
    SinonimiVista Not Forms(HLP)!sfSinonimi.Visible
    HelpSinonimi = True
End Function

Private Sub SinonimiVista(ByVal si As Boolean)
    Dim h As Form, n As Variant
    Set h = Forms(HLP)
    If h!sfSinonimi.Visible = si Then Exit Sub
    h!txtFiltro.SetFocus                        ' un controllo con il cursore non si puo' nascondere
    For Each n In Array("sfSinonimi", "cmdEspandi", "cmdRiduci"): h.Controls(n).Visible = si: Next
    For Each n In Array("lstVoci", "txtVoce", "txtCambia", "txtTesto"): h.Controls(n).Visible = Not si: Next
    h!cmdSinonimi.Caption = IIf(si, "Torna alle voci", "Sinonimi")
    If si Then h!sfSinonimi.Form.Requery
End Sub

' Apri tutti e Chiudi tutti
Public Function HelpEspandi(ByVal si As Boolean) As Boolean
    Forms(HLP)!sfSinonimi.Form.SubdatasheetExpanded = si
    HelpEspandi = True
End Function

Public Function HelpPulisci() As Boolean
    SinonimiVista False
    HelpPulisci = HelpServizio(Nz(Forms(HLP)!lstServizi, "IN GENERALE"))
End Function

Public Function HelpVoce(ByVal id As Variant) As Boolean
    If Not IsNull(id) Then Dettaglio CLng(id), True: HelpVoce = True
End Function

' Apri nel gestore: il servizio scelto nell'elenco, come dal menu
Public Function HelpApriServizio() As Boolean
    Dim s As String
    s = Nz(Forms(HLP)!lstServizi, "")
    If s = TUTTI Then s = Nz(DLookup("ATTIVITA", "HELP_TbVOCI", "ID=" & Nz(Forms(HLP)!lstVoci, 0)), "")
    If Val(s) = 0 Then Forms(HLP)!lblDove.Caption = "Scegli prima un servizio, da 1 a 5.": Exit Function
    If Occupato() Then Forms(HLP)!lblDove.Caption = "Stai scrivendo una riga: prima salvala o premi Esc.": Exit Function
    HelpApriServizio = ApriServizio(Val(s) - 1)
    mPag = -1: HelpSegui
End Function

' Scrive il dettaglio di una voce e, se mostra e' vero, la fa vedere nel gestore
Private Sub Dettaglio(ByVal id As Long, ByVal mostra As Boolean)
    Dim h As Form, r As DAO.Recordset, c As Variant
    On Error GoTo ERR_
    Set h = Forms(HLP)
    HelpScolora
    Set r = CurrentDb.OpenRecordset("SELECT * FROM HELP_TbVOCI WHERE ID=" & id, dbOpenSnapshot)
    If r.EOF Then Exit Sub
    h!lstVoci = id
    If Nz(h!lstServizi, "") <> TUTTI Or h!lblTrovate.Tag <> "" Then h!lstServizi = r!ATTIVITA
    h!txtVoce = r!VOCE: h!txtCambia = r!CAMBIA: h!txtTesto = r!TESTO
    h!txtCambia.ForeColor = IIf(Left(r!CAMBIA, 1) = "S", vbRed, 32768)
    h!lblDove.Caption = " "
    If Not mostra Or Not CurrentProject.AllForms(FRM).IsLoaded Then Exit Sub
    If r!PAG >= 0 Then
        If Forms(FRM)!tabPag.Value <> r!PAG Then
            If Occupato() Then h!lblDove.Caption = "Stai scrivendo una riga: prima salvala o premi Esc.": Exit Sub
            VaiPagina r!PAG
        End If
        mPag = r!PAG
        h!lblDove.Caption = "Il gestore è su questa pagina."
    End If
    If Not IsNull(r!CTL) Then
        Colora Forms(FRM).Controls(r!CTL)
        h!lblDove.Caption = "Nel gestore è in rosso o arancione."
    End If
    Exit Sub
ERR_:
    h!lblDove.Caption = "Non riesco a mostrarla: " & Err.Description
End Sub

' Vero se nella pagina aperta c'e' una riga scritta a meta': cambiando pagina si salverebbe da sola
Private Function Occupato() As Boolean
    Dim c As Control, t As Control
    Set t = Forms(FRM)!tabPag
    For Each c In t.Pages(t.Value).Controls
        If c.ControlType = acSubform Then
            If Len(c.SourceObject) > 0 Then If c.Form.Dirty Then Occupato = True
        End If
    Next
End Function

Private Sub Colora(c As Control)
    Select Case c.ControlType
    Case acCommandButton
        mCol.Add Array(c, c.ForeColor, c.FontUnderline)
        c.ForeColor = vbRed: c.FontUnderline = True
    Case acSubform
        mCol.Add Array(c, c.BorderColor, c.BorderStyle, c.BorderWidth)
        c.BorderStyle = 1: c.BorderWidth = 3: c.BorderColor = RGB(255, 140, 0)
    Case Else
        mCol.Add Array(c, c.BackColor, c.BackStyle)
        c.BackStyle = 1: c.BackColor = RGB(255, 140, 0)
    End Select
End Sub

' Rimette i colori di prima (se il gestore e' gia' chiuso non c'e' niente da rimettere)
Public Function HelpScolora() As Boolean
    Dim v As Variant
    On Error Resume Next
    For Each v In mCol
        Select Case v(0).ControlType
        Case acCommandButton: v(0).ForeColor = v(1): v(0).FontUnderline = v(2)
        Case acSubform: v(0).BorderColor = v(1): v(0).BorderStyle = v(2): v(0).BorderWidth = v(3)
        Case Else: v(0).BackColor = v(1): v(0).BackStyle = v(2)
        End Select
    Next
    Set mCol = New Collection
    HelpScolora = True
End Function
