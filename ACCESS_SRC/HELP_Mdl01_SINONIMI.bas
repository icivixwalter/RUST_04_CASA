Option Compare Database
Option Explicit
' =====================================================================
'  HELP_Mdl01_SINONIMI - ricerca a domanda e sinonimi dell'help dinamico. Modulo UGUALE nei gestori di casa e del vecchio lotto:
'  si corregge in 04_CASA\ACCESS_SRC e si copia in LTT\ACCESS_SRC.
'  I sinonimi stanno in ACCESS_SRC\HELP_SINONIMI.csv (servizio;gruppo;voce;sinonimo), che resta quando si ricostruisce il gestore:
'  si copiano in HELP_TbSINONIMI all'apertura dell'help e ogni correzione nella griglia riscrive il file.
' =====================================================================
Private mVoci As Variant             ' voci per la ricerca: ID, titolo e sinonimi, servizio e gruppo, testo
Private mTrovate As String           ' ID delle voci trovate, dalla migliore: ",5,12,"
Private mOrfani As String            ' righe del file con una voce che non c'e' piu': si tengono nel file
Private Const INUTILI As String = " come dove che cosa chi il lo la gli le un una uno di da in con su per tra fra ed si mi ti ci non del dello della dei degli delle al allo alla ai agli alle nel nella nei sul sulla dal dalla posso devo voglio vorrei fare faccio fa serve servono quando quale quali perche metto mettere sono quanto questo questa ho ha hanno se puo puoi si stato essere "
' Parole che valgono uguale, un gruppo per ogni barra
Private Const UGUALI As String = "excel xls xlsx foglio|fermare stop bloccare interrompere annullare|scaricare download internet sito|data periodo giorno|cancellare eliminare togliere|aprire avviare|salvare copia backup|csv txt testo|errore messaggio avviso|bottone pulsante tasto|aggiornare caricare nuove|cercare trovare filtro|pagare pagato pagata pago pagamento versare versamento"

Private Function FileSinonimi() As String
    FileSinonimi = CurrentProject.Path & "\..\ACCESS_SRC\HELP_SINONIMI.csv"
End Function

' Dal file alla tabella; senza file restano i sinonimi gia' nel gestore
Public Function HelpSinLeggi() As Long
    Dim st As Object, r As Variant, p() As String, v As DAO.Recordset, s As DAO.Recordset, i As Long
    On Error GoTo ERR_
    mVoci = Empty
    If Len(Dir$(FileSinonimi())) = 0 Then HelpSinLeggi = DCount("*", "HELP_TbSINONIMI"): Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile FileSinonimi()
    r = Split(Replace(st.ReadText, vbCr, ""), vbLf): st.Close
    CurrentDb.Execute "HELP_QryDlt01_SINONIMI", dbFailOnError
    Set v = CurrentDb.OpenRecordset("HELP_TbVOCI", dbOpenSnapshot)
    Set s = CurrentDb.OpenRecordset("HELP_TbSINONIMI", dbOpenDynaset)
    mOrfani = ""
    For i = 1 To UBound(r)                       ' la prima riga e' il titolo delle colonne
        p = Split(r(i), ";")
        If UBound(p) = 3 Then
            v.FindFirst "ATTIVITA='" & Replace(p(0), "'", "''") & "' AND GRUPPO='" & Replace(p(1), "'", "''") & "' AND VOCE='" & Replace(p(2), "'", "''") & "'"
            If v.NoMatch Then
                mOrfani = mOrfani & r(i) & vbCrLf
            Else
                s.AddNew: s!VOCE_ID = v!ID: s!SINONIMO = Left$(p(3), 255): s.Update
                HelpSinLeggi = HelpSinLeggi + 1
            End If
        End If
    Next
    v.Close: s.Close
    Exit Function
ERR_:
    MsgBox "Sinonimi dell'help non letti: " & Err.Description, vbExclamation, "HELP"
End Function

' Riga aggiunta, corretta o tolta nella griglia: si riscrive il file
Public Function HelpSinSalva() As Boolean
    Dim st As Object, r As DAO.Recordset, x As String
    On Error GoTo ERR_
    mVoci = Empty
    x = "SERVIZIO;GRUPPO;VOCE;SINONIMO" & vbCrLf
    Set r = CurrentDb.OpenRecordset("HELP_QrySlc03_FILE", dbOpenSnapshot)
    Do Until r.EOF
        x = x & r!ATTIVITA & ";" & r!GRUPPO & ";" & r!VOCE & ";" & Replace(Replace(Replace(Trim$(r!SINONIMO), ";", ","), vbCr, " "), vbLf, " ") & vbCrLf
        r.MoveNext
    Loop
    r.Close
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText x & mOrfani
    st.SaveToFile FileSinonimi(), 2: st.Close
    HelpSinSalva = True
    Exit Function
ERR_:
    MsgBox "Sinonimo scritto solo in questo gestore, non nel file:" & vbCrLf & FileSinonimi() & vbCrLf & Err.Description, vbExclamation, "HELP"
End Function

' Le voci con i sinonimi accanto al titolo, pronte per la ricerca
Private Sub Prepara()
    Dim r As DAO.Recordset, i As Long, k As Long
    Set r = CurrentDb.OpenRecordset("HELP_QrySlc05_TESTI", dbOpenSnapshot)
    r.MoveLast: i = r.RecordCount: r.MoveFirst: mVoci = r.GetRows(i): r.Close
    Set r = CurrentDb.OpenRecordset("HELP_QrySlc02_SINONIMI", dbOpenSnapshot)
    For i = 0 To UBound(mVoci, 2)
        If Not r.EOF Then r.FindFirst "VOCE_ID=" & mVoci(0, i)
        Do While r.RecordCount > 0
            If r.NoMatch Then Exit Do
            mVoci(1, i) = mVoci(1, i) & " " & r!SINONIMO
            r.FindNext "VOCE_ID=" & mVoci(0, i)
        Loop
        For k = 1 To 3: mVoci(k, i) = Piano(Nz(mVoci(k, i), "")): Next
    Next
    r.Close
End Sub

' Cerca una domanda fra tutte le voci. Restituisce quante sono; -1 se non c'e' nessuna parola da cercare.
' L'elenco lo mostra la query HELP_QrySlc04_TROVATE, dalla migliore (HelpPosto)
Public Function HelpCerca(ByVal domanda As String) As Long
    Dim p() As String, w As Variant, sW As String, i As Long, k As Long, n As Long, nW As Long, nMax As Long, z As Long, v() As Long
    mTrovate = ","
    For Each w In Split(Piano(domanda), " ")
        If Len(w) > 1 And InStr(INUTILI, " " & w & " ") = 0 Then sW = sW & "|" & Simili(w)
    Next
    If sW = "" Then HelpCerca = -1: Exit Function
    If IsEmpty(mVoci) Then Prepara
    p = Split(Mid$(sW, 2), "|"): ReDim v(UBound(mVoci, 2))
    For i = 0 To UBound(v)
        nW = 0: n = 0
        For Each w In p
            z = Punti(i, w): If z > 0 Then nW = nW + 1: n = n + z
        Next
        v(i) = nW * 1000& + n
        If nW > nMax Then nMax = nW
    Next
    If nMax = 0 Then Exit Function
    Do                                           ' le voci che rispondono a piu' parole
        k = -1: n = nMax * 1000& - 1
        For i = 0 To UBound(v)
            If v(i) > n Then n = v(i): k = i
        Next
        If k < 0 Then Exit Do
        mTrovate = mTrovate & mVoci(0, k) & ",": v(k) = 0: HelpCerca = HelpCerca + 1
    Loop
End Function

' Posto di una voce fra quelle trovate; 0 = non trovata
Public Function HelpPosto(ByVal id As Variant) As Long
    HelpPosto = InStr(mTrovate, "," & id & ",")
End Function

Public Function HelpPrima() As Long
    If Len(mTrovate) > 1 Then HelpPrima = CLng(Split(mTrovate, ",")(1))
End Function

' Minuscolo, senza accenti ne' punteggiatura, con uno spazio prima di ogni parola
Private Function Piano(ByVal s As String) As String
    Dim i As Long, c As Long, u As String
    s = LCase$(s)
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        Select Case c
        Case 48 To 57, 97 To 122: u = u & ChrW$(c)
        Case 224, 225: u = u & "a"
        Case 232, 233: u = u & "e"
        Case 236, 237: u = u & "i"
        Case 242, 243: u = u & "o"
        Case 249, 250: u = u & "u"
        Case Else: u = u & " "
        End Select
    Next
    Piano = " " & u & " "
End Function

' Toglie la vocale finale: fermo, fermare e ferma si trovano a vicenda
Private Function Radice(ByVal p As String) As String
    If Len(p) >= 7 And (Right$(p, 3) = "are" Or Right$(p, 3) = "ere" Or Right$(p, 3) = "ire") Then
        p = Left$(p, Len(p) - 3)
    ElseIf Len(p) >= 5 And InStr("aeiou", Right$(p, 1)) > 0 Then
        p = Left$(p, Len(p) - 1)
    End If
    Radice = p
End Function

' La parola scritta e quelle che valgono uguale; basta l'inizio (exc = excel = xls)
Private Function Simili(ByVal p As String) As String
    Dim g As Variant, w As Variant
    p = Radice(p): Simili = p
    If Len(p) < 3 Then Exit Function
    For Each g In Split(UGUALI, "|")
        If InStr(" " & g, " " & p) > 0 Then
            For Each w In Split(g, " "): Simili = Simili & " " & Radice(w): Next
        End If
    Next
End Function

' Quanto una parola risponde: il titolo vale piu' del testo, la parola scritta piu' di un sinonimo
Private Function Punti(ByVal nRiga As Long, ByVal sSimili As String) As Long
    Dim w As Variant, k As Long, n As Long
    For Each w In Split(sSimili, " ")
        n = 0
        If InStr(mVoci(1, nRiga), " " & w) = 1 Then
            n = 13                               ' il titolo comincia con la parola
        ElseIf InStr(mVoci(1, nRiga), " " & w) > 0 Then
            n = 12
        ElseIf Len(w) >= 3 And InStr(mVoci(1, nRiga), w) > 0 Then
            n = 8
        ElseIf InStr(mVoci(2, nRiga), " " & w) > 0 Then
            n = 5
        ElseIf InStr(mVoci(3, nRiga), " " & w) > 0 Then
            n = 3
        End If
        If k > 0 And n > 0 Then n = n - 1
        If n > Punti Then Punti = n
        k = k + 1
    Next
End Function
