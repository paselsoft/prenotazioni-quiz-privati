Attribute VB_Name = "modEmailSeduta"
Option Explicit

' ============================================================================
' EMAIL SEDUTA
'   ApriEmailSeduta   -> pulsante "Email seduta": apre la finestra frmEmail
'   CreaPulsanteEmail -> (una volta sola) aggiunge il pulsante al Calendario
' Gli indirizzi vengono presi da Elenco Candidati (data esame = data della
' seduta), ripuliti dal ";" finale e uniti con "; ", pronti per il Ccn.
' L'invio si registra nel foglio "Registro operazioni".
' Richiede modGestionePrenotazioni e modImpostazioni.
' ============================================================================

Public gEmailData As Date        ' seduta selezionata nel Calendario all'apertura (0 = nessuna)

Public Sub ApriEmailSeduta()
    gEmailData = 0
    If TypeName(Selection) = "Range" Then
        If ActiveSheet.Name = GP_FOGLIO_CAL Then
            If RigaTurno(ActiveCell.Row) Then gEmailData = Int(CDbl(ActiveSheet.Cells(ActiveCell.Row, GP_COL_DATA).Value))
        End If
    End If
    If gEmailData = 0 Then gEmailData = SedutaEmailDaInviare()   ' dalla Home: la prossima seduta con l'email ancora da inviare
    frmEmail.Show
End Sub

' Prima seduta futura con candidati e senza email inviata (0 se non c'e'): guarda le prossime 8 sedute
Public Function SedutaEmailDaInviare() As Date
    Dim s As Variant, n As Long
    For Each s In SeduteFuture()
        n = n + 1
        If n > 8 Then Exit Function
        If Left$(UltimoInvioEmail(s(0)), 7) <> "Inviata" Then
            If NumeroCandidati(s(0)) > 0 Then SedutaEmailDaInviare = s(0): Exit Function
        End If
    Next s
End Function

' Candidati della seduta: matrice (0..n-1, 0..3) = ora, cognome e nome, email pulite, telefono; ordinata per ora e cognome
Public Function CandidatiSeduta(ByVal d As Date) As Variant
    Dim ws As Worksheet, ult As Long, v As Variant, vOra As Variant, i As Long, n As Long, k As Long, j As Long
    Dim chiavi() As String, righe() As Long, tmpS As String, tmpL As Long, out() As Variant

    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If ult < 2 Then Exit Function
    v = ws.Range("A1:H" & ult).Value
    vOra = ws.Range("H1:H" & ult).Value2
    ReDim chiavi(1 To ult): ReDim righe(1 To ult)
    For i = 2 To ult
        If VarType(v(i, 7)) = vbDate Then
            If Int(CDbl(v(i, 7))) = CLng(d) Then
                n = n + 1
                righe(n) = i
                chiavi(n) = Format$(OraDi(vOra(i, 1)), "hh:mm") & "|" & TestoPulito(v(i, 3)) & " " & TestoPulito(v(i, 4))
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    For k = 2 To n                                   ' ordinamento per ora, poi cognome
        tmpS = chiavi(k): tmpL = righe(k): j = k - 1
        Do While j >= 1
            If chiavi(j) <= tmpS Then Exit Do
            chiavi(j + 1) = chiavi(j): righe(j + 1) = righe(j)
            j = j - 1
        Loop
        chiavi(j + 1) = tmpS: righe(j + 1) = tmpL
    Next k
    ReDim out(0 To n - 1, 0 To 3)
    For k = 1 To n
        i = righe(k)
        out(k - 1, 0) = Format$(OraDi(vOra(i, 1)), "hh:mm")
        out(k - 1, 1) = TestoPulito(v(i, 3)) & " " & TestoPulito(v(i, 4))
        out(k - 1, 2) = EmailPulite(TestoGrezzo(v(i, 6)))
        out(k - 1, 3) = TestoGrezzo(v(i, 5))
    Next k
    CandidatiSeduta = out
End Function

Public Function NumeroCandidati(ByVal d As Date) As Long
    Dim c As Variant
    c = CandidatiSeduta(d)
    If IsArray(c) Then NumeroCandidati = UBound(c, 1) + 1
End Function

' Toglie ";" e spazi, tiene solo gli indirizzi validi (anche piu' di uno nella stessa cella), in minuscolo
Public Function EmailPulite(ByVal s As String) As String
    Dim parti() As String, p As Variant, e As String, ris As String, chiocciola As Long
    s = Replace(Replace(Replace(s, ",", ";"), " ", ";"), vbLf, ";")
    parti = Split(s, ";")
    For Each p In parti
        e = LCase$(Trim$(p))
        chiocciola = InStr(e, "@")
        If chiocciola > 1 Then
            If InStr(chiocciola + 2, e, ".") > 0 And Right$(e, 1) <> "." Then ris = ris & IIf(Len(ris) > 0, "; ", "") & e
        End If
    Next p
    EmailPulite = ris
End Function

' ---------------------------------------------------------------- registro invii
Public Sub RegistraInvioEmail(ByVal d As Date, ByVal destinatari As Long)
    Dim ws As Worksheet, r As Long
    If SolaLettura("Segna come inviata") Then Exit Sub
    Set ws = FoglioRegistro()
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = Now: ws.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Cells(r, 2).Value = Application.UserName
    ws.Cells(r, 3).Value = "Email seduta (" & destinatari & " destinatari)"
    ws.Cells(r, 5).NumberFormat = "@"
    ws.Cells(r, 5).Value = Format$(d, "dd/mm/yyyy")
    ThisWorkbook.Save
End Sub

Public Function UltimoInvioEmail(ByVal d As Date) As String
    Dim ws As Worksheet, r As Long, ult As Long, v As Variant, uguale As Boolean
    UltimoInvioEmail = "Email non ancora inviata per questa seduta"
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_REG)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = ult To 2 Step -1
        If Left$(CStr(ws.Cells(r, 3).Value), 12) = "Email seduta" Then
            v = ws.Cells(r, 5).Value
            If VarType(v) = vbDate Then
                uguale = (Int(CDbl(v)) = CLng(d))
            Else
                uguale = (Trim$(CStr(v)) = Format$(d, "dd/mm/yyyy"))
            End If
            If uguale Then
                UltimoInvioEmail = "Inviata il " & Format$(ws.Cells(r, 1).Value, "dd/mm/yyyy") & " alle " & _
                                   Format$(ws.Cells(r, 1).Value, "hh:mm") & " da " & ws.Cells(r, 2).Value
                Exit Function
            End If
        End If
    Next r
End Function

Private Function FoglioRegistro() As Worksheet
    Dim ws As Worksheet, attivo As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_REG)
    On Error GoTo 0
    If ws Is Nothing Then
        Set attivo = ActiveSheet
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = GP_FOGLIO_REG
        ws.Range("A1:F1").Value = Array("Data e ora", "Operatore", "Operazione", "Marca operativa", "Esame prima", "Esame dopo")
        ws.Range("A1:F1").Font.Bold = True
        ws.Columns("A:F").ColumnWidth = 20
        attivo.Activate
    End If
    Set FoglioRegistro = ws
End Function

' ---------------------------------------------------------------- pulsante
' Da lanciare una volta: aggiunge "Email seduta" a destra degli altri pulsanti, con lo stesso aspetto
Public Sub CreaPulsanteEmail()
    Dim ws As Worksheet, s As Shape, modello As Shape, nuovo As Shape, destra As Single, azione As String
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    For Each s In ws.Shapes
        If s.Name = "btnEmailSeduta" Then MsgBox "Il pulsante ""Email seduta"" c'e' gia'.", vbInformation, "Email seduta": Exit Sub
        azione = ""
        On Error Resume Next
        azione = s.OnAction
        On Error GoTo 0
        If Len(azione) > 0 And s.Top < ws.Range("A4").Top Then
            If modello Is Nothing Then Set modello = s
            If s.Left + s.Width > destra Then destra = s.Left + s.Width
        End If
    Next s
    If modello Is Nothing Then
        Set nuovo = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("C1").Left, 8, 160, 48)
    Else
        Set nuovo = modello.Duplicate
        nuovo.Top = modello.Top
        nuovo.Left = destra + 15
    End If
    nuovo.Name = "btnEmailSeduta"
    nuovo.TextFrame2.TextRange.Text = "Email seduta"
    nuovo.OnAction = "ApriEmailSeduta"
    ThisWorkbook.Save
    MsgBox "Pulsante ""Email seduta"" aggiunto al Calendario.", vbInformation, "Email seduta"
End Sub
