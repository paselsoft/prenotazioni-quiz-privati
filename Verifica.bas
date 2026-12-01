Attribute VB_Name = "modVerifica"
Option Explicit

' ============================================================================
' VERIFICA DI COERENZA tra Calendario ed Elenco Candidati (sedute future)
'   VerificaDati        -> pulsante "Verifica dati" della Home: scrive l'elenco
'                          delle incongruenze nel foglio "Verifica", con i link
'                          (si ripete da sola ogni volta che si apre il foglio)
'   NumeroIncongruenze  -> usato dalla Home per l'avviso
'   DopoClicVerifica    -> dopo un link del foglio Verifica: "Vai" o una correzione
'                          (Questa_cartella_di_lavoro)
'   SistemaVistaCella   -> mostra bene la cella raggiunta con "Vai"
' Controlla:
'   - cognomi nel Calendario senza prenotazione in elenco
'   - prenotazioni in elenco che nel Calendario non ci sono
'   - stesso candidato scritto in modo diverso nei due fogli
' Richiede modGestionePrenotazioni, modProtezione, modSettimana (Bottone, VaiHome) e modHome (NascondiSelezione).
' ============================================================================

Public Const FOGLIO_VERIFICA As String = "Verifica"

Public Function NumeroIncongruenze() As Long
    NumeroIncongruenze = Incongruenze().Count
End Function

' Collection di Array(tipo, descrizione, foglio, cella, cella Calendario, riga elenco, nome Calendario, nome elenco, data, minuti)
Public Function Incongruenze() As Collection
    Dim ris As New Collection, cal As Worksheet, el As Worksheet
    Dim vD As Variant, vF As Variant, vP As Variant, ultC As Long, i As Long, j As Long
    Dim vE As Variant, vOra As Variant, ultE As Long
    Dim dCal As Object, dEl As Object, k As Variant, chiave As String, nome As String
    Dim celle As Collection, righe As Collection, n As Long, spiegate As Object, simile As String, rigaSimile As Long

    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    Set el = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    Set dCal = CreateObject("Scripting.Dictionary")
    Set dEl = CreateObject("Scripting.Dictionary")
    Set spiegate = CreateObject("Scripting.Dictionary")

    ' --- Calendario: sedute future ---
    ultC = cal.Cells(cal.Rows.Count, GP_COL_ORA).End(xlUp).Row
    If ultC < 7 Then Set Incongruenze = ris: Exit Function
    vD = cal.Range(cal.Cells(1, GP_COL_DATA), cal.Cells(ultC, GP_COL_DATA)).Value
    vF = cal.Range(cal.Cells(1, GP_COL_ORA), cal.Cells(ultC, GP_COL_ORA)).Value2
    vP = cal.Range(cal.Cells(1, GP_COL_P1), cal.Cells(ultC, GP_COL_PMAX)).Value
    For i = 7 To ultC
        If VarType(vD(i, 1)) = vbDate And Not IsError(vF(i, 1)) Then
            If IsNumeric(vF(i, 1)) And Len(Trim$(CStr(vF(i, 1)))) > 0 Then
                If Int(CDbl(vD(i, 1))) >= CLng(Date) Then
                    For j = 1 To GP_COL_PMAX - GP_COL_P1 + 1
                        nome = TestoPulito(vP(i, j))
                        If Len(nome) > 0 Then
                            chiave = Chiave3(nome, vD(i, 1), vF(i, 1))
                            If Not dCal.Exists(chiave) Then dCal.Add chiave, New Collection
                            dCal(chiave).Add cal.Cells(i, GP_COL_P1 + j - 1).Address(False, False)
                        End If
                    Next j
                End If
            End If
        End If
    Next i

    ' --- Elenco: prenotazioni future ---
    ultE = el.Cells(el.Rows.Count, 3).End(xlUp).Row
    If ultE >= 2 Then
        vE = el.Range("A1:H" & ultE).Value
        vOra = el.Range("H1:H" & ultE).Value2
        For i = 2 To ultE
            If VarType(vE(i, 7)) = vbDate Then
                If Int(CDbl(vE(i, 7))) >= CLng(Date) Then
                    nome = TestoPulito(vE(i, 3))
                    If Len(nome) > 0 Then
                        chiave = Chiave3(nome, vE(i, 7), vOra(i, 1))
                        If Not dEl.Exists(chiave) Then dEl.Add chiave, New Collection
                        dEl(chiave).Add i
                    End If
                End If
            End If
        Next i
    End If

    ' --- Calendario senza elenco (o con nome diverso) ---
    For Each k In dCal.Keys
        Set celle = dCal(k)
        n = 0
        If dEl.Exists(k) Then n = dEl(k).Count
        For j = n + 1 To celle.Count
            simile = NomeSimileInElenco(CStr(k), dCal, dEl, spiegate, rigaSimile)
            If Len(simile) > 0 Then
                ris.Add Array("Nome diverso", ParteNome(CStr(k)) & " nel Calendario, " & simile & " in elenco (riga " & rigaSimile & ") - " & ParteSeduta(CStr(k)), GP_FOGLIO_CAL, celle(j), _
                              celle(j), rigaSimile, ParteNome(CStr(k)), simile, ParteData(CStr(k)), ParteMinuti(CStr(k)))
            Else
                ris.Add Array("Senza prenotazione", ParteNome(CStr(k)) & " e' nel Calendario ma non in elenco - " & ParteSeduta(CStr(k)), GP_FOGLIO_CAL, celle(j), _
                              celle(j), 0, ParteNome(CStr(k)), "", ParteData(CStr(k)), ParteMinuti(CStr(k)))
            End If
        Next j
    Next k

    ' --- Elenco senza Calendario ---
    For Each k In dEl.Keys
        Set righe = dEl(k)
        n = 0
        If dCal.Exists(k) Then n = dCal(k).Count
        For j = n + 1 To righe.Count
            If Not spiegate.Exists(CStr(righe(j))) Then
                ris.Add Array("Non nel Calendario", ParteNome(CStr(k)) & " e' prenotato in elenco ma non compare nel Calendario - " & ParteSeduta(CStr(k)), GP_FOGLIO_EL, "C" & righe(j), _
                              "", righe(j), "", ParteNome(CStr(k)), ParteData(CStr(k)), ParteMinuti(CStr(k)))
            End If
        Next j
    Next k

    Set Incongruenze = ris
End Function

' chiave: COGNOME|data|minuti
Private Function Chiave3(ByVal nome As String, ByVal d As Variant, ByVal ora As Variant) As String
    Dim minuti As Long
    If IsNumeric(ora) And Len(Trim$(CStr(ora))) > 0 Then minuti = CLng((CDbl(ora) - Int(CDbl(ora))) * 1440)
    Chiave3 = nome & "|" & CLng(Int(CDbl(d))) & "|" & minuti
End Function

Private Function ParteNome(ByVal chiave As String) As String
    ParteNome = Split(chiave, "|")(0)
End Function

Private Function ParteData(ByVal chiave As String) As Long
    ParteData = CLng(Split(chiave, "|")(1))
End Function

Private Function ParteMinuti(ByVal chiave As String) As Long
    ParteMinuti = CLng(Split(chiave, "|")(2))
End Function

Private Function ParteSeduta(ByVal chiave As String) As String
    Dim p() As String
    p = Split(chiave, "|")
    ParteSeduta = Format$(CDate(CLng(p(1))), "ddd dd/mm/yyyy") & " ore " & Format$(CLng(p(2)) / 1440, "hh:mm")
End Function

' Nello stesso turno, una prenotazione in elenco senza riscontro nel Calendario con un cognome molto simile
Private Function NomeSimileInElenco(ByVal chiave As String, dCal As Object, dEl As Object, spiegate As Object, ByRef riga As Long) As String
    Dim p() As String, k As Variant, q() As String, righe As Collection, n As Long, j As Long
    p = Split(chiave, "|")
    For Each k In dEl.Keys
        q = Split(CStr(k), "|")
        If q(1) = p(1) And q(2) = p(2) And q(0) <> p(0) Then
            Set righe = dEl(k)
            n = 0
            If dCal.Exists(k) Then n = dCal(k).Count
            For j = n + 1 To righe.Count
                If Not spiegate.Exists(CStr(righe(j))) Then
                    If Distanza(p(0), q(0)) <= 2 Then
                        spiegate.Add CStr(righe(j)), True
                        riga = righe(j)
                        NomeSimileInElenco = q(0)
                        Exit Function
                    End If
                End If
            Next j
        End If
    Next k
End Function

' Distanza di Levenshtein (quante lettere cambiano tra due cognomi)
Private Function Distanza(ByVal a As String, ByVal b As String) As Long
    Dim i As Long, j As Long, costo As Long, d() As Long
    If Len(a) = 0 Then Distanza = Len(b): Exit Function
    If Len(b) = 0 Then Distanza = Len(a): Exit Function
    ReDim d(0 To Len(a), 0 To Len(b))
    For i = 0 To Len(a): d(i, 0) = i: Next i
    For j = 0 To Len(b): d(0, j) = j: Next j
    For i = 1 To Len(a)
        For j = 1 To Len(b)
            If Mid$(a, i, 1) = Mid$(b, j, 1) Then costo = 0 Else costo = 1
            d(i, j) = Application.WorksheetFunction.Min(d(i - 1, j) + 1, d(i, j - 1) + 1, d(i - 1, j - 1) + costo)
        Next j
    Next i
    Distanza = d(Len(a), Len(b))
End Function

' ---------------------------------------------------------------- foglio Verifica
Public Sub VerificaDati()
    Dim ws As Worksheet, elenco As Collection, it As Variant, r As Long, eventi As Boolean, nuovo As Boolean

    eventi = Application.EnableEvents
    Application.EnableEvents = False                    ' niente seconda verifica dall'apertura del foglio
    On Error GoTo Fine
    Set elenco = Incongruenze()
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_VERIFICA)
    On Error GoTo Fine
    Application.ScreenUpdating = False
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = FOGLIO_VERIFICA
    End If
    SbloccaFoglio ws
    ws.Visible = xlSheetVisible                         ' la linguetta puo' essere nascosta (fogli tecnici)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False

    ' foglio in stile app (si ridisegna ogni volta: cosi' anche un foglio Verifica vecchio prende il nuovo aspetto)
    ws.Cells.Hyperlinks.Delete
    ws.Cells.Clear
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10
    ws.Cells.Interior.Color = RGB(243, 245, 248)
    ws.Cells.VerticalAlignment = xlCenter
    ws.Cells.RowHeight = 15
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 20
    ws.Columns("C").ColumnWidth = 78
    ws.Columns("D").ColumnWidth = 7
    ws.Columns("E").ColumnWidth = 24
    ws.Columns("F").ColumnWidth = 22
    ws.Columns("G").ColumnWidth = 2
    ws.Columns("H:O").Hidden = True                     ' dati per le correzioni

    ' intestazione bianca con titolo e pulsanti
    ws.Rows(1).RowHeight = 32
    ws.Rows(2).RowHeight = 24
    ws.Rows(3).RowHeight = 10
    ws.Range("A1:G2").Interior.Color = RGB(255, 255, 255)
    With ws.Range("A2:G2").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(221, 227, 234)
    End With
    With ws.Range("C1")
        .Value = "Verifica dati"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = RGB(22, 58, 92)
        .VerticalAlignment = xlBottom
    End With
    With ws.Range("C2")
        .Value = "Calendario ed elenco a confronto (sedute future)  -  controllata alle " & Format$(Now, "hh:mm") & "  -  " & _
                 IIf(elenco.Count = 0, "nessuna incongruenza", elenco.Count & IIf(elenco.Count = 1, " incongruenza", " incongruenze"))
        .Font.Color = RGB(91, 101, 115)
    End With
    PulsantiVerifica ws

    r = 4
    If elenco.Count = 0 Then
        ws.Rows(r).RowHeight = 44
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, 6))
            .Interior.Color = RGB(220, 252, 231)
            .BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(187, 230, 200)
        End With
        With ws.Cells(r, 3)
            .Value = ChrW(10003) & "  Nessuna incongruenza: Calendario ed elenco coincidono."
            .Font.Size = 11
            .Font.Bold = True
            .Font.Color = RGB(20, 83, 45)
        End With
    Else
        ' intestazione della tabella
        ws.Rows(r).RowHeight = 26
        ws.Range("B4:F4").Value = Array("Tipo", "Descrizione", "", "Correzione", "")
        With ws.Range("B4:F4")
            .Interior.Color = RGB(255, 255, 255)
            .Font.Size = 9
            .Font.Bold = True
            .Font.Color = RGB(91, 101, 115)
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Color = RGB(221, 227, 234)
        End With
        ws.Range("B4").IndentLevel = 1
        r = 5
        For Each it In elenco
            ws.Rows(r).RowHeight = 34
            With ws.Range(ws.Cells(r, 2), ws.Cells(r, 6))
                .Interior.Color = RGB(255, 255, 255)
                .Borders(xlEdgeBottom).LineStyle = xlContinuous
                .Borders(xlEdgeBottom).Color = RGB(237, 240, 244)
            End With
            With ws.Cells(r, 2)
                .Value = it(0)
                .IndentLevel = 1
                .Font.Bold = True
                .Font.Size = 9.5
                Select Case it(0)
                    Case "Nome diverso": .Font.Color = RGB(109, 40, 217)
                    Case "Non nel Calendario": .Font.Color = RGB(185, 28, 28)
                    Case Else: .Font.Color = RGB(154, 52, 18)
                End Select
            End With
            ws.Cells(r, 3).Value = it(1)
            ws.Cells(r, 3).WrapText = True
            ws.Cells(r, 3).Font.Color = RGB(31, 41, 55)
            ws.Hyperlinks.Add Anchor:=ws.Cells(r, 4), Address:="", SubAddress:="'" & it(2) & "'!" & it(3), TextToDisplay:="Vai  >"
            StileVerifica ws.Cells(r, 4), RGB(31, 78, 121)
            Select Case it(0)
                Case "Nome diverso"
                    Correzione ws, r, 5, "Correggi il Calendario", "CAL_NOME_EL"
                    Correzione ws, r, 6, "Correggi l'elenco", "EL_NOME_CAL"
                Case "Senza prenotazione"
                    Correzione ws, r, 5, "Completa la prenotazione", "PRENOTA"
                    Correzione ws, r, 6, "Libera il posto", "LIBERA"
                Case "Non nel Calendario"
                    Correzione ws, r, 5, "Metti nel Calendario", "METTI"
                    Correzione ws, r, 6, "Annulla la prenotazione", "ANNULLA"
            End Select
            ws.Cells(r, 10).NumberFormat = "@"
            ws.Cells(r, 10).Value = it(4)
            ws.Cells(r, 11).Value = it(5)
            ws.Cells(r, 12).NumberFormat = "@"
            ws.Cells(r, 12).Value = it(6)
            ws.Cells(r, 13).NumberFormat = "@"
            ws.Cells(r, 13).Value = it(7)
            ws.Cells(r, 14).Value = it(8)
            ws.Cells(r, 15).Value = it(9)
            r = r + 1
        Next it
        ' margine in basso e bordo della scheda
        ws.Rows(r).RowHeight = 10
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 6)).Interior.Color = RGB(255, 255, 255)
        ws.Range(ws.Cells(4, 2), ws.Cells(r, 6)).BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(221, 227, 234)

        ' spiegazione
        r = r + 2
        NotaVerifica ws, r, "Per correggere: un clic su una delle due correzioni (prima di cambiare qualcosa chiede conferma). Dopo ogni correzione la verifica si ripete da sola, e anche ogni volta che apri questo foglio."
        NotaVerifica ws, r + 1, "Nome diverso: ""Correggi il Calendario"" scrive il nome dell'elenco nel Calendario, ""Correggi l'elenco"" il contrario.   Senza prenotazione: ""Completa la prenotazione"" apre la finestra con quel posto, ""Libera il posto"" toglie il cognome dal Calendario."
        NotaVerifica ws, r + 2, "Non nel Calendario: ""Metti nel Calendario"" usa il primo posto libero del turno, ""Annulla la prenotazione"" la toglie dall'elenco.   ""Vai"" mostra il punto nel Calendario o nell'elenco."
    End If
    RiproteggiFoglio ws
    NascondiSelezione ws
    Err.Clear
Fine:
    If Err.Number <> 0 Then MsgBox "Errore nella verifica: " & Err.Description, vbExclamation, "Verifica"
    Application.ScreenUpdating = True
    Application.EnableEvents = eventi
End Sub

' Pulsanti in alto: "< Home" a sinistra, "Verifica di nuovo" a destra (ricreati ogni volta)
Private Sub PulsantiVerifica(ws As Worksheet)
    Dim i As Long, dx As Single
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 3) = "ver" Then ws.Shapes(i).Delete
    Next i
    dx = ws.Range("F1").Left + ws.Columns("F").Width
    Bottone ws, "verHome", ws.Range("B1").Left + 2, 14, 64, 30, "< Home", "VaiHome", False
    Bottone ws, "verRifai", dx - 130, 14, 130, 30, "Verifica di nuovo", "VerificaDati", True
End Sub

Private Sub StileVerifica(cella As Range, ByVal colore As Long)
    cella.Font.Name = "Segoe UI"
    cella.Font.Size = 9.5
    cella.Font.Bold = True
    cella.Font.Underline = xlUnderlineStyleNone
    cella.Font.Color = colore
    cella.HorizontalAlignment = xlCenter
    cella.VerticalAlignment = xlCenter
End Sub

Private Sub NotaVerifica(ws As Worksheet, ByVal r As Long, ByVal testo As String)
    ws.Cells(r, 2).Value = testo
    ws.Cells(r, 2).Font.Size = 9
    ws.Cells(r, 2).Font.Color = RGB(91, 101, 115)
    ws.Rows(r).RowHeight = 18
End Sub

' Dopo un link "Vai" del foglio Verifica: mostra la seduta dalla colonna A, lasciando selezionata la cella
Public Sub SistemaVistaCella()
    Dim r As Long, h As Long
    If ActiveSheet.Name = GP_FOGLIO_CAL Then
        r = ActiveCell.Row
        For h = r To r - 6 Step -1
            If h < 1 Then Exit For
            If CStr(ActiveSheet.Cells(h, 2).Value) = "Data" Then Exit For
        Next h
        If h < 1 Then h = r
        ActiveWindow.ScrollColumn = 1
        ActiveWindow.ScrollRow = h
    ElseIf ActiveSheet.Name = GP_FOGLIO_EL Then
        ActiveWindow.ScrollColumn = 1
        If ActiveCell.Row > 3 Then ActiveWindow.ScrollRow = ActiveCell.Row - 3
        ActiveSheet.Rows(ActiveCell.Row).Select
    End If
End Sub

' Link "correzione" nella colonna col: porta alla cella stessa (il resto lo fa DopoClicVerifica); il codice dell'azione va nelle colonne nascoste H/I
Private Sub Correzione(ws As Worksheet, ByVal r As Long, ByVal col As Long, ByVal testo As String, ByVal azione As String)
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, col), Address:="", SubAddress:="'" & FOGLIO_VERIFICA & "'!" & ws.Cells(r, col).Address(False, False), TextToDisplay:=testo
    StileVerifica ws.Cells(r, col), IIf(azione = "ANNULLA" Or azione = "LIBERA", RGB(185, 28, 28), RGB(31, 78, 121))
    ws.Cells(r, IIf(col = 5, 8, 9)).Value = azione
End Sub

' Chiamata da Workbook_SheetFollowHyperlink per i link del foglio Verifica:
' "Vai" (porta al Calendario o all'elenco) oppure una delle due correzioni
Public Sub DopoClicVerifica()
    Dim ws As Worksheet, r As Long, azione As String
    If ActiveSheet.Name <> FOGLIO_VERIFICA Then
        SistemaVistaCella
        Exit Sub
    End If
    Set ws = ActiveSheet
    r = ActiveCell.Row
    Select Case ActiveCell.Column
        Case 5: azione = CStr(ws.Cells(r, 8).Value)
        Case 6: azione = CStr(ws.Cells(r, 9).Value)
        Case Else: Exit Sub
    End Select
    If Len(azione) = 0 Then Exit Sub
    If Correggi(azione, CStr(ws.Cells(r, 10).Value), CLng(Val(ws.Cells(r, 11).Value)), CStr(ws.Cells(r, 12).Value), _
                CStr(ws.Cells(r, 13).Value), CLng(Val(ws.Cells(r, 14).Value)), CLng(Val(ws.Cells(r, 15).Value))) Then VerificaDati
End Sub

' Esegue una correzione dopo aver controllato che i dati siano ancora quelli della verifica.
' Restituisce True se la verifica va ripetuta.
Private Function Correggi(ByVal azione As String, ByVal calCella As String, ByVal elRiga As Long, ByVal nomeCal As String, _
                          ByVal nomeEl As String, ByVal dataL As Long, ByVal minuti As Long) As Boolean
    Const TITOLO As String = "Correzione"
    Dim cal As Worksheet, el As Worksheet, cella As Range, d As Date, ora As Double, seduta As String
    Dim t As Variant, riga As Long, col As Long, marca As String
    If SolaLettura(TITOLO) Then Exit Function

    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    Set el = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    d = CDate(dataL)
    ora = minuti / 1440
    seduta = Format$(d, "dddd dd/mm/yyyy") & " ore " & Format$(ora, "hh:mm")
    If Len(calCella) > 0 Then Set cella = cal.Range(calCella)

    ' i dati devono essere ancora quelli trovati dalla verifica
    If Not cella Is Nothing Then
        If TestoPulito(cella.Value) <> nomeCal Then GoTo Cambiati
    End If
    If elRiga > 0 Then
        If TestoPulito(el.Cells(elRiga, 3).Value) <> nomeEl Then GoTo Cambiati
        If VarType(el.Cells(elRiga, 7).Value) <> vbDate Then GoTo Cambiati
        If Int(CDbl(el.Cells(elRiga, 7).Value)) <> dataL Then GoTo Cambiati
        marca = TestoPulito(el.Cells(elRiga, 1).Value)
    End If

    On Error GoTo Errore
    Select Case azione
        Case "CAL_NOME_EL"
            If MsgBox("Nel Calendario scrivo " & nomeEl & " al posto di " & nomeCal & "?" & vbLf & "(" & seduta & ")", vbQuestion + vbYesNo, TITOLO) = vbNo Then Exit Function
            cella.Value = nomeEl
            ScriviRegistroOperazioni "Correzione: nome nel Calendario", marca, d, ora, 0, 0

        Case "EL_NOME_CAL"
            If MsgBox("Nell'elenco (riga " & elRiga & ") scrivo " & nomeCal & " al posto di " & nomeEl & "?" & vbLf & "(" & seduta & ")", vbQuestion + vbYesNo, TITOLO) = vbNo Then Exit Function
            el.Cells(elRiga, 3).Value = nomeCal
            ScriviRegistroOperazioni "Correzione: cognome nell'elenco", marca, d, ora, 0, 0

        Case "LIBERA"
            If MsgBox("Tolgo " & nomeCal & " dal Calendario?" & vbLf & "(" & seduta & ")" & vbLf & vbLf & _
                      "Il posto torna libero. Fallo solo se il candidato non deve fare l'esame in quel turno.", vbExclamation + vbYesNo + vbDefaultButton2, TITOLO) = vbNo Then Exit Function
            cella.ClearContents
            ScriviRegistroOperazioni "Correzione: posto liberato nel Calendario", "", d, ora, 0, 0

        Case "PRENOTA"
            ' la finestra di prenotazione parte con quel posto e quel cognome gia' scelti
            cal.Activate
            cella.Select
            ApriPrenotazione
            Correggi = True
            Exit Function

        Case "METTI"
            For Each t In TurniSeduta(d)
                If Abs(t(1) - ora) < 0.0003 Then riga = t(0): Exit For
            Next t
            If riga = 0 Then
                MsgBox "Nel Calendario non trovo il turno di " & seduta & "." & vbLf & "Sposta la prenotazione con ""Cerca"".", vbExclamation, TITOLO
                Exit Function
            End If
            col = PrimaPostazioneLibera(riga)
            If col = 0 Then
                MsgBox "Il turno di " & seduta & " e' completo." & vbLf & "Sposta la prenotazione con ""Cerca"" oppure libera un posto.", vbExclamation, TITOLO
                Exit Function
            End If
            If MsgBox("Scrivo " & nomeEl & " nel Calendario, postazione " & (col - GP_COL_P1 + 1) & "?" & vbLf & "(" & seduta & ")", vbQuestion + vbYesNo, TITOLO) = vbNo Then Exit Function
            cal.Cells(riga, col).Value = nomeEl
            ScriviRegistroOperazioni "Correzione: cognome messo nel Calendario", marca, d, ora, 0, 0

        Case "ANNULLA"
            ' chiede conferma, registra e salva da sola
            Correggi = AnnullaPrenotazione(elRiga, nomeEl, d, ora)
            Exit Function

        Case Else
            Exit Function
    End Select
    ThisWorkbook.Save
    Correggi = True
    Exit Function

Cambiati:
    MsgBox "I dati sono cambiati dopo la verifica: la ripeto.", vbInformation, TITOLO
    Correggi = True
    Exit Function
Errore:
    MsgBox "Errore durante la correzione: " & Err.Description, vbCritical, TITOLO
    Correggi = True
End Function
