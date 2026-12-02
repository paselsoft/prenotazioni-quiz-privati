Attribute VB_Name = "modScadenze"
Option Explicit

' ============================================================================
' FOGLIO SCADENZE: candidati con la pratica che scade presto e prove ancora
' disponibili, senza una prova gia' prenotata. Sono quelli da avvisare.
'   ApriScadenze      -> pulsante "Pratiche in scadenza" della Home (Azioni rapide)
'   MostraScadenze    -> ridisegna il foglio (anche ogni volta che lo si apre)
'   NumeroScadenze    -> usato dalla Home per l'avviso
'   PostiVicini       -> sedute dei prossimi giorni con posti liberi (avviso della Home e fascia in alto)
'   DopoClicScadenze  -> link "Prenota" (Questa_cartella_di_lavoro)
' Giorni di anticipo nel foglio Impostazioni ("Pratiche in scadenza: giorni di anticipo").
' Richiede modGestionePrenotazioni, modImpostazioni, modPrimaData, modProtezione,
' modSettimana (pulsanti) e modHome (NascondiSelezione).
' ============================================================================

Public Const FOGLIO_SCADENZE As String = "Scadenze"
Private Const RIGA_INTEST As Long = 5
Private Const BLU_SCURO As Long = 7949855           ' RGB(31, 78, 121)
Private Const BLU_TESTO As Long = 6044182           ' RGB(22, 58, 92)
Private Const GRIGIO As Long = 7562587               ' RGB(91, 101, 115)

Public Sub ApriScadenze()
    MostraScadenze
End Sub

Public Function NumeroScadenze() As Long
    NumeroScadenze = Scadenze().Count
End Function

' Sedute da domani a "giorni a ridosso" (Impostazioni) con ancora posti liberi,
' es. "ven 05/12 (3 posti), lun 08/12 (1 posto)". Vuoto = nessuna.
' In candidati: quanti candidati in scadenza hanno la prima data utile in una di queste sedute.
Public Function PostiVicini(ByRef candidati As Long) As String
    Dim s As Variant, limite As Date, testo As String, it As Variant, rigaTurno As Long, pd As Date
    candidati = 0
    limite = Date + GiorniPostiVicini()
    For Each s In SeduteFuture()
        If s(0) > limite Then Exit For
        If s(0) > Date And s(1) > 0 Then
            testo = testo & IIf(Len(testo) > 0, ", ", "") & Format$(s(0), "ddd dd/mm") & " (" & s(1) & IIf(s(1) = 1, " posto)", " posti)")
        End If
    Next s
    If Len(testo) = 0 Then Exit Function
    For Each it In Scadenze()
        rigaTurno = 0
        pd = PrimaDataUtile(CStr(it(0)), CStr(it(1)), CDate(it(4)), rigaTurno)
        If pd > 0 And pd <= limite Then candidati = candidati + 1
    Next it
    PostiVicini = testo
End Function

' Collection di Array(cognome, nome, telefono, email, data pratica, scadenza, prove usate, ultima prova)
' ordinata per scadenza
Public Function Scadenze() As Collection
    Dim ws As Worksheet, ult As Long, v As Variant, i As Long, chiave As String, k As Variant
    Dim persone As Object, p As Variant, dp As Date, scad As Date, d0 As Date, limite As Date
    Dim mesiVal As Long, maxProve As Long, ris As New Collection, j As Long, inserito As Boolean
    Dim prove As Long, ultima As Date, futura As Boolean

    Set Scadenze = ris
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If ult < 2 Then Exit Function
    v = ws.Range(ws.Cells(1, 1), ws.Cells(ult, GP_COL_EL_PRATICA)).Value
    mesiVal = MesiValiditaPratica()
    maxProve = ProveMassime()
    limite = Date + GiorniAvvisoScadenza()

    ' per ogni persona: pratica piu' recente e riga con i recapiti (le righe in alto sono le piu' recenti)
    Set persone = CreateObject("Scripting.Dictionary")
    For i = 2 To ult
        If Len(TestoPulito(v(i, 3))) > 0 Then
            chiave = TestoPulito(v(i, 3)) & "|" & TestoPulito(v(i, 4))
            If Not persone.Exists(chiave) Then persone.Add chiave, Array(i, CDate(0))
            If VarType(v(i, GP_COL_EL_PRATICA)) = vbDate Then
                dp = Int(CDbl(v(i, GP_COL_EL_PRATICA)))
                If dp > persone(chiave)(1) Then persone(chiave) = Array(persone(chiave)(0), dp)
            End If
        End If
    Next i

    For Each k In persone.Keys
        p = persone(k)
        dp = p(1)
        If dp > 0 Then
            scad = DateAdd("m", mesiVal, dp)
            If scad >= Date And scad <= limite Then
                prove = 0: ultima = 0: futura = False
                For i = 2 To ult
                    If VarType(v(i, 7)) = vbDate Then
                        If TestoPulito(v(i, 3)) & "|" & TestoPulito(v(i, 4)) = k Then
                            d0 = Int(CDbl(v(i, 7)))
                            If d0 >= Date Then futura = True
                            If d0 >= dp And d0 <= scad Then
                                prove = prove + 1
                                If d0 > ultima Then ultima = d0
                            End If
                        End If
                    End If
                Next i
                If Not futura And prove < maxProve Then
                    ' inserimento ordinato per scadenza
                    inserito = False
                    For j = 1 To ris.Count
                        If scad < ris(j)(5) Then
                            ris.Add Array(Split(k, "|")(0), Split(k, "|")(1), CStr(v(p(0), 5)), CStr(v(p(0), 6)), dp, scad, prove, ultima), Before:=j
                            inserito = True
                            Exit For
                        End If
                    Next j
                    If Not inserito Then ris.Add Array(Split(k, "|")(0), Split(k, "|")(1), CStr(v(p(0), 5)), CStr(v(p(0), 6)), dp, scad, prove, ultima)
                End If
            End If
        End If
    Next k
End Function

' ---------------------------------------------------------------- disegno
Public Sub MostraScadenze()
    Dim ws As Worksheet, elenco As Collection, it As Variant, r As Long, eventi As Boolean
    Dim primaData As Date, rigaTurno As Long, col As Long, cal As Worksheet, cella As Range, giorni As Long
    Dim vicini As String, limite As Date, nVicini As Long, s As Variant

    Set ws = FoglioScadenze()
    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    eventi = Application.EnableEvents
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo Fine
    SbloccaFoglio ws
    Set elenco = Scadenze()

    With ws.Range("A3:M400")
        .Hyperlinks.Delete
        .Clear
        .Interior.Color = RGB(243, 245, 248)
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    ws.Range("A3:M400").RowHeight = 15
    ws.Rows(3).RowHeight = 10
    ws.Rows(4).RowHeight = 10
    ' fascia in alto: sedute vicine che hanno ancora posti liberi
    limite = Date + GiorniPostiVicini()
    For Each s In SeduteFuture()
        If s(0) > limite Then Exit For
        If s(0) > Date And s(1) > 0 Then vicini = vicini & IIf(Len(vicini) > 0, ", ", "") & Format$(s(0), "ddd dd/mm") & " (" & s(1) & IIf(s(1) = 1, " posto)", " posti)")
    Next s
    If Len(vicini) > 0 Then
        ws.Rows(3).RowHeight = 28
        ws.Rows(4).RowHeight = 8
        With ws.Range(ws.Cells(3, 2), ws.Cells(3, 11))
            .Interior.Color = RGB(255, 247, 237)
            .Borders(xlEdgeLeft).LineStyle = xlContinuous
            .Borders(xlEdgeLeft).Weight = xlThick
            .Borders(xlEdgeLeft).Color = RGB(234, 88, 12)
        End With
        With ws.Cells(3, 3)
            .Value = "Posti ancora liberi nei prossimi " & GiorniPostiVicini() & " giorni: " & vicini & ".  In verde i candidati che possono prenderli: chiamali per primi."
            .Font.Bold = True
            .Font.Color = RGB(138, 58, 15)
        End With
    End If

    ws.Range("C2").Value = IIf(elenco.Count = 0, "Nessun candidato da avvisare", elenco.Count & IIf(elenco.Count = 1, " candidato", " candidati")) & _
                           " con la pratica che scade entro " & GiorniAvvisoScadenza() & " giorni, prove ancora disponibili e nessuna prova prenotata  -  aggiornato alle " & Format$(Now, "hh:mm")

    r = RIGA_INTEST
    ws.Rows(r).RowHeight = 26
    ws.Range(ws.Cells(r, 3), ws.Cells(r, 11)).Value = Array("Candidato", "Telefono", "Email", "Pratica", "Scadenza", "Giorni", "Prove usate", "Prima data utile", "")
    With ws.Range(ws.Cells(r, 2), ws.Cells(r, 11))
        .Interior.Color = RGB(255, 255, 255)
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = GRIGIO
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = RGB(221, 227, 234)
    End With

    For Each it In elenco
        r = r + 1
        ws.Rows(r).RowHeight = 30
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, 11))
            .Interior.Color = RGB(255, 255, 255)
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Color = RGB(237, 240, 244)
        End With
        ws.Cells(r, 3).Value = it(0) & " " & it(1)
        ws.Cells(r, 3).Font.Bold = True
        ws.Cells(r, 3).Font.Color = BLU_TESTO
        ws.Cells(r, 4).NumberFormat = "@"
        ws.Cells(r, 4).Value = it(2)
        ws.Cells(r, 5).Value = LCase$(Replace(it(3), ";", ""))
        ws.Cells(r, 6).NumberFormat = "@"
        ws.Cells(r, 6).Value = Format$(it(4), "dd/mm/yyyy")
        ws.Cells(r, 7).NumberFormat = "@"
        ws.Cells(r, 7).Value = Format$(it(5), "dd/mm/yyyy")
        giorni = it(5) - Date
        ws.Cells(r, 8).Value = giorni
        ws.Cells(r, 8).HorizontalAlignment = xlCenter
        ws.Cells(r, 8).Font.Bold = True
        ws.Cells(r, 8).Font.Color = IIf(giorni <= 14, RGB(185, 28, 28), RGB(154, 52, 18))
        ws.Cells(r, 9).Value = it(6) & " di " & ProveMassime() & IIf(it(7) > 0, "  (ultima " & Format$(it(7), "dd/mm") & ")", "")
        ' prima data utile e link "Prenota" al primo posto libero di quel turno
        rigaTurno = 0
        primaData = PrimaDataUtile(CStr(it(0)), CStr(it(1)), CDate(it(4)), rigaTurno)
        If primaData > 0 And rigaTurno > 0 Then
            ws.Cells(r, 10).NumberFormat = "@"
            ws.Cells(r, 10).Value = Format$(primaData, "ddd dd/mm/yyyy") & " " & Format$(OraDi(cal.Cells(rigaTurno, GP_COL_ORA).Value2), "hh:mm")
            If Len(vicini) > 0 And primaData <= limite Then
                ' posto a ridosso della seduta: da chiamare subito
                nVicini = nVicini + 1
                ws.Cells(r, 10).Interior.Color = RGB(220, 252, 231)
                ws.Cells(r, 10).Font.Color = RGB(20, 83, 45)
                ws.Cells(r, 10).Font.Bold = True
                ws.Cells(r, 3).Interior.Color = RGB(220, 252, 231)
            End If
            col = PrimaPostazioneLibera(rigaTurno)
            If col > 0 Then
                Set cella = ws.Cells(r, 11)
                ws.Hyperlinks.Add Anchor:=cella, Address:="", SubAddress:="'" & GP_FOGLIO_CAL & "'!" & cal.Cells(rigaTurno, col).Address(False, False), TextToDisplay:="Prenota  >"
                cella.Font.Name = "Segoe UI"
                cella.Font.Size = 10
                cella.Font.Bold = True
                cella.Font.Underline = xlUnderlineStyleNone
                cella.Font.Color = BLU_SCURO
                cella.HorizontalAlignment = xlCenter
            End If
        Else
            ws.Cells(r, 10).Value = "nessuna seduta aperta utile"
            ws.Cells(r, 10).Font.Color = RGB(185, 28, 28)
        End If
    Next it

    If elenco.Count = 0 Then
        r = r + 1
        ws.Rows(r).RowHeight = 36
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 11)).Interior.Color = RGB(255, 255, 255)
        ws.Cells(r, 3).Value = "Nessun candidato da avvisare: tutte le pratiche in scadenza hanno gia' una prova prenotata o le prove esaurite."
        ws.Cells(r, 3).Font.Color = RGB(22, 101, 52)
    End If
    r = r + 1
    ws.Rows(r).RowHeight = 10
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 11)).Interior.Color = RGB(255, 255, 255)
    ws.Range(ws.Cells(RIGA_INTEST, 2), ws.Cells(r, 11)).BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(221, 227, 234)
    With ws.Cells(r + 2, 3)
        .Value = "Contatta il candidato; se vuole prenotare, ""Prenota >"" apre la finestra sul turno della prima data utile: scegli il candidato dalla lista."
        .Font.Size = 9
        .Font.Color = GRIGIO
    End With

    ws.Activate
    NascondiSelezione ws
    Err.Clear
Fine:
    If Err.Number <> 0 Then MsgBox "Errore nel disegno delle scadenze: " & Err.Description, vbExclamation, "Errore"
    RiproteggiFoglio ws
    Application.ScreenUpdating = True
    Application.EnableEvents = eventi
End Sub

Public Sub StampaScadenze()
    Dim ws As Worksheet
    Set ws = FoglioScadenze()
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintArea = "$B$1:$K$" & ws.Cells(ws.Rows.Count, 3).End(xlUp).Row + 1
    End With
    ws.PrintPreview
End Sub

' Dopo il clic su "Prenota": il link ha portato al posto libero nel Calendario
Public Sub DopoClicScadenze()
    If ActiveSheet.Name <> GP_FOGLIO_CAL Then Exit Sub
    If Len(TestoPulito(ActiveCell.Value)) = 0 Then
        ApriPrenotazione
        MostraScadenze
    Else
        SistemaVistaCella
    End If
End Sub

' ---------------------------------------------------------------- foglio
Private Function FoglioScadenze() As Worksheet
    Dim ws As Worksheet, attivo As Worksheet, dopo As Worksheet, dx As Single, x As Single, n As Variant
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_SCADENZE)
    For Each n In Array("Sedute aperte", "Settimana", "Home")
        If dopo Is Nothing Then Set dopo = ThisWorkbook.Worksheets(CStr(n))
    Next n
    On Error GoTo 0
    If Not ws Is Nothing Then Set FoglioScadenze = ws: Exit Function

    Set attivo = ActiveSheet
    If dopo Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    Else
        Set ws = ThisWorkbook.Worksheets.Add(After:=dopo)
    End If
    ws.Name = FOGLIO_SCADENZE
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10
    ws.Cells.Interior.Color = RGB(243, 245, 248)
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 9
    ws.Columns("C").ColumnWidth = 30
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 30
    ws.Columns("F:G").ColumnWidth = 11
    ws.Columns("H").ColumnWidth = 8
    ws.Columns("I").ColumnWidth = 18
    ws.Columns("J").ColumnWidth = 22
    ws.Columns("K").ColumnWidth = 12
    ws.Columns("L").ColumnWidth = 2

    ws.Rows(1).RowHeight = 32
    ws.Rows(2).RowHeight = 24
    ws.Range("A1:L2").Interior.Color = RGB(255, 255, 255)
    With ws.Range("A2:L2").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(221, 227, 234)
    End With
    With ws.Range("C1")
        .Value = "Pratiche in scadenza"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = BLU_TESTO
        .VerticalAlignment = xlBottom
    End With
    ws.Range("C2").Font.Color = GRIGIO

    dx = ws.Range("K1").Left + ws.Columns("K").Width
    Bottone ws, "scaHome", ws.Range("B1").Left + 2, 14, ws.Columns("B").Width - 4, 30, "< Home", "VaiHome", False
    x = dx - 70
    Bottone ws, "scaStampa", x, 14, 70, 30, "Stampa", "StampaScadenze", True
    x = x - 8 - 100
    Bottone ws, "scaSedute", x, 14, 100, 30, "Sedute aperte", "ApriSeduteAperte", False

    attivo.Activate
    Set FoglioScadenze = ws
End Function
