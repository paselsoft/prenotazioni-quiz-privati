Attribute VB_Name = "modSeduteAperte"
Option Explicit

' ============================================================================
' FOGLIO SEDUTE APERTE: tutte le sedute future con almeno un posto libero,
' in un'unica tabella, con i posti liberi di ogni turno.
'   ApriSeduteAperte    -> pulsante "Sedute aperte" (Home e foglio Settimana)
'   MostraSeduteAperte  -> ridisegna l'elenco (anche ogni volta che si apre il foglio)
'   CercaDaSedute       -> pulsante "Cerca" (poi ridisegna l'elenco)
'   StampaSeduteAperte  -> anteprima di stampa
' Sotto la tabella, il dettaglio di ogni seduta aperta come nel foglio Settimana
' (cognomi per turno e postazione).
' Clic su un turno con posti liberi = nuova prenotazione con quel turno gia' scelto;
' clic su un posto "libero" del dettaglio = nuova prenotazione con quel posto;
' clic su un cognome = la prenotazione nel Calendario completo;
' clic su "Settimana" = la settimana di quella seduta nel foglio Settimana.
' (gestito da Workbook_SheetFollowHyperlink in Questa_cartella_di_lavoro)
' Richiede modGestionePrenotazioni, modEmailSeduta, modProtezione, modSettimana.
' ============================================================================

Public Const FOGLIO_SEDUTE As String = "Sedute aperte"
Private Const RIGA_INTEST As Long = 5               ' intestazione della tabella
Private Const COL_DATA As Long = 3                  ' C: seduta
Private Const COL_LIBERI As Long = 4                ' D: posti liberi
Private Const COL_TURNO1 As Long = 5                ' E..I: turni
Private Const MAX_TURNI As Long = 5
Private Const COL_EMAIL As Long = 10                ' J: stato email
Private Const COL_SETT As Long = 11                 ' K: link alla settimana
Private Const COL_DATA_NASCOSTA As Long = 26        ' Z: data della seduta (testo bianco)

Private Const BLU_SCURO As Long = 7949855           ' RGB(31, 78, 121)
Private Const BLU_TESTO As Long = 6044182           ' RGB(22, 58, 92)
Private Const GRIGIO As Long = 7562587               ' RGB(91, 101, 115)

' ---------------------------------------------------------------- pulsanti
Public Sub ApriSeduteAperte()
    MostraSeduteAperte
End Sub

Public Sub CercaDaSedute()
    ApriRicerca
    If ActiveSheet.Name = FOGLIO_SEDUTE Then MostraSeduteAperte
End Sub

Public Sub StampaSeduteAperte()
    Dim ws As Worksheet
    Set ws = FoglioSedute()
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintArea = "$B$1:$K$" & UltimaRigaUsata(ws) + 1
    End With
    ws.PrintPreview
End Sub

Public Sub VaiSettimanaDaSedute()
    ApriSettimana
End Sub

' ---------------------------------------------------------------- disegno
Public Sub MostraSeduteAperte()
    Dim ws As Worksheet, s As Variant, r As Long, n As Long, totLiberi As Long, eventi As Boolean
    Dim aperte As New Collection, d As Variant

    Set ws = FoglioSedute()
    eventi = Application.EnableEvents
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo Fine
    SbloccaFoglio ws

    With ws.Range("A3:Z800")
        .Hyperlinks.Delete
        .UnMerge
        .Clear
        .Interior.Color = RGB(243, 245, 248)
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    ws.Range("A3:Z800").RowHeight = 15
    ws.Rows(3).RowHeight = 10
    ws.Rows(4).RowHeight = 10

    ' intestazione della tabella
    r = RIGA_INTEST
    ws.Rows(r).RowHeight = 26
    ws.Cells(r, COL_DATA).Value = "Seduta"
    ws.Cells(r, COL_LIBERI).Value = "Posti liberi"
    ws.Cells(r, COL_TURNO1).Value = "Turni   (clic su un turno con posti liberi per prenotare)"
    ws.Cells(r, COL_EMAIL).Value = "Email"
    With ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT))
        .Interior.Color = RGB(255, 255, 255)
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = GRIGIO
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = RGB(221, 227, 234)
    End With
    ws.Cells(r, COL_LIBERI).HorizontalAlignment = xlCenter
    ws.Cells(r, COL_EMAIL).HorizontalAlignment = xlCenter

    ' una riga per seduta con posti liberi
    For Each s In SeduteFuture()
        If s(1) > 0 Then
            r = r + 1
            n = n + 1
            totLiberi = totLiberi + s(1)
            RigaSeduta ws, r, CDate(s(0))
            aperte.Add CDate(s(0))
        End If
    Next s

    If n = 0 Then
        r = r + 1
        ws.Rows(r).RowHeight = 40
        With ws.Cells(r, COL_DATA)
            .Value = "Nessuna seduta futura con posti liberi. Apri una nuova seduta dalla Home (""Nuova seduta"")."
            .Font.Color = GRIGIO
            .Font.Size = 11
        End With
        ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT)).Interior.Color = RGB(255, 255, 255)
    End If

    ' scheda bianca con bordo e margine in basso
    r = r + 1
    ws.Rows(r).RowHeight = 10
    ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT)).Interior.Color = RGB(255, 255, 255)
    ws.Range(ws.Cells(RIGA_INTEST, 2), ws.Cells(r, COL_SETT)).BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(221, 227, 234)
    If n > 0 Then
        Legenda ws, r + 2

        ' dettaglio di ogni seduta aperta (come nel foglio Settimana)
        r = r + 4
        ws.Rows(r).RowHeight = 28
        With ws.Cells(r, COL_DATA)
            .Value = "Dettaglio delle sedute aperte"
            .Font.Size = 12
            .Font.Bold = True
            .Font.Color = BLU_TESTO
        End With
        r = r + 1
        For Each d In aperte
            r = SchedaSeduta(ws, r, CDate(d))
        Next d
        LegendaSchede ws, r
    End If

    ' sottotitolo
    With ws.Range("C2")
        If n = 0 Then
            .Value = "Nessuna seduta aperta"
        Else
            .Value = n & IIf(n = 1, " seduta aperta", " sedute aperte") & "  -  " & totLiberi & IIf(totLiberi = 1, " posto libero", " posti liberi") & " in totale  -  aggiornato alle " & Format$(Now, "hh:mm")
        End If
    End With

    ws.Activate
    NascondiSelezione ws
    Err.Clear
Fine:
    If Err.Number <> 0 Then MsgBox "Errore nel disegno delle sedute aperte: " & Err.Description, vbExclamation, "Errore"
    RiproteggiFoglio ws
    Application.ScreenUpdating = True
    Application.EnableEvents = eventi
End Sub

' Una riga della tabella: data, posti liberi, turni, stato email, link alla settimana
Private Sub RigaSeduta(ws As Worksheet, ByVal r As Long, ByVal d As Date)
    Dim cal As Worksheet, t As Variant, j As Long, cella As Range, col As Long
    Dim liberi As Long, totale As Long, stato As String, testo As String

    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    ws.Rows(r).RowHeight = 38
    With ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT))
        .Interior.Color = RGB(255, 255, 255)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = RGB(237, 240, 244)
    End With

    ' data (in Z la data vera, per il link "Settimana")
    With ws.Cells(r, COL_DATA)
        .Value = UCase$(Left$(Format$(d, "dddd"), 1)) & Mid$(Format$(d, "dddd d mmmm yyyy"), 2)
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = BLU_TESTO
    End With
    ws.Cells(r, COL_DATA_NASCOSTA).Value = d
    ws.Cells(r, COL_DATA_NASCOSTA).Font.Color = RGB(243, 245, 248)

    ' turni
    j = 0
    For Each t In TurniSeduta(d)
        totale = totale + PostiRiga(t(0))
        liberi = liberi + t(2)
        If j < MAX_TURNI Then
            Set cella = ws.Cells(r, COL_TURNO1 + j)
            If t(2) > 0 Then
                testo = Format$(t(1), "hh:mm") & vbLf & t(2) & IIf(t(2) = 1, " libero", " liberi")
                col = PrimaPostazioneLibera(t(0))
                ws.Hyperlinks.Add Anchor:=cella, Address:="", SubAddress:="'" & GP_FOGLIO_CAL & "'!" & cal.Cells(t(0), col).Address(False, False), TextToDisplay:="libero"
                cella.Value = testo
                cella.Interior.Color = RGB(247, 251, 239)
                cella.BorderAround LineStyle:=xlDash, Weight:=xlThin, Color:=RGB(127, 160, 95)
                StileLink cella, RGB(63, 98, 18), True
            Else
                cella.Value = Format$(t(1), "hh:mm") & vbLf & "completo"
                cella.Interior.Color = RGB(236, 238, 241)
                StileLink cella, RGB(156, 163, 175), False
            End If
        End If
        j = j + 1
    Next t

    ' posti liberi
    With ws.Cells(r, COL_LIBERI)
        .Value = liberi & " su " & totale
        .HorizontalAlignment = xlCenter
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(22, 101, 52)
    End With

    ' stato email
    stato = UltimoInvioEmail(d)
    With ws.Cells(r, COL_EMAIL)
        .HorizontalAlignment = xlCenter
        .Font.Size = 9
        .Font.Bold = True
        If Left$(stato, 7) = "Inviata" Then
            .Value = "Email inviata"
            .Font.Color = RGB(20, 83, 45)
        Else
            .Value = "Email da inviare"
            .Font.Color = RGB(154, 52, 18)
        End If
    End With

    ' link alla settimana (porta alla cella stessa: il resto lo fa DopoClicSedute)
    Set cella = ws.Cells(r, COL_SETT)
    ws.Hyperlinks.Add Anchor:=cella, Address:="", SubAddress:="'" & FOGLIO_SEDUTE & "'!" & cella.Address(False, False), TextToDisplay:="Settimana  >"
    StileLink cella, BLU_SCURO, True
End Sub

' Il link mantiene l'aspetto della cella (niente blu sottolineato)
Private Sub StileLink(cella As Range, ByVal colore As Long, ByVal grassetto As Boolean)
    cella.Font.Name = "Segoe UI"
    cella.Font.Size = 9.5
    cella.Font.Bold = grassetto
    cella.Font.Underline = xlUnderlineStyleNone
    cella.Font.Color = colore
    cella.HorizontalAlignment = xlCenter
    cella.VerticalAlignment = xlCenter
    cella.WrapText = True
End Sub

Private Sub Legenda(ws As Worksheet, ByVal r As Long)
    ws.Rows(r).RowHeight = 22
    ws.Cells(r, COL_DATA).Interior.Color = RGB(247, 251, 239)
    ws.Cells(r, COL_DATA).BorderAround LineStyle:=xlDash, Weight:=xlThin, Color:=RGB(127, 160, 95)
    ws.Cells(r, COL_LIBERI).Value = "turno con posti liberi (clic: prenota)"
    ws.Cells(r, COL_TURNO1 + 3).Interior.Color = RGB(236, 238, 241)
    ws.Cells(r, COL_TURNO1 + 3).BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(209, 213, 219)
    ws.Cells(r, COL_TURNO1 + 4).Value = "turno completo"
    ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT)).Font.Size = 9
    ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT)).Font.Color = GRIGIO
End Sub

' ---------------------------------------------------------------- dettaglio (schede)
' Una scheda come nel foglio Settimana, larga quanto la tabella:
' B = ora, C / D:E / F:G / H:I = postazioni 1-4, J:K = posti liberi del turno.
' Restituisce la prima riga libera dopo la scheda.
Private Function SchedaSeduta(ws As Worksheet, ByVal r0 As Long, ByVal d As Date) As Long
    Dim cal As Worksheet, turni As Collection, t As Variant, r As Long, j As Long, posti As Long
    Dim nome As String, prenotati As Long, totale As Long, cella As Range, stato As String, rFine As Long

    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    Set turni = TurniSeduta(d)
    rFine = r0 + 3 + turni.Count

    With ws.Range(ws.Cells(r0, 2), ws.Cells(rFine, COL_SETT))
        .Interior.Color = RGB(255, 255, 255)
        .BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(221, 227, 234)
    End With
    ws.Rows(r0).RowHeight = 28
    ws.Rows(r0 + 1).RowHeight = 18
    ws.Rows(r0 + 2).RowHeight = 22
    ws.Rows(rFine).RowHeight = 10

    ' titolo e stato dell'email
    With ws.Cells(r0, 2)
        .Value = "  " & UCase$(Left$(Format$(d, "dddd"), 1)) & Mid$(Format$(d, "dddd d mmmm yyyy"), 2)
        .Font.Size = 13
        .Font.Bold = True
        .Font.Color = BLU_TESTO
    End With
    stato = UltimoInvioEmail(d)
    Set cella = ws.Range(ws.Cells(r0, COL_EMAIL), ws.Cells(r0, COL_SETT))
    cella.Merge
    With cella
        .HorizontalAlignment = xlCenter
        .Font.Size = 9
        .Font.Bold = True
        If Left$(stato, 7) = "Inviata" Then
            .Value = "Email inviata"
            .Interior.Color = RGB(220, 252, 231): .Font.Color = RGB(20, 83, 45)
        Else
            .Value = "Email da inviare"
            .Interior.Color = RGB(255, 237, 213): .Font.Color = RGB(138, 58, 15)
        End If
    End With

    ' intestazione colonne
    ws.Cells(r0 + 2, 2).Value = "  Ora"
    For j = 1 To 4
        AreaPostazione(ws, r0 + 2, j).Value = "Postazione " & j
    Next j
    ws.Range(ws.Cells(r0 + 2, COL_EMAIL), ws.Cells(r0 + 2, COL_SETT)).Merge
    ws.Cells(r0 + 2, COL_EMAIL).Value = "Posti liberi"
    With ws.Range(ws.Cells(r0 + 2, 2), ws.Cells(r0 + 2, COL_SETT))
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = GRIGIO
    End With
    ws.Range(ws.Cells(r0 + 2, 3), ws.Cells(r0 + 2, COL_SETT)).HorizontalAlignment = xlCenter

    ' turni
    r = r0 + 3
    For Each t In turni
        ws.Rows(r).RowHeight = 30
        With ws.Cells(r, 2)
            .Value = "  " & Format$(t(1), "hh:mm")
            .Font.Bold = True
            .Font.Size = 11
        End With
        posti = PostiRiga(t(0))
        For j = 1 To 4
            Set cella = AreaPostazione(ws, r, j)
            nome = TestoPulito(cal.Cells(t(0), GP_COL_P1 + j - 1).Value)
            If j > posti Then
                cella.Interior.Color = RGB(229, 231, 235)                       ' non attiva
            ElseIf Len(nome) > 0 Then
                totale = totale + 1: prenotati = prenotati + 1
                cella.Interior.Color = RGB(220, 231, 243)
                ws.Hyperlinks.Add Anchor:=cella, Address:="", SubAddress:="'" & GP_FOGLIO_CAL & "'!" & cal.Cells(t(0), GP_COL_P1 + j - 1).Address(False, False), TextToDisplay:=nome
                StileLink cella, BLU_TESTO, True
            Else
                totale = totale + 1
                cella.Interior.Color = RGB(247, 251, 239)
                cella.BorderAround LineStyle:=xlDash, Weight:=xlThin, Color:=RGB(127, 160, 95)
                ws.Hyperlinks.Add Anchor:=cella, Address:="", SubAddress:="'" & GP_FOGLIO_CAL & "'!" & cal.Cells(t(0), GP_COL_P1 + j - 1).Address(False, False), TextToDisplay:="libero"
                StileLink cella, RGB(63, 98, 18), True
            End If
        Next j
        Set cella = ws.Range(ws.Cells(r, COL_EMAIL), ws.Cells(r, COL_SETT))
        cella.Merge
        With cella
            .HorizontalAlignment = xlCenter
            .Font.Size = 9.5
            If t(2) > 0 Then
                .Value = t(2) & IIf(t(2) = 1, " libero", " liberi")
                .Font.Bold = True
                .Font.Color = RGB(22, 101, 52)
            Else
                .Value = "completo"
                .Font.Color = RGB(156, 163, 175)
            End If
        End With
        r = r + 1
    Next t

    With ws.Cells(r0 + 1, 2)
        .Value = "  " & IIf(turni.Count > 0, totale / turni.Count, 0) & " posti per turno  -  " & prenotati & " prenotati su " & totale
        .Font.Size = 9.5
        .Font.Color = GRIGIO
    End With

    ws.Rows(rFine + 1).RowHeight = 12
    SchedaSeduta = rFine + 2
End Function

' Celle di una postazione nella scheda (unite quando sono due colonne)
Private Function AreaPostazione(ws As Worksheet, ByVal r As Long, ByVal j As Long) As Range
    Dim c1 As Long, c2 As Long
    Select Case j
        Case 1: c1 = 3: c2 = 3              ' C
        Case 2: c1 = 4: c2 = 5              ' D:E
        Case 3: c1 = 6: c2 = 7              ' F:G
        Case Else: c1 = 8: c2 = 9           ' H:I
    End Select
    Set AreaPostazione = ws.Range(ws.Cells(r, c1), ws.Cells(r, c2))
    If c2 > c1 Then AreaPostazione.Merge
    AreaPostazione.HorizontalAlignment = xlCenter
End Function

Private Sub LegendaSchede(ws As Worksheet, ByVal r As Long)
    ws.Rows(r).RowHeight = 22
    ws.Cells(r, 2).Interior.Color = RGB(220, 231, 243)
    ws.Cells(r, COL_DATA).Value = "prenotato (clic: vedi nel Calendario)"
    ws.Cells(r, COL_TURNO1).Interior.Color = RGB(247, 251, 239)
    ws.Cells(r, COL_TURNO1).BorderAround LineStyle:=xlDash, Weight:=xlThin, Color:=RGB(127, 160, 95)
    ws.Cells(r, COL_TURNO1 + 1).Value = "libero (clic: prenota)"
    ws.Cells(r, COL_TURNO1 + 3).Interior.Color = RGB(229, 231, 235)
    ws.Cells(r, COL_TURNO1 + 4).Value = "non attivo"
    ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT)).Font.Size = 9
    ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_SETT)).Font.Color = GRIGIO
End Sub

Private Function UltimaRigaUsata(ws As Worksheet) As Long
    UltimaRigaUsata = ws.Cells(ws.Rows.Count, COL_DATA).End(xlUp).Row
    If UltimaRigaUsata < RIGA_INTEST + 2 Then UltimaRigaUsata = RIGA_INTEST + 2
End Function

' ---------------------------------------------------------------- clic sui link
' Chiamata da Workbook_SheetFollowHyperlink quando si clicca un link del foglio Sedute aperte.
Public Sub DopoClicSedute()
    Dim ws As Worksheet, d As Variant
    If ActiveSheet.Name = GP_FOGLIO_CAL Then
        ' clic su un turno: il link ha portato al primo posto libero del turno nel Calendario
        If Len(TestoPulito(ActiveCell.Value)) = 0 Then
            ApriPrenotazione                     ' usa la cella attiva come posto scelto
            MostraSeduteAperte                   ' torna all'elenco, aggiornato
        Else
            SistemaVistaCella                    ' il posto e' stato preso nel frattempo: resta sul Calendario
        End If
    ElseIf ActiveSheet.Name = FOGLIO_SEDUTE Then
        Set ws = ActiveSheet
        If ActiveCell.Column = COL_SETT Then
            d = ws.Cells(ActiveCell.Row, COL_DATA_NASCOSTA).Value
            If VarType(d) = vbDate Then MostraSettimana CDate(d)
        End If
    End If
End Sub

' ---------------------------------------------------------------- foglio
Private Function FoglioSedute() As Worksheet
    Dim ws As Worksheet, attivo As Worksheet, dopo As Worksheet, dx As Single, x As Single
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_SEDUTE)
    Set dopo = ThisWorkbook.Worksheets(FOGLIO_SETTIMANA)
    If dopo Is Nothing Then Set dopo = ThisWorkbook.Worksheets("Home")
    On Error GoTo 0
    If Not ws Is Nothing Then Set FoglioSedute = ws: Exit Function

    Set attivo = ActiveSheet
    If dopo Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    Else
        Set ws = ThisWorkbook.Worksheets.Add(After:=dopo)
    End If
    ws.Name = FOGLIO_SEDUTE
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10
    ws.Cells.Interior.Color = RGB(243, 245, 248)

    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 9
    ws.Columns("C").ColumnWidth = 26
    ws.Columns("D").ColumnWidth = 12
    ws.Columns("E:I").ColumnWidth = 11
    ws.Columns("J").ColumnWidth = 15
    ws.Columns("K").ColumnWidth = 13
    ws.Columns("L").ColumnWidth = 2

    ' intestazione bianca
    ws.Rows(1).RowHeight = 32
    ws.Rows(2).RowHeight = 24
    ws.Range("A1:L2").Interior.Color = RGB(255, 255, 255)
    With ws.Range("A2:L2").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(221, 227, 234)
    End With
    With ws.Range("C1")
        .Value = "Sedute aperte"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = BLU_TESTO
        .VerticalAlignment = xlBottom
    End With
    With ws.Range("C2")
        .Font.Size = 10
        .Font.Color = GRIGIO
    End With

    dx = ws.Range("K1").Left + ws.Columns("K").Width
    Bottone ws, "sedHome", ws.Range("B1").Left + 2, 14, ws.Columns("B").Width - 4, 30, "< Home", "VaiHome", False
    x = dx - 70
    Bottone ws, "sedStampa", x, 14, 70, 30, "Stampa", "StampaSeduteAperte", True
    x = x - 8 - 85
    Bottone ws, "sedSettimana", x, 14, 85, 30, "Settimana", "VaiSettimanaDaSedute", False
    x = x - 8 - 60
    Bottone ws, "sedCerca", x, 14, 60, 30, "Cerca", "CercaDaSedute", False

    attivo.Activate
    Set FoglioSedute = ws
End Function
