Attribute VB_Name = "modSettimana"
Option Explicit

' ============================================================================
' FOGLIO SETTIMANA: il calendario di una settimana in stile "app"
'   ApriSettimana        -> pulsante "Calendario" della Home: settimana della prossima seduta
'   SettimanaPrecedente / SettimanaSuccessiva / SettimanaOggi -> frecce e "Oggi"
'   StampaSettimana      -> anteprima di stampa
'   CercaDaSettimana     -> pulsante "Cerca" (poi ridisegna la settimana)
'   AggiornaSettimana    -> ridisegna la settimana mostrata (all'apertura del foglio)
'   MostraSettimana d    -> disegna la settimana che contiene la data d
' Clic su un posto "libero" = nuova prenotazione con quel posto gia' scelto;
' clic su un cognome = la prenotazione nel Calendario completo.
' (gestito da Workbook_SheetFollowHyperlink in Questa_cartella_di_lavoro)
' Richiede modGestionePrenotazioni, modEmailSeduta, modProtezione.
' ============================================================================

Public Const FOGLIO_SETTIMANA As String = "Settimana"
Private Const CELLA_LUNEDI As String = "Z1"        ' lunedi' della settimana mostrata (nascosta)
Private Const RIGA_SCHEDE As Long = 4               ' prima riga della prima fila di schede
Private Const ALTEZZA_SCHEDA As Long = 11           ' righe per scheda (titolo, sottotitolo, intestazione, 5 turni, margini)
Private Const BLU_SCURO As Long = 7949855           ' RGB(31, 78, 121)

' ---------------------------------------------------------------- navigazione
Public Sub ApriSettimana()
    Dim s As Variant, d As Date
    d = Date
    For Each s In SeduteFuture()
        d = s(0)
        Exit For
    Next s
    MostraSettimana d
End Sub

Public Sub SettimanaPrecedente()
    MostraSettimana LunediMostrato() - 7
End Sub

Public Sub SettimanaSuccessiva()
    MostraSettimana LunediMostrato() + 7
End Sub

Public Sub SettimanaOggi()
    MostraSettimana Date
End Sub

' Ridisegna la settimana mostrata con i dati attuali del Calendario
' (all'apertura del foglio: cosi' annullamenti, spostamenti e modifiche fatti altrove si vedono subito)
Public Sub AggiornaSettimana()
    MostraSettimana LunediMostrato()
End Sub

' Pulsante "Cerca": finestra Cerca / Sposta / Annulla, poi la settimana si ridisegna
' (se dalla finestra si e' andati al Calendario o all'elenco, si resta li')
Public Sub CercaDaSettimana()
    ApriRicerca
    If ActiveSheet.Name = FOGLIO_SETTIMANA Then AggiornaSettimana
End Sub

Public Sub StampaSettimana()
    Dim ws As Worksheet
    Set ws = FoglioSettimana()
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .PrintArea = "$B$1:$O$" & ws.Cells(ws.Rows.Count, 2).End(xlUp).Row + 2
    End With
    ws.PrintPreview
End Sub

Private Function LunediMostrato() As Date
    Dim ws As Worksheet
    Set ws = FoglioSettimana()
    If VarType(ws.Range(CELLA_LUNEDI).Value) = vbDate Then
        LunediMostrato = ws.Range(CELLA_LUNEDI).Value
    Else
        LunediMostrato = Date - Weekday(Date, vbMonday) + 1
    End If
End Function

' ---------------------------------------------------------------- disegno
Public Sub MostraSettimana(ByVal giorno As Date)
    Dim ws As Worksheet, lunedi As Date, sedute As Collection, d As Variant, i As Long
    Dim eventi As Boolean

    Set ws = FoglioSettimana()
    lunedi = Int(giorno) - Weekday(giorno, vbMonday) + 1
    Set sedute = SeduteTra(lunedi, lunedi + 6)

    eventi = Application.EnableEvents
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo Fine
    SbloccaFoglio ws
    If Not EsisteForma(ws, "setSedute") Then PulsantiSettimana ws

    ' pulizia dell'area delle schede
    With ws.Range("A3:O200")
        .Hyperlinks.Delete
        .Clear
        .Interior.Color = RGB(243, 245, 248)
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    ws.Range("A3:O200").RowHeight = 15

    ws.Range(CELLA_LUNEDI).Value = lunedi
    ws.Range(CELLA_LUNEDI).Font.Color = RGB(255, 255, 255)
    ws.Range("C2").Value = "Settimana " & Format$(lunedi, "d mmmm") & " - " & Format$(lunedi + 6, "d mmmm yyyy")

    If sedute.Count = 0 Then
        With ws.Range("B5")
            .Value = "Nessuna seduta in questa settimana. Usa le frecce per cambiare settimana, oppure ""Nuova seduta"" dalla Home."
            .Font.Color = RGB(91, 101, 115)
            .Font.Size = 11
        End With
    Else
        i = 0
        For Each d In sedute
            DisegnaScheda ws, CDate(d), RIGA_SCHEDE + (i \ 2) * (ALTEZZA_SCHEDA + 1), IIf(i Mod 2 = 0, 2, 9)
            i = i + 1
        Next d
        Legenda ws, RIGA_SCHEDE + ((sedute.Count + 1) \ 2) * (ALTEZZA_SCHEDA + 1)
    End If

    ws.Activate
    NascondiSelezione ws
    Err.Clear
Fine:
    If Err.Number <> 0 Then MsgBox "Errore nel disegno della settimana: " & Err.Description, vbExclamation, "Errore"
    RiproteggiFoglio ws
    Application.ScreenUpdating = True
    Application.EnableEvents = eventi
End Sub

' Una scheda: colonne c (Ora) e c+1..c+4 (postazioni), righe r0..r0+ALTEZZA_SCHEDA-1
Private Sub DisegnaScheda(ws As Worksheet, ByVal d As Date, ByVal r0 As Long, ByVal c As Long)
    Dim cal As Worksheet, turni As Collection, t As Variant, r As Long, j As Long, posti As Long
    Dim nome As String, prenotati As Long, totale As Long, cella As Range, stato As String, scheda As Range

    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    Set turni = TurniSeduta(d)

    Set scheda = ws.Range(ws.Cells(r0, c), ws.Cells(r0 + ALTEZZA_SCHEDA - 1, c + 4))
    scheda.Interior.Color = RGB(255, 255, 255)
    scheda.BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(221, 227, 234)

    ws.Rows(r0).RowHeight = 28
    ws.Rows(r0 + 1).RowHeight = 18
    ws.Rows(r0 + 2).RowHeight = 22
    ws.Rows(r0 + ALTEZZA_SCHEDA - 1).RowHeight = 10

    ' titolo e stato dell'email
    With ws.Cells(r0, c)
        .Value = "  " & UCase$(Left$(Format$(d, "dddd"), 1)) & Mid$(Format$(d, "dddd d mmmm yyyy"), 2)
        .Font.Size = 13
        .Font.Bold = True
        .Font.Color = RGB(22, 58, 92)
    End With
    stato = UltimoInvioEmail(d)
    With ws.Cells(r0, c + 4)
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

    ' quando: oggi evidenziata (bordo blu), etichetta "Domani", "Tra N giorni" o "Passata"
    GiorniAllaSeduta ws, d, r0, c, scheda
    ' intestazione colonne
    ws.Cells(r0 + 2, c).Value = "  Ora"
    For j = 1 To 4
        ws.Cells(r0 + 2, c + j).Value = "Postazione " & j
    Next j
    With ws.Range(ws.Cells(r0 + 2, c), ws.Cells(r0 + 2, c + 4))
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(91, 101, 115)
    End With
    ws.Range(ws.Cells(r0 + 2, c + 1), ws.Cells(r0 + 2, c + 4)).HorizontalAlignment = xlCenter

    ' turni
    r = r0 + 3
    For Each t In turni
        If r > r0 + 7 Then Exit For
        ws.Rows(r).RowHeight = 30
        With ws.Cells(r, c)
            .Value = "  " & Format$(t(1), "hh:mm")
            .Font.Bold = True
            .Font.Size = 11
        End With
        posti = PostiRiga(t(0))
        For j = 1 To 4
            Set cella = ws.Cells(r, c + j)
            cella.HorizontalAlignment = xlCenter
            cella.Font.Size = 9.5
            cella.Font.Bold = True
            nome = TestoPulito(cal.Cells(t(0), GP_COL_P1 + j - 1).Value)
            If j > posti Then
                cella.Interior.Color = RGB(229, 231, 235)                       ' non attiva
            ElseIf Len(nome) > 0 Then
                totale = totale + 1: prenotati = prenotati + 1
                cella.Interior.Color = RGB(220, 231, 243)
                ws.Hyperlinks.Add Anchor:=cella, Address:="", SubAddress:="'" & GP_FOGLIO_CAL & "'!" & cal.Cells(t(0), GP_COL_P1 + j - 1).Address(False, False), TextToDisplay:=nome
                StileCella cella, RGB(22, 58, 92)
            Else
                totale = totale + 1
                cella.Interior.Color = RGB(247, 251, 239)
                cella.BorderAround LineStyle:=xlDash, Weight:=xlThin, Color:=RGB(127, 160, 95)
                ws.Hyperlinks.Add Anchor:=cella, Address:="", SubAddress:="'" & GP_FOGLIO_CAL & "'!" & cal.Cells(t(0), GP_COL_P1 + j - 1).Address(False, False), TextToDisplay:="libero"
                StileCella cella, RGB(63, 98, 18)
            End If
        Next j
        r = r + 1
    Next t

    With ws.Cells(r0 + 1, c)
        .Value = "  " & IIf(totale > 0, totale / turni.Count, 0) & " posti per turno  -  " & prenotati & " prenotati su " & totale
        .Font.Size = 9.5
        .Font.Color = RGB(91, 101, 115)
    End With
End Sub

' Etichetta sotto lo stato dell'email: quanto manca alla seduta. La seduta di oggi ha anche il bordo blu.
Private Sub GiorniAllaSeduta(ws As Worksheet, ByVal d As Date, ByVal r0 As Long, ByVal c As Long, scheda As Range)
    Dim mancano As Long
    mancano = Int(d) - Date
    With ws.Cells(r0 + 1, c + 4)
        .HorizontalAlignment = xlCenter
        .Font.Size = 9
        .Font.Bold = True
        Select Case mancano
            Case 0
                .Value = "OGGI"
                .Interior.Color = BLU_SCURO: .Font.Color = RGB(255, 255, 255)
                scheda.BorderAround LineStyle:=xlContinuous, Weight:=xlThick, Color:=BLU_SCURO
                ws.Range(ws.Cells(r0, c), ws.Cells(r0, c + 3)).Interior.Color = RGB(232, 240, 250)
            Case 1
                .Value = "Domani"
                .Interior.Color = RGB(219, 234, 254): .Font.Color = RGB(22, 58, 92)
            Case Is > 1
                .Value = "Tra " & mancano & " giorni"
                .Font.Color = RGB(91, 101, 115)
            Case Else
                .Value = "Passata"
                .Interior.Color = RGB(243, 244, 246): .Font.Color = RGB(107, 114, 128)
                ws.Cells(r0, c).Font.Color = RGB(107, 114, 128)
        End Select
    End With
End Sub

' Il link mantiene l'aspetto della cella (niente blu sottolineato)
Private Sub StileCella(cella As Range, ByVal colore As Long)
    cella.Font.Name = "Segoe UI"
    cella.Font.Size = 9.5
    cella.Font.Bold = True
    cella.Font.Underline = xlUnderlineStyleNone
    cella.Font.Color = colore
    cella.HorizontalAlignment = xlCenter
    cella.VerticalAlignment = xlCenter
End Sub

Private Sub Legenda(ws As Worksheet, ByVal r As Long)
    ws.Rows(r).RowHeight = 22
    ws.Cells(r, 2).Interior.Color = RGB(220, 231, 243)
    ws.Cells(r, 3).Value = "prenotato (clic: vedi nel Calendario)"
    ws.Cells(r, 5).Interior.Color = RGB(247, 251, 239)
    ws.Cells(r, 5).BorderAround LineStyle:=xlDash, Weight:=xlThin, Color:=RGB(127, 160, 95)
    ws.Cells(r, 6).Value = "libero (clic: prenota)"
    ws.Cells(r, 9).Interior.Color = RGB(229, 231, 235)
    ws.Cells(r, 10).Value = "non attivo"
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 14)).Font.Size = 9
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 14)).Font.Color = RGB(91, 101, 115)
End Sub

' Date delle sedute (in ordine) tra d1 e d2 compresi, lette dal Calendario
Private Function SeduteTra(ByVal d1 As Date, ByVal d2 As Date) As Collection
    Dim cal As Worksheet, ult As Long, r As Long, d As Date, viste As Object, col As New Collection
    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    Set viste = CreateObject("Scripting.Dictionary")
    ult = cal.Cells(cal.Rows.Count, GP_COL_ORA).End(xlUp).Row
    For r = 7 To ult
        If RigaTurno(r) Then
            d = Int(CDbl(cal.Cells(r, GP_COL_DATA).Value))
            If d >= d1 And d <= d2 And Not viste.Exists(CLng(d)) Then
                viste.Add CLng(d), True
                col.Add d
            End If
        End If
    Next r
    Set SeduteTra = col
End Function

' ---------------------------------------------------------------- foglio
' Restituisce il foglio Settimana, creandolo (con intestazione e pulsanti) se manca
Private Function FoglioSettimana() As Worksheet
    Dim ws As Worksheet, attivo As Worksheet, prima As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_SETTIMANA)
    Set prima = ThisWorkbook.Worksheets("Home")
    On Error GoTo 0
    If Not ws Is Nothing Then Set FoglioSettimana = ws: Exit Function

    Set attivo = ActiveSheet
    If prima Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    Else
        Set ws = ThisWorkbook.Worksheets.Add(After:=prima)
    End If
    ws.Name = FOGLIO_SETTIMANA
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10
    ws.Cells.Interior.Color = RGB(243, 245, 248)

    ' colonne: A margine, B-F scheda 1, G spazio, H... scheda 2 (I-M), N spazio
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 9
    ws.Columns("C:F").ColumnWidth = 15
    ws.Columns("G").ColumnWidth = 2
    ws.Columns("H").ColumnWidth = 0.5
    ws.Columns("I").ColumnWidth = 9
    ws.Columns("J:M").ColumnWidth = 15
    ws.Columns("N").ColumnWidth = 2
    ' la seconda scheda usa le colonne I-M: si sposta di una colonna rispetto alla prima (H e' un separatore sottile)

    ' intestazione bianca
    ws.Rows(1).RowHeight = 32
    ws.Rows(2).RowHeight = 24
    ws.Rows(3).RowHeight = 10
    ws.Range("A1:N2").Interior.Color = RGB(255, 255, 255)
    With ws.Range("A2:N2").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(221, 227, 234)
    End With
    With ws.Range("C1")
        .Value = "Calendario"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = RGB(22, 58, 92)
    End With
    ws.Range("C1").VerticalAlignment = xlBottom
    With ws.Range("C2")
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(31, 41, 55)
    End With

    PulsantiSettimana ws

    attivo.Activate
    Set FoglioSettimana = ws
End Function

' Pulsanti in alto (ricreati se mancano, per esempio dopo un aggiornamento delle macro)
Private Sub PulsantiSettimana(ws As Worksheet)
    Dim i As Long, dx As Single, x As Single
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 3) = "set" Then ws.Shapes(i).Delete
    Next i
    dx = ws.Range("M1").Left + ws.Columns("M").Width          ' bordo destro delle schede
    Bottone ws, "setHome", ws.Range("B1").Left + 2, 14, ws.Columns("B").Width - 4, 30, "< Home", "VaiHome", False
    x = dx - 70
    Bottone ws, "setStampa", x, 14, 70, 30, "Stampa", "StampaSettimana", True
    x = x - 8 - 85
    Bottone ws, "setCal", x, 14, 85, 30, "Calendario", "VaiAlCalendario", False
    x = x - 8 - 100
    Bottone ws, "setSedute", x, 14, 100, 30, "Sedute aperte", "ApriSeduteAperte", False
    x = x - 8 - 60
    Bottone ws, "setCerca", x, 14, 60, 30, "Cerca", "CercaDaSettimana", False
    x = x - 12 - 50
    Bottone ws, "setOggi", x, 14, 50, 30, "Oggi", "SettimanaOggi", False
    x = x - 8 - 30
    Bottone ws, "setSucc", x, 14, 30, 30, ">", "SettimanaSuccessiva", False
    x = x - 6 - 30
    Bottone ws, "setPrec", x, 14, 30, 30, "<", "SettimanaPrecedente", False
End Sub

Private Function EsisteForma(ws As Worksheet, ByVal nome As String) As Boolean
    Dim s As Shape
    On Error Resume Next
    Set s = ws.Shapes(nome)
    EsisteForma = Not s Is Nothing
End Function

Public Sub Bottone(ws As Worksheet, ByVal nome As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                    ByVal testo As String, ByVal macro As String, ByVal primario As Boolean)
    Dim s As Shape
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, l, t, w, h)
    s.Name = nome
    s.Shadow.Visible = msoFalse
    s.Placement = xlFreeFloating
    On Error Resume Next
    s.Adjustments.Item(1) = 0.15
    On Error GoTo 0
    With s.TextFrame2
        .MarginLeft = 2: .MarginRight = 2
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = testo
        .TextRange.Font.Name = "Segoe UI"
        .TextRange.Font.Size = 10
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    If primario Then
        s.Fill.ForeColor.RGB = BLU_SCURO
        s.Line.Visible = msoFalse
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        s.TextFrame2.TextRange.Font.Bold = msoTrue
    Else
        s.Fill.ForeColor.RGB = RGB(255, 255, 255)
        s.Line.ForeColor.RGB = RGB(201, 211, 223)
        s.Line.Weight = 1
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(31, 41, 55)
    End If
    s.OnAction = macro
End Sub

Public Sub VaiHome()
    On Error Resume Next
    ThisWorkbook.Worksheets("Home").Activate
End Sub

' Dopo il clic su una cella della Settimana (il link porta alla cella del Calendario):
' posto libero -> nuova prenotazione con quel posto; cognome -> resta sul Calendario.
' Chiamata da Workbook_SheetFollowHyperlink.
Public Sub DopoClicSettimana()
    Dim cella As Range, lunedi As Date
    If ActiveSheet.Name <> GP_FOGLIO_CAL Then Exit Sub
    Set cella = ActiveCell
    lunedi = LunediMostrato()
    If Len(TestoPulito(cella.Value)) = 0 Then
        ApriPrenotazione                         ' usa la cella attiva del Calendario come posto scelto
        MostraSettimana lunedi                   ' torna alla settimana, aggiornata
    Else
        SistemaVistaCella                        ' mostra la prenotazione nel Calendario completo
    End If
End Sub
