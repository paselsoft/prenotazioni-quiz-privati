Attribute VB_Name = "modHome"
Option Explicit

' ============================================================================
' FOGLIO HOME (stile "app": barra laterale, riquadri, tabella a scheda)
'   CreaFoglioHome  -> (ri)costruisce il foglio Home: va lanciata una volta
'                      dopo ogni nuova versione di questo modulo
'   AggiornaHome    -> ricalcola riquadri, prossime sedute e avvisi
'                      (all'apertura, quando si torna su Home, pulsante Home)
'   VaiAlCalendario / VaiIstruzioni / VaiImpostazioni -> navigazione
' Richiede modGestionePrenotazioni, modEmailSeduta, modVerifica,
' modProtezione, modVersione.
' ============================================================================

Public Const FOGLIO_HOME As String = "Home"

' griglia del foglio
Private Const RIGA_TITOLO As Long = 1
Private Const RIGA_SOTTOTITOLO As Long = 2
Private Const RIGA_RIQUADRI As Long = 4
Private Const RIGA_TAB_TITOLO As Long = 6
Private Const RIGA_TAB_INTEST As Long = 7
Private Const RIGA_TAB_PRIMA As Long = 8
Private Const MAX_SEDUTE As Long = 15
Private Const COL_PRIMA As Long = 3        ' C: inizio contenuti
Private Const COL_TAB_ULTIMA As Long = 8   ' H: fine tabella
Private Const COL_PANNELLO As Long = 10    ' J: pannello laterale

' colori
Private Const BLU_SCURO As Long = 7949855  ' RGB(31, 78, 121)
Private Const SFONDO As Long = 16315891    ' RGB(243, 245, 248)

' ---------------------------------------------------------------- costruzione
Public Sub CreaFoglioHome()
    Dim ws As Worksheet, s As Shape, i As Long, nuovo As Boolean, x As Single, w As Single, t As Single

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_HOME)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = FOGLIO_HOME
        nuovo = True
    End If
    Application.ScreenUpdating = False
    ws.Activate
    SbloccaFoglio ws

    ' tabula rasa: forme, celle, collegamenti, formati condizionali
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    ws.Cells.Hyperlinks.Delete
    ws.Cells.FormatConditions.Delete
    ws.Cells.Clear
    ws.Cells.UnMerge

    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 100
    With ws.Cells
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .Font.Color = RGB(31, 41, 55)
        .VerticalAlignment = xlCenter
    End With

    ' colonne: A barra laterale, B margine, C-H tabella, I spazio, J pannello, K margine
    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 2.5
    ws.Columns("C").ColumnWidth = 17
    ws.Columns("D").ColumnWidth = 8
    ws.Columns("E").ColumnWidth = 9
    ws.Columns("F").ColumnWidth = 24
    ws.Columns("G").ColumnWidth = 31
    ws.Columns("H").ColumnWidth = 8
    ws.Columns("I").ColumnWidth = 2.5
    ws.Columns("J").ColumnWidth = 46
    ws.Columns("K").ColumnWidth = 2.5

    ' righe
    ws.Rows(RIGA_TITOLO).RowHeight = 36
    ws.Rows(RIGA_SOTTOTITOLO).RowHeight = 20
    ws.Rows(3).RowHeight = 14
    ws.Rows(RIGA_RIQUADRI).RowHeight = 80
    ws.Rows(5).RowHeight = 16
    ws.Rows(RIGA_TAB_TITOLO).RowHeight = 32
    ws.Rows(RIGA_TAB_INTEST).RowHeight = 22
    ws.Range(ws.Rows(RIGA_TAB_PRIMA), ws.Rows(RIGA_TAB_PRIMA + MAX_SEDUTE - 1)).RowHeight = 24
    ws.Rows(RIGA_TAB_PRIMA + MAX_SEDUTE).RowHeight = 12

    ' sfondi: barra blu, intestazione bianca, corpo grigio chiaro
    ws.Range("A1:A80").Interior.Color = BLU_SCURO
    ws.Range("B1:K2").Interior.Color = RGB(255, 255, 255)
    ws.Range("B3:K80").Interior.Color = SFONDO
    With ws.Range("B2:K2").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(221, 227, 234)
    End With

    ' intestazione
    With ws.Cells(RIGA_TITOLO, COL_PRIMA)
        .Value = "Prenotazione quiz privatisti"
        .Font.Size = 17
        .Font.Bold = True
        .Font.Color = RGB(22, 58, 92)
        .VerticalAlignment = xlBottom
    End With
    ws.Cells(RIGA_SOTTOTITOLO, COL_PRIMA).Font.Color = RGB(91, 101, 115)
    ws.Cells(RIGA_SOTTOTITOLO, COL_PRIMA).VerticalAlignment = xlTop

    ' scheda della tabella
    CostruisciScheda ws

    ' barra laterale
    x = 5: w = ws.Columns("A").Width - 10: t = 10
    Forma ws, "navHome", x, t, w, 46, "Home", "AggiornaHome", "navAttivo"
    Forma ws, "navPrenota", x, t + 54, w, 46, "Prenota", "ApriPrenotazione", "nav"
    Forma ws, "navCerca", x, t + 108, w, 46, "Cerca", "ApriRicerca", "nav"
    Forma ws, "navCalendario", x, t + 162, w, 46, "Calendario", "ApriSettimana", "nav"
    Forma ws, "navAperte", x, t + 216, w, 46, "Sedute aperte", "ApriSeduteAperte", "nav"
    Forma ws, "navScadenze", x, t + 270, w, 46, "Scadenze", "ApriScadenze", "nav"
    Forma ws, "navEmail", x, t + 324, w, 46, "Email", "ApriEmailSeduta", "nav"
    Forma ws, "navSedute", x, t + 378, w, 46, "Nuove sedute", "ScegliNuoveSedute", "nav"
    Forma ws, "navVerifica", x, t + 432, w, 46, "Verifica", "VerificaDati", "nav"
    Forma ws, "navIstruzioni", x, t + 486, w, 46, "Istruzioni", "VaiIstruzioni", "nav"
    Forma ws, "navImpostazioni", x, t + 540, w, 46, "Impostazioni", "VaiImpostazioni", "nav"

    ' pulsante principale in alto a destra
    w = 190
    Forma ws, "btnNuovaPrenotazione", ws.Columns(COL_PANNELLO).Left + ws.Columns(COL_PANNELLO).Width - w, 10, w, 34, "+  Nuova prenotazione", "ApriPrenotazione", "primario"

    ' quattro riquadri
    CostruisciRiquadri ws

    ' pannello laterale: avvisi e azioni rapide
    x = ws.Columns(COL_PANNELLO).Left: w = ws.Columns(COL_PANNELLO).Width
    t = ws.Rows(RIGA_TAB_TITOLO).Top
    Forma ws, "pannelloAvvisi", x, t, w, 190, "Avvisi", "", "scheda"
    t = t + 202
    Forma ws, "pannelloAzioni", x, t, w, 202, "Azioni rapide", "", "scheda"
    Forma ws, "azCerca", x + 14, t + 40, (w - 38) / 2, 40, "Cerca prenotazione", "ApriRicerca", "secondario"
    Forma ws, "azEmail", x + 24 + (w - 38) / 2, t + 40, (w - 38) / 2, 40, "Email seduta", "ApriEmailSeduta", "secondario"
    Forma ws, "azSeduta", x + 14, t + 92, (w - 38) / 2, 40, "Nuove sedute", "ScegliNuoveSedute", "secondario"
    Forma ws, "azImpostazioni", x + 24 + (w - 38) / 2, t + 92, (w - 38) / 2, 40, "Impostazioni", "VaiImpostazioni", "secondario"
    Forma ws, "azScadenze", x + 14, t + 144, w - 28, 40, "Pratiche in scadenza", "ApriScadenze", "secondario"
    t = t + 214
    Forma ws, "notaHome", x, t, w, 70, "Clic su ""Apri"" per vedere la seduta nel Calendario. La Home si aggiorna da sola quando ci torni.", "", "nota"

    AggiornaHome
    NascondiSelezione ws
    Application.ScreenUpdating = True
    ThisWorkbook.Save
    MsgBox "Foglio ""Home"" " & IIf(nuovo, "creato", "ricostruito") & " con il nuovo aspetto.", vbInformation, "Home"
End Sub

Private Sub CostruisciScheda(ws As Worksheet)
    Dim r1 As Long, r2 As Long, scheda As Range
    r1 = RIGA_TAB_TITOLO: r2 = RIGA_TAB_PRIMA + MAX_SEDUTE
    Set scheda = ws.Range(ws.Cells(r1, COL_PRIMA), ws.Cells(r2, COL_TAB_ULTIMA))
    scheda.Interior.Color = RGB(255, 255, 255)
    scheda.BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(221, 227, 234)

    With ws.Cells(r1, COL_PRIMA)
        .Value = "  Prossime sedute"
        .Font.Size = 12
        .Font.Bold = True
        .Font.Color = RGB(22, 58, 92)
    End With
    ws.Range(ws.Cells(RIGA_TAB_INTEST, COL_PRIMA), ws.Cells(RIGA_TAB_INTEST, COL_TAB_ULTIMA)).Value = _
        Array("  Seduta", "Posti", "Liberi", "Riempimento", "Email ai candidati", "")
    With ws.Range(ws.Cells(RIGA_TAB_INTEST, COL_PRIMA), ws.Cells(RIGA_TAB_INTEST, COL_TAB_ULTIMA))
        .Interior.Color = RGB(247, 249, 251)
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = RGB(91, 101, 115)
    End With
    ws.Range(ws.Cells(RIGA_TAB_INTEST, COL_PRIMA + 1), ws.Cells(RIGA_TAB_INTEST, COL_PRIMA + 3)).HorizontalAlignment = xlCenter
End Sub

Private Sub CostruisciRiquadri(ws As Worksheet)
    Dim sx As Single, dx As Single, w As Single, t As Single, h As Single, i As Long
    sx = ws.Columns(COL_PRIMA).Left
    dx = ws.Columns(COL_PANNELLO).Left + ws.Columns(COL_PANNELLO).Width
    w = (dx - sx - 3 * 14) / 4
    t = ws.Rows(RIGA_RIQUADRI).Top
    h = ws.Rows(RIGA_RIQUADRI).Height
    For i = 1 To 4
        Forma ws, "kpi" & i, sx + (i - 1) * (w + 14), t, w, h, "-", "", "scheda"
    Next i
End Sub

' Crea una forma con lo stile indicato
Private Sub Forma(ws As Worksheet, ByVal nome As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                  ByVal testo As String, ByVal macro As String, ByVal stile As String)
    Dim s As Shape
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, l, t, w, h)
    s.Name = nome
    s.Shadow.Visible = msoFalse
    s.Placement = xlFreeFloating
    With s.TextFrame2
        .WordWrap = msoTrue
        .MarginLeft = 4: .MarginRight = 4: .MarginTop = 4: .MarginBottom = 4
        .TextRange.Text = testo
        .TextRange.Font.Name = "Segoe UI"
        .TextRange.Font.Size = 10
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    On Error Resume Next
    s.Adjustments.Item(1) = 0.12
    On Error GoTo 0
    Select Case stile
        Case "nav"
            s.Fill.ForeColor.RGB = BLU_SCURO
            s.Line.Visible = msoFalse
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(220, 231, 243)
        Case "navAttivo"
            s.Fill.ForeColor.RGB = RGB(255, 255, 255)
            s.Line.Visible = msoFalse
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = BLU_SCURO
            s.TextFrame2.TextRange.Font.Bold = msoTrue
        Case "primario"
            s.Fill.ForeColor.RGB = BLU_SCURO
            s.Line.Visible = msoFalse
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            s.TextFrame2.TextRange.Font.Bold = msoTrue
            s.TextFrame2.TextRange.Font.Size = 11
        Case "secondario"
            s.Fill.ForeColor.RGB = RGB(255, 255, 255)
            s.Line.ForeColor.RGB = RGB(201, 211, 223)
            s.Line.Weight = 1
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(31, 41, 55)
        Case "scheda"
            s.Fill.ForeColor.RGB = RGB(255, 255, 255)
            s.Line.ForeColor.RGB = RGB(221, 227, 234)
            s.Line.Weight = 0.75
            s.TextFrame2.MarginLeft = 16: s.TextFrame2.MarginTop = 10
            s.TextFrame2.VerticalAnchor = msoAnchorTop
            s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(22, 58, 92)
            s.TextFrame2.TextRange.Font.Bold = msoTrue
            s.TextFrame2.TextRange.Font.Size = 12
            s.Adjustments.Item(1) = 0.05
        Case "nota"
            s.Fill.Visible = msoFalse
            s.Line.Visible = msoFalse
            s.TextFrame2.MarginLeft = 2
            s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(91, 101, 115)
            s.TextFrame2.TextRange.Font.Size = 9
    End Select
    If Len(macro) > 0 Then s.OnAction = macro
End Sub

' ---------------------------------------------------------------- aggiornamento
' Seleziona una cella lontana e torna in alto a sinistra: il bordo verde della cella
' selezionata non si vede sopra le schede e i pulsanti. Usata anche da Settimana e Sedute aperte.
Public Sub NascondiSelezione(ws As Worksheet)
    On Error Resume Next
    If Not ActiveSheet Is ws Then ws.Activate
    ws.Range("BH1000").Select
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
End Sub

Public Sub AggiornaHome()
    Dim ws As Worksheet, s As Variant, t As Variant, r As Long, n As Long, d As Date, eventi As Boolean
    Dim posti As Long, liberi As Long, totLiberi As Long, ultima As Date, prima As Date, liberiPrima As Long
    Dim stato As String, avvisi As String, primoTurno As Long, dati As Range, db As Object, incongr As Long
    Dim urgenti As String, mancano As Long, nav As Shape

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_HOME)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    eventi = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    SbloccaFoglio ws
    On Error GoTo Fine

    ' righe della tabella: si ripuliscono e si riscrivono
    Set dati = ws.Range(ws.Cells(RIGA_TAB_PRIMA, COL_PRIMA), ws.Cells(RIGA_TAB_PRIMA + MAX_SEDUTE - 1, COL_TAB_ULTIMA))
    dati.Hyperlinks.Delete
    dati.FormatConditions.Delete
    dati.ClearContents
    dati.Interior.Color = RGB(255, 255, 255)
    dati.Font.Bold = False
    dati.Font.Color = RGB(31, 41, 55)
    dati.Font.Size = 10
    dati.Borders(xlInsideHorizontal).LineStyle = xlNone

    r = RIGA_TAB_PRIMA
    For Each s In SeduteFuture()
        d = s(0): liberi = s(1)
        posti = 0: primoTurno = 0
        For Each t In TurniSeduta(d)
            posti = posti + PostiRiga(t(0))
            If primoTurno = 0 Then primoTurno = t(0)
        Next t
        totLiberi = totLiberi + liberi
        ultima = d
        If prima = 0 Then prima = d: liberiPrima = liberi
        If n < MAX_SEDUTE Then
            ws.Cells(r, COL_PRIMA).Value = "  " & Format$(d, "ddd dd/mm/yyyy")
            ws.Cells(r, COL_PRIMA).Font.Bold = True
            ws.Cells(r, COL_PRIMA + 1).Value = posti
            ws.Cells(r, COL_PRIMA + 1).HorizontalAlignment = xlCenter
            With ws.Cells(r, COL_PRIMA + 2)
                .Value = liberi
                .HorizontalAlignment = xlCenter
                .Font.Bold = True
                If liberi = 0 Then
                    .Interior.Color = RGB(253, 226, 226): .Font.Color = RGB(143, 29, 29)
                ElseIf liberi <= 3 Then
                    .Interior.Color = RGB(255, 237, 213): .Font.Color = RGB(138, 58, 15)
                Else
                    .Interior.Color = RGB(220, 252, 231): .Font.Color = RGB(20, 83, 45)
                End If
            End With
            With ws.Cells(r, COL_PRIMA + 3)
                If posti > 0 Then .Value = (posti - liberi) / posti Else .Value = 0
                .NumberFormat = "0%"
                .HorizontalAlignment = xlRight
                .Font.Color = RGB(31, 41, 55)
                .Font.Size = 9
            End With
            stato = UltimoInvioEmail(d)
            With ws.Cells(r, COL_PRIMA + 4)
                .Font.Size = 9
                If Left$(stato, 7) = "Inviata" Then
                    If InStr(stato, " alle ") > 0 Then stato = Left$(stato, InStr(stato, " alle ") - 1)
                    .Value = stato
                    .Font.Color = RGB(20, 83, 45)
                Else
                    .Value = "Da inviare"
                    .Font.Color = RGB(91, 101, 115)
                    mancano = d - Date
                    If posti - liberi > 0 And mancano <= GiorniPromemoriaEmail() Then
                        ' promemoria: seduta vicina ed email non ancora partita (in rosso, in cima agli avvisi)
                        .Font.Color = RGB(185, 28, 28)
                        .Font.Bold = True
                        urgenti = urgenti & "!" & IIf(mancano <= 0, "Oggi", IIf(mancano = 1, "Domani", "Tra " & mancano & " giorni")) & _
                                  " c'e' la seduta di " & Format$(d, "dddd dd/mm") & " e l'email ai candidati non e' ancora partita: premi ""Email""." & vbLf
                    ElseIf mancano <= 7 And posti - liberi > 0 Then
                        .Font.Color = RGB(138, 58, 15)
                        .Font.Bold = True
                        avvisi = avvisi & "Email da inviare ai candidati della seduta di " & Format$(d, "dddd dd/mm/yyyy") & "." & vbLf
                    End If
                End If
            End With
            If primoTurno > 0 Then
                ws.Hyperlinks.Add Anchor:=ws.Cells(r, COL_TAB_ULTIMA), Address:="", _
                    SubAddress:="'" & GP_FOGLIO_CAL & "'!B" & primoTurno, TextToDisplay:="Apri"
                With ws.Cells(r, COL_TAB_ULTIMA)
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                    .Font.Name = "Segoe UI"
                    .Font.Size = 10
                End With
            End If
            With ws.Range(ws.Cells(r, COL_PRIMA), ws.Cells(r, COL_TAB_ULTIMA)).Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Color = RGB(238, 241, 245)
            End With
            n = n + 1
            r = r + 1
        End If
    Next s

    If n > 0 Then
        On Error Resume Next
        Set db = ws.Range(ws.Cells(RIGA_TAB_PRIMA, COL_PRIMA + 3), ws.Cells(RIGA_TAB_PRIMA + n - 1, COL_PRIMA + 3)).FormatConditions.AddDatabar
        db.MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0
        db.MaxPoint.Modify newtype:=xlConditionValueNumber, newvalue:=1
        db.BarColor.Color = RGB(176, 206, 234)            ' azzurro chiaro: la percentuale resta leggibile
        db.BarFillType = xlDataBarFillSolid
        On Error GoTo Fine
    Else
        ws.Cells(RIGA_TAB_PRIMA, COL_PRIMA).Value = "  Nessuna seduta futura nel Calendario: aprila con ""Nuova seduta""."
    End If

    ' avvisi
    If prima = 0 Then
        avvisi = "Non ci sono sedute future: aprile con ""Nuove sedute""." & vbLf & avvisi
    ElseIf ultima < Date + 21 Then
        avvisi = "Il Calendario arriva solo fino al " & Format$(ultima, "dd/mm/yyyy") & ": apri le prossime sedute." & vbLf & avvisi
    End If
    If prima > 0 And totLiberi < SogliaPostiLiberi() Then
        ' posti in esaurimento (soglia nelle Impostazioni): in rosso, subito dopo i promemoria email
        urgenti = urgenti & "!" & IIf(totLiberi = 0, "Nessun posto libero", IIf(totLiberi = 1, "Resta 1 solo posto libero", "Restano solo " & totLiberi & " posti liberi")) & _
                  " in tutte le sedute aperte: apri nuove sedute con ""Nuove sedute""." & vbLf
    End If
    avvisi = avvisi & AvvisoPulizia()
    incongr = NumeroIncongruenze()
    If incongr > 0 Then avvisi = avvisi & incongr & IIf(incongr = 1, " incongruenza", " incongruenze") & " tra Calendario ed elenco: premi ""Verifica""." & vbLf
    n = NumeroScadenze()
    If n > 0 Then avvisi = avvisi & n & IIf(n = 1, " candidato ha", " candidati hanno") & " la pratica in scadenza e nessuna prova prenotata: ""Pratiche in scadenza""." & vbLf
    ' posti liberi a ridosso della seduta (in testa agli avvisi normali)
    stato = PostiVicini(n)
    If Len(stato) > 0 Then
        If n > 0 Then
            stato = "Posti ancora liberi a breve: " & stato & ". " & n & IIf(n = 1, " candidato", " candidati") & " in scadenza " & IIf(n = 1, "puo'", "possono") & " prenderli: ""Pratiche in scadenza"" (in verde)."
        Else
            stato = "Posti ancora liberi a breve: " & stato & ". Nessun candidato in scadenza puo' prenderli."
        End If
        avvisi = stato & vbLf & avvisi
    End If
    avvisi = urgenti & avvisi                                   ' i promemoria email per primi
    If ThisWorkbook.ReadOnly Then
        stato = ChiHaIlFile()
        avvisi = "!SOLA LETTURA: il file e' aperto da " & IIf(Len(stato) > 0, stato, "un collega") & ". Puoi consultare, non modificare." & vbLf & avvisi
    End If

    ' riquadri
    If prima > 0 Then
        TestoRiquadro ws, "kpi1", "Prossima seduta", Format$(prima, "ddd dd/mm"), liberiPrima & IIf(liberiPrima = 1, " posto libero", " posti liberi")
    Else
        TestoRiquadro ws, "kpi1", "Prossima seduta", "-", "nessuna seduta aperta"
    End If
    TestoRiquadro ws, "kpi2", "Prenotazioni future", CStr(PrenotazioniFuture()), "nelle sedute aperte"
    TestoRiquadro ws, "kpi3", "Posti liberi", CStr(totLiberi), IIf(ultima > 0, "fino al " & Format$(ultima, "dd/mm/yyyy"), "-")
    TestoRiquadro ws, "kpi4", "Verifica dati", CStr(incongr), IIf(incongr = 0, "nessuna incongruenza", IIf(incongr = 1, "incongruenza da controllare", "incongruenze da controllare"))
    ScriviAvvisi ws, avvisi
    ' voce "Impostazioni" nella barra laterale (aggiunta anche a una Home costruita prima)
    On Error Resume Next
    Set nav = Nothing
    Set nav = ws.Shapes("navImpostazioni")
    On Error GoTo Fine
    If nav Is Nothing Then Forma ws, "navImpostazioni", 5, 10 + 540, ws.Columns("A").Width - 10, 46, "Impostazioni", "VaiImpostazioni", "nav"
    ' riquadri cliccabili: aprono il dettaglio
    AzioneRiquadro ws, "kpi1", "ApriSettimana"          ' prossima seduta -> la sua settimana
    AzioneRiquadro ws, "kpi2", "ApriRicerca"            ' prenotazioni future -> Cerca (tutte le future)
    AzioneRiquadro ws, "kpi3", "ApriSeduteAperte"       ' posti liberi -> Sedute aperte
    AzioneRiquadro ws, "kpi4", "VerificaDati"           ' incongruenze -> Verifica
    On Error Resume Next
    ws.Shapes("notaHome").Height = 70
    ws.Shapes("notaHome").TextFrame2.TextRange.Text = "Clic sui riquadri in alto per il dettaglio, su ""Apri"" per la seduta nel Calendario. La Home si aggiorna da sola." & vbLf & _
        "Tasti: Ctrl+Maiusc+N nuova prenotazione, Ctrl+Maiusc+F Cerca, Ctrl+Maiusc+H Home."
    On Error GoTo Fine

    ws.Cells(RIGA_SOTTOTITOLO, COL_PRIMA).Value = "Aggiornato il " & Format$(Now, "dd/mm/yyyy") & " alle " & Format$(Now, "hh:mm") & _
                                                  "   -   Versione macro " & VERSIONE_MACRO
    If ActiveSheet Is ws Then NascondiSelezione ws
Fine:
    RiproteggiFoglio ws
    Application.EnableEvents = eventi
    Application.ScreenUpdating = True
End Sub

' Assegna la macro al clic su un riquadro
Private Sub AzioneRiquadro(ws As Worksheet, ByVal nome As String, ByVal macro As String)
    On Error Resume Next
    ws.Shapes(nome).OnAction = macro
End Sub

' Riquadro: etichetta piccola grigia, valore grande, nota piccola
Private Sub TestoRiquadro(ws As Worksheet, ByVal nome As String, ByVal etichetta As String, ByVal valore As String, ByVal nota As String)
    Dim s As Shape
    On Error Resume Next
    Set s = ws.Shapes(nome)
    On Error GoTo 0
    If s Is Nothing Then Exit Sub
    With s.TextFrame2.TextRange
        .Text = etichetta & vbCr & valore & vbCr & nota
        .Font.Bold = msoFalse
        With .Paragraphs(1).Font
            .Size = 10: .Fill.ForeColor.RGB = RGB(91, 101, 115)
        End With
        With .Paragraphs(2).Font
            .Size = 20: .Bold = msoTrue: .Fill.ForeColor.RGB = RGB(22, 58, 92)
        End With
        With .Paragraphs(3).Font
            .Size = 9.5: .Fill.ForeColor.RGB = RGB(91, 101, 115)
        End With
    End With
    If nome = "kpi4" And valore <> "0" Then s.TextFrame2.TextRange.Paragraphs(2).Font.Fill.ForeColor.RGB = RGB(138, 58, 15)
End Sub

' Pannello avvisi: titolo + una riga per avviso (o "Nessun avviso")
Private Sub ScriviAvvisi(ws As Worksheet, ByVal avvisi As String)
    Dim s As Shape, righe() As String, i As Long, testo As String, n As Long
    On Error Resume Next
    Set s = ws.Shapes("pannelloAvvisi")
    On Error GoTo 0
    If s Is Nothing Then Exit Sub
    Dim urgenti As New Collection, p As Variant
    testo = "Avvisi"
    righe = Split(avvisi, vbLf)
    For i = LBound(righe) To UBound(righe)
        If Len(Trim$(righe(i))) > 0 Then
            n = n + 1
            If Left$(righe(i), 1) = "!" Then
                urgenti.Add n + 1                                 ' paragrafo da evidenziare (il primo e' il titolo)
                righe(i) = Mid$(righe(i), 2)
            End If
            testo = testo & vbCr & ChrW(9888) & "  " & righe(i)
        End If
    Next i
    If n = 0 Then testo = testo & vbCr & ChrW(10003) & "  Nessun avviso."
    With s.TextFrame2.TextRange
        .Text = testo
        .Font.Bold = msoFalse
        .Font.Size = 10
        .Font.Fill.ForeColor.RGB = IIf(n = 0, RGB(20, 83, 45), RGB(124, 45, 18))
        .ParagraphFormat.SpaceAfter = 6
        With .Paragraphs(1).Font
            .Size = 12: .Bold = msoTrue: .Fill.ForeColor.RGB = RGB(22, 58, 92)
        End With
        For Each p In urgenti
            With .Paragraphs(CLng(p)).Font
                .Bold = msoTrue: .Fill.ForeColor.RGB = RGB(185, 28, 28)
            End With
        Next p
    End With
End Sub

Private Function AvvisoPulizia() As String
    Dim ws As Worksheet, r As Long, ultima As Date
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Registro pulizie")
    On Error GoTo 0
    If Not ws Is Nothing Then
        For r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row To 2 Step -1
            If VarType(ws.Cells(r, 1).Value) = vbDate Then ultima = ws.Cells(r, 1).Value: Exit For
        Next r
    End If
    If ultima = 0 Then
        AvvisoPulizia = "Pulizia mensile dei dati mai eseguita: Alt+F8 > PulisciStorico." & vbLf
    ElseIf Date - Int(ultima) > 31 Then
        AvvisoPulizia = "Pulizia mensile da fare (ultima il " & Format$(ultima, "dd/mm/yyyy") & "): Alt+F8 > PulisciStorico." & vbLf
    End If
End Function

Private Function PrenotazioniFuture() As Long
    Dim ws As Worksheet, ult As Long, v As Variant, i As Long
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If ult < 2 Then Exit Function
    v = ws.Range("G1:G" & ult).Value
    For i = 2 To ult
        If VarType(v(i, 1)) = vbDate Then
            If Int(CDbl(v(i, 1))) >= CLng(Date) Then PrenotazioniFuture = PrenotazioniFuture + 1
        End If
    Next i
End Function

' Riga di intestazione ("Data") del blocco della seduta che contiene la riga r
Private Function RigaIntestazione(ByVal r As Long) As Long
    Dim cal As Worksheet, h As Long
    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    For h = r To r - 6 Step -1
        If h < 1 Then Exit For
        If CStr(cal.Cells(h, 2).Value) = "Data" Then RigaIntestazione = h: Exit Function
    Next h
    RigaIntestazione = r
End Function

' ---------------------------------------------------------------- navigazione
' Dopo un link "Apri" della Home: mostra tutta la seduta dalla colonna A, con la cella della data selezionata.
' Chiamata da Workbook_SheetFollowHyperlink (Questa_cartella_di_lavoro).
Public Sub SistemaVistaSeduta()
    Dim cal As Worksheet, primo As Long
    If ActiveSheet.Name <> GP_FOGLIO_CAL Then Exit Sub
    Set cal = ActiveSheet
    primo = ActiveCell.Row
    ActiveWindow.ScrollColumn = 1
    ActiveWindow.ScrollRow = RigaIntestazione(primo)
    cal.Cells(primo, 2).Select
End Sub

Public Sub VaiAlCalendario()
    Dim cal As Worksheet, s As Variant, t As Variant, primo As Long, h As Long
    Set cal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    For Each s In SeduteFuture()
        For Each t In TurniSeduta(s(0))
            primo = t(0)
            Exit For
        Next t
        Exit For
    Next s
    If primo = 0 Then primo = cal.Cells(cal.Rows.Count, GP_COL_ORA).End(xlUp).Row
    h = RigaIntestazione(primo)
    cal.Activate
    ActiveWindow.ScrollColumn = 1
    ActiveWindow.ScrollRow = h
    cal.Cells(primo, GP_COL_P1).Select
End Sub

Public Sub VaiIstruzioni()
    On Error Resume Next
    ThisWorkbook.Worksheets("Istruzioni").Activate
    If Err.Number <> 0 Then MsgBox "Il foglio Istruzioni non c'e': Alt+F8 > CreaFoglioIstruzioni.", vbInformation, "Istruzioni"
End Sub

Public Sub VaiImpostazioni()
    On Error Resume Next
    ThisWorkbook.Worksheets("Impostazioni").Visible = xlSheetVisible   ' la linguetta puo' essere nascosta
    ThisWorkbook.Worksheets("Impostazioni").Activate
    ThisWorkbook.Worksheets("Impostazioni").Range("B5").Select
End Sub
