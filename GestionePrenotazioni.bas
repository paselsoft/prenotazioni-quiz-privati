Attribute VB_Name = "modGestionePrenotazioni"
Option Explicit

' ============================================================================
' GESTIONE PRENOTAZIONI
'   ApriPrenotazione  -> modulo di prenotazione guidato (frmPrenotazione)
'   ApriRicerca       -> ricerca, spostamento e annullamento (frmRicerca)
'   CreaPulsantiGestione -> (una volta sola) aggiunge i pulsanti al Calendario
'   NuovaSeduta / CambiaPostiSeduta / EliminaSeduta -> gestione delle sedute nel Calendario
'
' Annullamenti e spostamenti vengono scritti nel foglio "Registro operazioni"
' (data/ora, operatore, operazione, marca, esame prima/dopo: niente nomi).
' ============================================================================

Public Const GP_FOGLIO_CAL As String = "Calendario"
Public Const GP_FOGLIO_EL As String = "Elenco Candidati"
Public Const GP_FOGLIO_MASC As String = "Maschera"
Public Const GP_FOGLIO_REG As String = "Registro operazioni"
Public Const GP_COL_DATA As Long = 4      ' D
Public Const GP_COL_ORA As Long = 6       ' F
Public Const GP_COL_P1 As Long = 7        ' G = postazione 1
Public Const GP_COL_PMAX As Long = 10     ' J = postazione 4 (l'ultima possibile)
Public Const GP_COL_POSTI As Long = 11    ' K = posti per i privatisti in quel turno (3 o 4)
Public Const GP_MAX_RISULTATI As Long = 300
Public Const GP_COL_EL_PRATICA As Long = 11   ' Elenco Candidati, colonna K: data di registrazione della pratica

' Cella del Calendario selezionata quando si apre il modulo di prenotazione
Public gPreRiga As Long
Public gPreCol As Long
Public gPreCognome As String

' ============================== Pulsanti ==============================

Public Sub ApriPrenotazione()
    Dim c As Range
    If SolaLettura("Nuova prenotazione") Then Exit Sub
    gPreRiga = 0: gPreCol = 0: gPreCognome = ""
    If TypeName(Selection) = "Range" Then
        Set c = ActiveCell
        If c.Worksheet.Name = GP_FOGLIO_CAL Then
            If c.Column >= GP_COL_P1 And c.Column < GP_COL_P1 + PostiRiga(c.Row) Then
                If RigaTurno(c.Row) Then
                    gPreRiga = c.Row: gPreCol = c.Column
                    gPreCognome = TestoPulito(c.Value)
                End If
            End If
        End If
    End If
    frmPrenotazione.Show
End Sub

Public Sub ApriRicerca()
    If ThisWorkbook.ReadOnly Then AvvisoSolaLettura      ' si puo' consultare, non modificare
    frmRicerca.Show
End Sub

' Da lanciare una volta: aggiunge "Nuova prenotazione" e "Cerca / Sposta / Annulla"
' accanto al pulsante "Prenota Candidato", con lo stesso aspetto.
Public Sub CreaPulsantiGestione()
    Dim ws As Worksheet, modello As Shape, i As Long, azione As String
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    For i = 1 To ws.Shapes.Count
        azione = ""
        On Error Resume Next
        azione = ws.Shapes(i).OnAction
        On Error GoTo 0
        If InStr(1, azione, "inserisciCandidato", vbTextCompare) > 0 Then Set modello = ws.Shapes(i)
    Next i
    CreaPulsante ws, modello, "btnNuovaPrenotazione", "Nuova prenotazione", "ApriPrenotazione", 1
    CreaPulsante ws, modello, "btnCercaPrenotazione", "Cerca / Sposta / Annulla", "ApriRicerca", 2
    CreaPulsante ws, modello, "btnNuovaSeduta", "Nuova seduta", "NuovaSeduta", 3
    CreaPulsante ws, modello, "btnPostiSeduta", "Posti seduta", "CambiaPostiSeduta", 4
    MsgBox "Pulsanti presenti nel Calendario: Nuova prenotazione, Cerca / Sposta / Annulla, Nuova seduta, Posti seduta." & vbLf & _
           "Se vuoi, spostali o ridimensionali con il tasto destro.", vbInformation, "Pulsanti"
End Sub

Private Sub CreaPulsante(ws As Worksheet, modello As Shape, ByVal nome As String, ByVal testo As String, _
                         ByVal macro As String, ByVal posizione As Long)
    Dim s As Shape
    On Error Resume Next
    Set s = ws.Shapes(nome)
    On Error GoTo 0
    If Not s Is Nothing Then Exit Sub                      ' gia' presente
    If modello Is Nothing Then
        Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("E1").Left + (posizione - 1) * 175, 8, 160, 48)
    Else
        Set s = modello.Duplicate
        s.Top = modello.Top
        s.Left = modello.Left + posizione * (modello.Width + 15)
    End If
    s.Name = nome
    s.TextFrame2.TextRange.Text = testo
    s.OnAction = macro
End Sub

' ============================== Posti per turno ==============================

' Posti attivi (1-4) dal valore della colonna K; se vuota o non valida, il valore del foglio Impostazioni
Public Function PostiDaValore(ByVal v As Variant) As Long
    PostiDaValore = PostiPredefiniti()
    If IsError(v) Then Exit Function
    If IsNumeric(v) And Len(Trim$(CStr(v))) > 0 Then
        If CLng(v) >= 1 And CLng(v) <= GP_COL_PMAX - GP_COL_P1 + 1 Then PostiDaValore = CLng(v)
    End If
End Function

Public Function PostiRiga(ByVal r As Long) As Long
    PostiRiga = PostiDaValore(ThisWorkbook.Worksheets(GP_FOGLIO_CAL).Cells(r, GP_COL_POSTI).Value)
End Function

' Colora le postazioni del turno: attive = colore della postazione 1, non attive = grigio
Public Sub ColoraPostazioni(ByVal r As Long)
    Dim ws As Worksheet, c As Long, posti As Long, colore As Long
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    posti = PostiRiga(r)
    colore = ws.Cells(r, GP_COL_P1).Interior.Color
    For c = GP_COL_P1 + 1 To GP_COL_PMAX
        If c < GP_COL_P1 + posti Then
            ws.Cells(r, c).Interior.Color = colore
        Else
            ws.Cells(r, c).Interior.Color = RGB(217, 217, 217)
        End If
    Next c
End Sub

' Righe dei turni della seduta del giorno d
Private Function RigheSeduta(ByVal d As Date) As Collection
    Dim ws As Worksheet, r As Long, ult As Long, col As New Collection
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    ult = ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row
    For r = 7 To ult
        If RigaTurno(r) Then
            If Int(CDbl(ws.Cells(r, GP_COL_DATA).Value)) = CLng(d) Then col.Add r
        End If
    Next r
    Set RigheSeduta = col
End Function

' Pulsante "Posti seduta": cambia i posti (3 o 4) di tutti i turni della seduta selezionata
Public Sub CambiaPostiSeduta()
    Dim ws As Worksheet, d As Date, risposta As String, posti As Long, r As Variant, conflitti As String, c As Long
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    If Not ActiveSheet Is ws Then
        MsgBox "Vai al Calendario e seleziona una cella della seduta.", vbExclamation, "Posti seduta": Exit Sub
    End If
    If Not RigaTurno(ActiveCell.Row) Then
        MsgBox "Seleziona una cella in una riga di turno della seduta (righe con l'orario).", vbExclamation, "Posti seduta": Exit Sub
    End If
    d = Int(CDbl(ws.Cells(ActiveCell.Row, GP_COL_DATA).Value))
    risposta = InputBox("Posti per i privatisti in ogni turno della seduta di " & Format$(d, "dddd dd/mm/yyyy") & _
                        " (da 1 a " & (GP_COL_PMAX - GP_COL_P1 + 1) & "):", "Posti seduta", CStr(PostiRiga(ActiveCell.Row)))
    If Len(Trim$(risposta)) = 0 Then Exit Sub
    If Not IsNumeric(risposta) Then MsgBox "Scrivi un numero.", vbExclamation, "Posti seduta": Exit Sub
    posti = CLng(risposta)
    If posti < 1 Or posti > GP_COL_PMAX - GP_COL_P1 + 1 Then
        MsgBox "Il numero di posti deve essere da 1 a " & (GP_COL_PMAX - GP_COL_P1 + 1) & ".", vbExclamation, "Posti seduta": Exit Sub
    End If
    For Each r In RigheSeduta(d)
        For c = GP_COL_P1 + posti To GP_COL_PMAX
            If Len(TestoPulito(ws.Cells(r, c).Value)) > 0 Then
                conflitti = conflitti & "- ore " & Format$(OraDi(ws.Cells(r, GP_COL_ORA).Value2), "hh:mm") & ", postazione " & _
                            (c - GP_COL_P1 + 1) & ": " & TestoPulito(ws.Cells(r, c).Value) & vbLf
            End If
        Next c
    Next r
    If Len(conflitti) > 0 Then
        MsgBox "Non posso ridurre i posti: queste postazioni sono gia' prenotate." & vbLf & vbLf & conflitti & vbLf & _
               "Sposta prima le prenotazioni con ""Cerca / Sposta / Annulla"".", vbExclamation, "Posti seduta"
        Exit Sub
    End If
    For Each r In RigheSeduta(d)
        ws.Cells(r, GP_COL_POSTI).Value = posti
        ColoraPostazioni r
    Next r
    ThisWorkbook.Save
    Application.StatusBar = "Seduta del " & Format$(d, "dd/mm/yyyy") & ": " & posti & " posti per turno"
End Sub

' Pulsante "Nuova seduta": aggiunge in fondo al Calendario un blocco per una nuova data
Public Sub NuovaSeduta()
    Dim ws As Worksheet, ultTurno As Long, ultData As Date
    Dim proposta As Date, risposta As String, nuovaData As Date, posti As Long, festa As String
    If SolaLettura("Nuova seduta") Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    ultTurno = ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row
    If Not RigaTurno(ultTurno) Then
        MsgBox "Non trovo l'ultima seduta in fondo al Calendario.", vbCritical, "Nuova seduta": Exit Sub
    End If
    ultData = Int(CDbl(ws.Cells(ultTurno, GP_COL_DATA).Value))

    ' proposta: il martedi' o venerdi' successivo all'ultima seduta, saltando i festivi
    proposta = ultData + 1
    Do While (Weekday(proposta, vbMonday) <> 2 And Weekday(proposta, vbMonday) <> 5) Or Len(Festivita(proposta)) > 0
        proposta = proposta + 1
    Loop
    risposta = InputBox("Ultima seduta: " & Format$(ultData, "dddd dd/mm/yyyy") & vbLf & vbLf & _
                        "Data della nuova seduta (gg/mm/aaaa):", "Nuova seduta", Format$(proposta, "dd/mm/yyyy"))
    If Len(Trim$(risposta)) = 0 Then Exit Sub
    If Not IsDate(risposta) Then MsgBox "Data non valida.", vbExclamation, "Nuova seduta": Exit Sub
    nuovaData = Int(CDate(risposta))
    If nuovaData <= ultData Then
        MsgBox "La nuova seduta deve essere dopo l'ultima (" & Format$(ultData, "dd/mm/yyyy") & ").", vbExclamation, "Nuova seduta"
        Exit Sub
    End If
    If Weekday(nuovaData, vbMonday) >= 6 Then
        If MsgBox(Format$(nuovaData, "dddd dd/mm/yyyy") & " cade di sabato o domenica. Confermi?", vbQuestion + vbYesNo + vbDefaultButton2, "Nuova seduta") = vbNo Then Exit Sub
    End If
    festa = Festivita(nuovaData)
    If Len(festa) > 0 Then
        If MsgBox(Format$(nuovaData, "dddd dd/mm/yyyy") & " e' un giorno di chiusura (" & festa & "). Apro comunque la seduta?", vbExclamation + vbYesNo + vbDefaultButton2, "Nuova seduta") = vbNo Then Exit Sub
    End If
    posti = ChiediPosti("Nuova seduta")
    If posti = 0 Then Exit Sub

    If AccodaSeduta(nuovaData, posti) Then
        ThisWorkbook.Save
        MsgBox "Seduta di " & Format$(nuovaData, "dddd dd/mm/yyyy") & " aperta con " & posti & " posti per turno.", vbInformation, "Nuova seduta"
    End If
End Sub

' Chiede i posti per turno (0 = annullato o non valido)
Public Function ChiediPosti(ByVal titolo As String) As Long
    Dim risposta As String, posti As Long
    risposta = InputBox("Posti per i privatisti in ogni turno (3 o 4):", titolo, CStr(PostiPredefiniti()))
    If Len(Trim$(risposta)) = 0 Then Exit Function
    If Not IsNumeric(risposta) Then MsgBox "Scrivi un numero.", vbExclamation, titolo: Exit Function
    posti = CLng(risposta)
    If posti < 1 Or posti > GP_COL_PMAX - GP_COL_P1 + 1 Then
        MsgBox "Il numero di posti deve essere da 1 a " & (GP_COL_PMAX - GP_COL_P1 + 1) & ".", vbExclamation, titolo: Exit Function
    End If
    ChiediPosti = posti
End Function

' Aggiunge in fondo al Calendario una seduta (copia del blocco dell'ultima, svuotato).
' Non salva il file e non mostra messaggi se va tutto bene: lo fa chi la chiama.
Public Function AccodaSeduta(ByVal nuovaData As Date, ByVal posti As Long) As Boolean
    Dim ws As Worksheet, ultTurno As Long, intestazione As Long, primoVecchio As Long
    Dim dest As Long, scarto As Long, primoNuovo As Long, ultimoNuovo As Long, r As Long, schermo As Boolean

    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    ultTurno = ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row
    If Not RigaTurno(ultTurno) Then
        MsgBox "Non trovo l'ultima seduta in fondo al Calendario.", vbCritical, "Nuova seduta": Exit Function
    End If
    If nuovaData <= Int(CDbl(ws.Cells(ultTurno, GP_COL_DATA).Value)) Then
        MsgBox "La seduta del " & Format$(nuovaData, "dd/mm/yyyy") & " non e' dopo l'ultima del Calendario.", vbExclamation, "Nuova seduta": Exit Function
    End If
    intestazione = ultTurno
    Do While intestazione > 1 And CStr(ws.Cells(intestazione, 2).Value) <> "Data"
        intestazione = intestazione - 1
    Loop
    primoVecchio = intestazione + 1
    Do While primoVecchio < ultTurno And Not RigaTurno(primoVecchio)
        primoVecchio = primoVecchio + 1
    Loop

    On Error GoTo Errore
    schermo = Application.ScreenUpdating
    Application.ScreenUpdating = False
    dest = ultTurno + 2                                       ' una riga vuota di separazione
    scarto = dest - intestazione
    ws.Rows(intestazione & ":" & ultTurno).Copy Destination:=ws.Rows(dest)
    Application.CutCopyMode = False
    primoNuovo = primoVecchio + scarto
    ultimoNuovo = ultTurno + scarto
    ws.Cells(primoNuovo, 2).Value = nuovaData                  ' data scritta come valore (niente catena di formule)
    For r = primoNuovo To ultimoNuovo
        ws.Cells(r, GP_COL_DATA).Formula = "=B" & primoNuovo
        ws.Range(ws.Cells(r, GP_COL_P1), ws.Cells(r, GP_COL_PMAX)).ClearContents
        ws.Cells(r, GP_COL_POSTI).Value = posti
        ColoraPostazioni r
    Next r
    Application.ScreenUpdating = schermo
    If schermo Then Application.Goto ws.Cells(intestazione + scarto, 1), True
    AccodaSeduta = True
    Exit Function
Errore:
    Application.ScreenUpdating = True
    MsgBox "Errore durante l'apertura della seduta del " & Format$(nuovaData, "dd/mm/yyyy") & ": " & Err.Description, vbCritical, "Nuova seduta"
End Function

' Elimina la seduta selezionata, solo se non ha prenotazioni (Alt+F8 > EliminaSeduta).
' Operazione rara e non annullabile: per questo non ha un pulsante.
Public Sub EliminaSeduta()
    Dim ws As Worksheet, wsEl As Worksheet, d As Date, righe As Collection, r As Variant, c As Long
    Dim primo As Long, ultimo As Long, intestazione As Long, fine As Long, prenotati As String, nElenco As Long
    Dim ultEl As Long, i As Long, rigaSucc As Long

    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    Set wsEl = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    If Not ActiveSheet Is ws Then
        MsgBox "Vai al Calendario e seleziona una cella della seduta da eliminare.", vbExclamation, "Elimina seduta": Exit Sub
    End If
    If Not RigaTurno(ActiveCell.Row) Then
        MsgBox "Seleziona una cella in una riga di turno (con l'orario) della seduta da eliminare.", vbExclamation, "Elimina seduta": Exit Sub
    End If
    d = Int(CDbl(ws.Cells(ActiveCell.Row, GP_COL_DATA).Value))
    Set righe = RigheSeduta(d)
    primo = righe(1): ultimo = righe(righe.Count)

    ' nessun cognome nelle postazioni
    For Each r In righe
        For c = GP_COL_P1 To GP_COL_PMAX
            If Len(TestoPulito(ws.Cells(r, c).Value)) > 0 Then prenotati = prenotati & "- " & TestoPulito(ws.Cells(r, c).Value) & vbLf
        Next c
    Next r
    ' nessuna prenotazione in elenco per quella data
    ultEl = wsEl.Cells(wsEl.Rows.Count, 3).End(xlUp).Row
    For i = 2 To ultEl
        If VarType(wsEl.Cells(i, 7).Value) = vbDate Then
            If Int(CDbl(wsEl.Cells(i, 7).Value)) = CLng(d) Then nElenco = nElenco + 1
        End If
    Next i
    If Len(prenotati) > 0 Or nElenco > 0 Then
        MsgBox "La seduta di " & Format$(d, "dddd dd/mm/yyyy") & " ha delle prenotazioni e non viene eliminata." & vbLf & vbLf & _
               IIf(Len(prenotati) > 0, "Nel Calendario:" & vbLf & Left$(prenotati, 600) & vbLf, "") & _
               IIf(nElenco > 0, "In Elenco Candidati: " & nElenco & " prenotazioni con questa data." & vbLf, "") & vbLf & _
               "Prima spostale o annullale con ""Cerca / Sposta / Annulla"".", vbExclamation, "Elimina seduta"
        Exit Sub
    End If

    ' righe del blocco: intestazione ... ultimo turno (+ la riga vuota che segue)
    intestazione = primo
    Do While intestazione > 1 And CStr(ws.Cells(intestazione, 2).Value) <> "Data"
        intestazione = intestazione - 1
    Loop
    If intestazione <= 5 Then
        MsgBox "La prima seduta in alto non si elimina (contiene le intestazioni del foglio).", vbExclamation, "Elimina seduta": Exit Sub
    End If
    fine = ultimo
    If Application.WorksheetFunction.CountA(ws.Rows(ultimo + 1)) = 0 Then fine = ultimo + 1

    If MsgBox("Elimino la seduta di " & Format$(d, "dddd dd/mm/yyyy") & " (righe " & intestazione & "-" & fine & ")?" & vbLf & vbLf & _
              "L'operazione non si puo' annullare.", vbExclamation + vbYesNo + vbDefaultButton2, "Elimina seduta") = vbNo Then Exit Sub

    On Error GoTo Errore
    Application.ScreenUpdating = False
    ' se la seduta successiva calcola la sua data da questa (vecchia catena +3/+4), la trasformo in valore
    rigaSucc = fine + 1
    Do While rigaSucc <= ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row And Not RigaTurno(rigaSucc)
        rigaSucc = rigaSucc + 1
    Loop
    If RigaTurno(rigaSucc) Then
        If ws.Cells(rigaSucc, 2).HasFormula Then ws.Cells(rigaSucc, 2).Value = ws.Cells(rigaSucc, 2).Value
    End If
    ws.Rows(intestazione & ":" & fine).Delete
    Application.ScreenUpdating = True
    ThisWorkbook.Save
    Application.StatusBar = "Seduta del " & Format$(d, "dd/mm/yyyy") & " eliminata"
    MsgBox "Seduta di " & Format$(d, "dddd dd/mm/yyyy") & " eliminata.", vbInformation, "Elimina seduta"
    Exit Sub
Errore:
    Application.ScreenUpdating = True
    MsgBox "Errore durante l'eliminazione: " & Err.Description & vbLf & "Chiudi il file senza salvare e riaprilo.", vbCritical, "Elimina seduta"
End Sub

' ============================== Calendario ==============================

Public Function RigaTurno(ByVal r As Long) As Boolean
    Dim ws As Worksheet, ora As Variant
    If r < 7 Then Exit Function
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    If VarType(ws.Cells(r, GP_COL_DATA).Value) <> vbDate Then Exit Function
    ora = ws.Cells(r, GP_COL_ORA).Value2
    If IsError(ora) Then Exit Function
    If IsNumeric(ora) And Len(Trim$(CStr(ora))) > 0 Then RigaTurno = True
End Function

Private Sub LeggiCalendario(ByRef vD As Variant, ByRef vF As Variant, ByRef vP As Variant, ByRef ult As Long, _
                            Optional ByRef vK As Variant)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    ult = ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row
    If ult < 8 Then ult = 8
    vD = ws.Range(ws.Cells(1, GP_COL_DATA), ws.Cells(ult, GP_COL_DATA)).Value
    vF = ws.Range(ws.Cells(1, GP_COL_ORA), ws.Cells(ult, GP_COL_ORA)).Value2
    vP = ws.Range(ws.Cells(1, GP_COL_P1), ws.Cells(ult, GP_COL_PMAX)).Value
    vK = ws.Range(ws.Cells(1, GP_COL_POSTI), ws.Cells(ult, GP_COL_POSTI)).Value
End Sub

Private Function TurnoValido(vD As Variant, vF As Variant, ByVal i As Long) As Boolean
    If VarType(vD(i, 1)) <> vbDate Then Exit Function
    If IsError(vF(i, 1)) Then Exit Function
    If IsNumeric(vF(i, 1)) And Len(Trim$(CStr(vF(i, 1)))) > 0 Then TurnoValido = True
End Function

' Posti liberi del turno: si contano solo le postazioni attive (colonna K: 3 o 4)
Private Function LiberiRiga(vP As Variant, vK As Variant, ByVal i As Long) As Long
    Dim j As Long
    For j = 1 To PostiDaValore(vK(i, 1))
        If Not IsError(vP(i, j)) Then
            If Len(Trim$(CStr(vP(i, j)))) = 0 Then LiberiRiga = LiberiRiga + 1
        End If
    Next j
End Function

' Sedute da oggi in poi: Collection di Array(data, posti liberi)
Public Function SeduteFuture() As Collection
    Dim vD As Variant, vF As Variant, vP As Variant, ult As Long, i As Long
    Dim col As New Collection, d As Date, ultimaData As Date, liberi As Long, aperta As Boolean, vK As Variant
    LeggiCalendario vD, vF, vP, ult, vK
    For i = 7 To ult
        If TurnoValido(vD, vF, i) Then
            d = Int(CDbl(vD(i, 1)))
            If d >= Date Then
                If aperta And d <> ultimaData Then
                    col.Add Array(ultimaData, liberi)
                    liberi = 0
                End If
                ultimaData = d: aperta = True
                liberi = liberi + LiberiRiga(vP, vK, i)
            End If
        End If
    Next i
    If aperta Then col.Add Array(ultimaData, liberi)
    Set SeduteFuture = col
End Function

' Turni di una seduta: Collection di Array(riga del Calendario, ora, posti liberi)
Public Function TurniSeduta(ByVal d As Date) As Collection
    Dim vD As Variant, vF As Variant, vP As Variant, ult As Long, i As Long, col As New Collection, vK As Variant
    LeggiCalendario vD, vF, vP, ult, vK
    For i = 7 To ult
        If TurnoValido(vD, vF, i) Then
            If Int(CDbl(vD(i, 1))) = CLng(d) Then col.Add Array(i, OraDi(vF(i, 1)), LiberiRiga(vP, vK, i))
        End If
    Next i
    Set TurniSeduta = col
End Function

' Riempie una casella a discesa con le sedute future che hanno posti liberi
Public Sub RiempiSedute(cbo As Object, ByRef dateSedute() As Date)
    Dim s As Variant, n As Long
    cbo.Clear
    ReDim dateSedute(0 To 0)
    For Each s In SeduteFuture()
        If s(1) > 0 Then
            ReDim Preserve dateSedute(0 To n)
            dateSedute(n) = s(0)
            cbo.AddItem Format$(s(0), "ddd dd/mm/yyyy") & "   -   " & s(1) & IIf(s(1) = 1, " posto libero", " posti liberi")
            n = n + 1
        End If
    Next s
End Sub

' Riempie una casella a discesa con i turni della seduta che hanno posti liberi
Public Sub RiempiTurni(cbo As Object, ByVal d As Date, ByRef righe() As Long)
    Dim t As Variant, n As Long
    cbo.Clear
    ReDim righe(0 To 0)
    For Each t In TurniSeduta(d)
        If t(2) > 0 Then
            ReDim Preserve righe(0 To n)
            righe(n) = t(0)
            cbo.AddItem Format$(t(1), "hh:mm") & "   (" & t(2) & IIf(t(2) = 1, " libero)", " liberi)")
            n = n + 1
        End If
    Next t
End Sub

Public Function PrimaPostazioneLibera(ByVal riga As Long) As Long
    Dim ws As Worksheet, c As Long
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    For c = GP_COL_P1 To GP_COL_P1 + PostiRiga(riga) - 1
        If Len(TestoPulito(ws.Cells(riga, c).Value)) = 0 Then PrimaPostazioneLibera = c: Exit Function
    Next c
End Function

Public Function TrovaCellaCalendario(ByVal cognome As String, ByVal d As Date, ByVal ora As Double) As Range
    Dim ws As Worksheet, vD As Variant, vF As Variant, vP As Variant, ult As Long, i As Long, j As Long
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    LeggiCalendario vD, vF, vP, ult
    For i = 7 To ult
        If TurnoValido(vD, vF, i) Then
            If Int(CDbl(vD(i, 1))) = CLng(d) And Abs(OraDi(vF(i, 1)) - ora) < 0.0003 Then
                For j = 1 To GP_COL_PMAX - GP_COL_P1 + 1
                    If TestoPulito(vP(i, j)) = cognome Then
                        Set TrovaCellaCalendario = ws.Cells(i, GP_COL_P1 + j - 1)
                        Exit Function
                    End If
                Next j
            End If
        End If
    Next i
End Function

' ============================== Elenco ==============================

Private Sub LeggiElenco(ByRef v As Variant, ByRef vOra As Variant, ByRef ult As Long)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If ult < 2 Then ult = 2
    v = ws.Range("A1:K" & ult).Value
    vOra = ws.Range("H1:H" & ult).Value2
End Sub

Public Function EsistePrenotazione(ByVal cognome As String, ByVal d As Date, ByVal ora As Double) As Boolean
    Dim v As Variant, vOra As Variant, ult As Long, i As Long
    LeggiElenco v, vOra, ult
    For i = 2 To ult
        If VarType(v(i, 7)) = vbDate Then
            If Int(CDbl(v(i, 7))) = CLng(d) And Abs(OraDi(vOra(i, 1)) - ora) < 0.0003 Then
                If TestoPulito(v(i, 3)) = cognome Then EsistePrenotazione = True: Exit Function
            End If
        End If
    Next i
End Function

' Persone gia' presenti in elenco il cui cognome inizia con il testo (o "cognome nome"),
' oppure con almeno 4 cifre del telefono (es. 333123 trova chi ha 333 1234567).
' Restituisce una matrice: cognome, nome, telefono, email, ultimo esame, data registrazione pratica, marca
' (dalla prenotazione piu' recente della persona).
Public Function CercaPersone(ByVal testo As String) As Variant
    Dim v As Variant, vOra As Variant, ult As Long, i As Long, n As Long, k As Long, j As Long
    Dim visti As Object, chiave As String, cognome As String, nome As String, cifre As String, trovato As Boolean
    Dim tmp(0 To 29, 0 To 6) As String, ris() As Variant
    testo = UCase$(Application.WorksheetFunction.Trim(testo))
    If Len(testo) < 2 Then Exit Function
    cifre = SoloCifreGP(testo)
    If Len(cifre) < 4 Then cifre = ""                    ' telefono: almeno 4 cifre
    LeggiElenco v, vOra, ult
    Set visti = CreateObject("Scripting.Dictionary")
    For i = 2 To ult                                         ' le righe in alto sono le piu' recenti
        cognome = TestoPulito(v(i, 3)): nome = TestoPulito(v(i, 4))
        If Len(cognome) > 0 Then
            trovato = (Left$(cognome, Len(testo)) = testo Or Left$(cognome & " " & nome, Len(testo)) = testo)
            If Not trovato And Len(cifre) > 0 Then trovato = (InStr(SoloCifreGP(TestoGrezzo(v(i, 5))), cifre) > 0)
            If trovato Then
                chiave = cognome & "|" & nome
                If Not visti.Exists(chiave) Then
                    visti.Add chiave, True
                    tmp(n, 0) = cognome
                    tmp(n, 1) = nome
                    tmp(n, 2) = TestoGrezzo(v(i, 5))
                    tmp(n, 3) = LCase$(Replace(TestoGrezzo(v(i, 6)), ";", ""))
                    If VarType(v(i, 7)) = vbDate Then tmp(n, 4) = Format$(v(i, 7), "dd/mm/yyyy")
                    If VarType(v(i, GP_COL_EL_PRATICA)) = vbDate Then tmp(n, 5) = Format$(v(i, GP_COL_EL_PRATICA), "dd/mm/yyyy") Else tmp(n, 5) = "-"
                    tmp(n, 6) = UCase$(Replace(TestoGrezzo(v(i, 1)), " ", ""))
                    n = n + 1
                    If n > UBound(tmp, 1) Then Exit For
                End If
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    ReDim ris(0 To n - 1, 0 To 6)
    For k = 0 To n - 1
        For j = 0 To 6
            ris(k, j) = tmp(k, j)
        Next j
    Next k
    CercaPersone = ris
End Function

' Prenotazioni che contengono il testo in cognome/nome/marca, o le cifre nel telefono.
' Testo vuoto = tutte. Colonne: riga, data, ora, cognome, nome, telefono, marca, data (numero), ora (numero), registrazione pratica.
' In fondo anche i cognomi delle sedute future che sono SOLO nel Calendario (senza prenotazione in elenco):
' per questi la "riga" e' negativa = -(riga Calendario * 10 + postazione), vedi CellaSoloCalendario.
Public Function CercaPrenotazioni(ByVal testo As String, ByVal includiPassate As Boolean) As Variant
    Dim v As Variant, vOra As Variant, ult As Long, i As Long, n As Long, k As Long, j As Long
    Dim T As String, cifre As String, ok As Boolean, cognome As String, nome As String
    Dim chiavi() As Double, righe() As Long, tmpD As Double, tmpL As Long, out() As Variant, spostare As Boolean
    Dim vD As Variant, vF As Variant, vP As Variant, ultC As Long, inElenco As Object, chiave As String, ora As Double

    T = UCase$(Application.WorksheetFunction.Trim(testo))
    cifre = SoloCifreGP(T)
    LeggiElenco v, vOra, ult
    ReDim chiavi(1 To GP_MAX_RISULTATI): ReDim righe(1 To GP_MAX_RISULTATI)

    For i = 2 To ult
        If VarType(v(i, 7)) = vbDate Then
            If includiPassate Or Int(CDbl(v(i, 7))) >= CLng(Date) Then
                cognome = TestoPulito(v(i, 3)): nome = TestoPulito(v(i, 4))
                If Len(T) = 0 Then
                    ok = True
                Else
                    ok = (InStr(cognome & " " & nome, T) > 0) Or (InStr(nome & " " & cognome, T) > 0) _
                         Or (InStr(TestoPulito(v(i, 1)), T) > 0)
                    If Not ok And Len(cifre) >= 4 Then ok = (InStr(SoloCifreGP(TestoGrezzo(v(i, 5))), cifre) > 0)
                End If
                If ok Then
                    n = n + 1
                    righe(n) = i
                    chiavi(n) = Int(CDbl(v(i, 7))) + OraDi(vOra(i, 1))
                    If n = GP_MAX_RISULTATI Then Exit For
                End If
            End If
        End If
    Next i

    ' cognomi solo nel Calendario (sedute future): non hanno nome, telefono ne' marca
    If n < GP_MAX_RISULTATI And (Len(T) = 0 Or Len(cifre) = 0) Then
        Set inElenco = CreateObject("Scripting.Dictionary")
        For i = 2 To ult
            If VarType(v(i, 7)) = vbDate Then
                If Int(CDbl(v(i, 7))) >= CLng(Date) Then
                    chiave = TestoPulito(v(i, 3)) & "|" & CLng(Int(CDbl(v(i, 7)))) & "|" & CLng(OraDi(vOra(i, 1)) * 1440)
                    inElenco(chiave) = inElenco(chiave) + 1
                End If
            End If
        Next i
        LeggiCalendario vD, vF, vP, ultC
        For i = 7 To ultC
            If TurnoValido(vD, vF, i) Then
                If Int(CDbl(vD(i, 1))) >= CLng(Date) Then
                    ora = OraDi(vF(i, 1))
                    For j = 1 To GP_COL_PMAX - GP_COL_P1 + 1
                        cognome = TestoPulito(vP(i, j))
                        If Len(cognome) > 0 Then
                            chiave = cognome & "|" & CLng(Int(CDbl(vD(i, 1)))) & "|" & CLng(ora * 1440)
                            If inElenco(chiave) > 0 Then
                                inElenco(chiave) = inElenco(chiave) - 1      ' ha la sua prenotazione in elenco
                            ElseIf Len(T) = 0 Or InStr(cognome, T) > 0 Then
                                n = n + 1
                                righe(n) = -(i * 10 + j)
                                chiavi(n) = Int(CDbl(vD(i, 1))) + ora
                                If n = GP_MAX_RISULTATI Then Exit For
                            End If
                        End If
                    Next j
                    If n = GP_MAX_RISULTATI Then Exit For
                End If
            End If
        Next i
    End If
    If n = 0 Then Exit Function

    ' ordinamento: solo future = dalla piu' vicina; con le passate = dalla piu' recente
    For k = 2 To n
        tmpD = chiavi(k): tmpL = righe(k): j = k - 1
        Do While j >= 1
            If includiPassate Then spostare = (chiavi(j) < tmpD) Else spostare = (chiavi(j) > tmpD)
            If Not spostare Then Exit Do
            chiavi(j + 1) = chiavi(j): righe(j + 1) = righe(j)
            j = j - 1
        Loop
        chiavi(j + 1) = tmpD: righe(j + 1) = tmpL
    Next k

    ReDim out(0 To n - 1, 0 To 9)
    For k = 1 To n
        i = righe(k)
        If i < 0 Then
            ' solo nel Calendario
            out(k - 1, 0) = i
            out(k - 1, 1) = Format$(Int(chiavi(k)), "dd/mm/yyyy")
            out(k - 1, 2) = Format$(chiavi(k) - Int(chiavi(k)), "hh:mm")
            out(k - 1, 3) = TestoPulito(vP((-i) \ 10, (-i) Mod 10))
            out(k - 1, 4) = "(solo nel Calendario)"
            out(k - 1, 5) = ""
            out(k - 1, 6) = ""
            out(k - 1, 7) = CStr(Int(chiavi(k)))
            out(k - 1, 8) = CStr(chiavi(k) - Int(chiavi(k)))
            out(k - 1, 9) = "da completare"
            GoTo Prossima
        End If
        out(k - 1, 0) = i
        out(k - 1, 1) = Format$(v(i, 7), "dd/mm/yyyy")
        out(k - 1, 2) = Format$(OraDi(vOra(i, 1)), "hh:mm")
        out(k - 1, 3) = TestoPulito(v(i, 3))
        out(k - 1, 4) = TestoPulito(v(i, 4))
        out(k - 1, 5) = TestoGrezzo(v(i, 5))
        out(k - 1, 6) = TestoPulito(v(i, 1))
        out(k - 1, 7) = CStr(Int(CDbl(v(i, 7))))
        out(k - 1, 8) = CStr(OraDi(vOra(i, 1)))
        If VarType(v(i, GP_COL_EL_PRATICA)) = vbDate Then out(k - 1, 9) = Format$(v(i, GP_COL_EL_PRATICA), "dd/mm/yyyy") Else out(k - 1, 9) = "-"
Prossima:
    Next k
    CercaPrenotazioni = out
End Function

' Cella del Calendario di un risultato "solo nel Calendario" (riga negativa di CercaPrenotazioni),
' solo se contiene ancora quel cognome
Public Function CellaSoloCalendario(ByVal codice As Long, ByVal cognome As String) As Range
    Dim c As Range
    If codice >= 0 Then Exit Function
    Set c = ThisWorkbook.Worksheets(GP_FOGLIO_CAL).Cells((-codice) \ 10, GP_COL_P1 + ((-codice) Mod 10) - 1)
    If TestoPulito(c.Value) = cognome Then Set CellaSoloCalendario = c
End Function

' Toglie dal Calendario un cognome senza prenotazione in elenco (con conferma, registro e salvataggio)
Public Function LiberaPostoCalendario(cella As Range) As Boolean
    Const TITOLO As String = "Libera il posto"
    Dim cognome As String, d As Date, ora As Double
    If SolaLettura(TITOLO) Then Exit Function
    cognome = TestoPulito(cella.Value)
    d = Int(CDbl(cella.Worksheet.Cells(cella.Row, GP_COL_DATA).Value))
    ora = OraDi(cella.Worksheet.Cells(cella.Row, GP_COL_ORA).Value2)
    If MsgBox(cognome & " e' nel Calendario (" & Format$(d, "dddd dd/mm/yyyy") & " ore " & Format$(ora, "hh:mm") & ")" & vbLf & _
              "ma non ha una prenotazione nell'Elenco Candidati." & vbLf & vbLf & _
              "Tolgo il cognome dal Calendario? Il posto torna libero." & vbLf & _
              "Fallo solo se il candidato non deve fare l'esame in quel turno.", vbExclamation + vbYesNo + vbDefaultButton2, TITOLO) = vbNo Then Exit Function
    On Error GoTo Errore
    cella.ClearContents
    ScriviRegistroOperazioni "Posto liberato nel Calendario (senza prenotazione)", "", d, ora, 0, 0
    ThisWorkbook.Save
    Notifica "Posto liberato: " & cognome & " tolto dal Calendario (" & Format$(d, "ddd dd/mm") & " ore " & Format$(ora, "hh:mm") & ")"
    LiberaPostoCalendario = True
    Exit Function
Errore:
    MsgBox "Errore: " & Err.Description, vbCritical, TITOLO
End Function

' La riga dell'elenco e' ancora quella attesa? (l'elenco puo' essere cambiato)
Private Function RigaCorrisponde(ByVal riga As Long, ByVal cognome As String, ByVal d As Date, ByVal ora As Double) As Boolean
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    If riga < 2 Then Exit Function
    If VarType(ws.Cells(riga, 7).Value) <> vbDate Then Exit Function
    RigaCorrisponde = (TestoPulito(ws.Cells(riga, 3).Value) = cognome) _
                      And (Int(CDbl(ws.Cells(riga, 7).Value)) = CLng(d)) _
                      And (Abs(OraDi(ws.Cells(riga, 8).Value2) - ora) < 0.0003)
End Function

Private Function AltraPrenotazioneStessaData(ByVal rigaEsclusa As Long, ByVal cognome As String, _
                                             ByVal nome As String, ByVal d As Date) As Boolean
    Dim v As Variant, vOra As Variant, ult As Long, i As Long
    LeggiElenco v, vOra, ult
    For i = 2 To ult
        If i <> rigaEsclusa And VarType(v(i, 7)) = vbDate Then
            If Int(CDbl(v(i, 7))) = CLng(d) Then
                If TestoPulito(v(i, 3)) = cognome And TestoPulito(v(i, 4)) = nome Then
                    AltraPrenotazioneStessaData = True: Exit Function
                End If
            End If
        End If
    Next i
End Function

' ============================== Prove di teoria ==============================

' Controlla la nuova data d rispetto alle altre prove della stessa persona (cognome + nome) e alla pratica:
'  bloccante     -> intervallo minimo tra due prove non rispettato (1 mese + 1 giorno); si puo' forzare solo per un omonimo
'  bloccoPratica -> seduta fuori dalla validita' della pratica (data registrazione + 6 mesi) o prove gia' esaurite
'  avviso        -> troppe prove quando la data della pratica non e' nota (controllo approssimato)
' dataPratica = data di registrazione della pratica (0 = non indicata: si cerca nelle altre prenotazioni della persona).
' rigaEsclusa = riga dell'elenco da non considerare (la prenotazione che si sposta), 0 = nessuna.
Public Sub ControllaProve(ByVal cognome As String, ByVal nome As String, ByVal d As Date, ByVal rigaEsclusa As Long, _
                          ByVal dataPratica As Date, ByRef bloccante As String, ByRef bloccoPratica As String, ByRef avviso As String)
    Dim v As Variant, vOra As Variant, ult As Long, i As Long, d0 As Date, primaUtile As Date, dp As Date
    Dim mesiInt As Long, giorniInt As Long, mesiVal As Long, altre As Long, date0 As String
    Dim inizio As Date, scadenza As Date, esatta As Boolean

    bloccante = "": bloccoPratica = "": avviso = ""
    mesiInt = IntervalloMesi(): giorniInt = IntervalloGiorni(): mesiVal = MesiValiditaPratica()
    LeggiElenco v, vOra, ult

    ' data di registrazione della pratica: quella indicata, altrimenti la piu' recente (non successiva a d) tra le altre prenotazioni
    inizio = Int(CDbl(dataPratica))
    If inizio = 0 Then
        For i = 2 To ult
            If i <> rigaEsclusa And VarType(v(i, GP_COL_EL_PRATICA)) = vbDate Then
                If TestoPulito(v(i, 3)) = cognome And TestoPulito(v(i, 4)) = nome Then
                    dp = Int(CDbl(v(i, GP_COL_EL_PRATICA)))
                    If dp <= d And dp > inizio Then inizio = dp
                End If
            End If
        Next i
    End If
    esatta = (inizio > 0)
    If esatta Then scadenza = DateAdd("m", mesiVal, inizio)

    For i = 2 To ult
        If i <> rigaEsclusa And VarType(v(i, 7)) = vbDate Then
            If TestoPulito(v(i, 3)) = cognome And TestoPulito(v(i, 4)) = nome Then
                d0 = Int(CDbl(v(i, 7)))
                If d0 <> d Then
                    If d > d0 Then
                        primaUtile = DateAdd("d", giorniInt, DateAdd("m", mesiInt, d0))
                        If d < primaUtile Then bloccante = bloccante & "- prova del " & Format$(d0, "dd/mm/yyyy") & _
                            ": la successiva non prima del " & Format$(primaUtile, "dd/mm/yyyy") & vbLf
                    Else
                        primaUtile = DateAdd("d", giorniInt, DateAdd("m", mesiInt, d))
                        If d0 < primaUtile Then bloccante = bloccante & "- prova gia' prenotata il " & Format$(d0, "dd/mm/yyyy") & _
                            ": troppo vicina (con questa data la prova del " & Format$(d0, "dd/mm/yyyy") & " dovrebbe essere dal " & _
                            Format$(primaUtile, "dd/mm/yyyy") & ")" & vbLf
                    End If
                    ' prove della stessa pratica: nel periodo di validita' se la pratica e' nota, altrimenti entro i mesi di validita' da d
                    If esatta Then
                        If d0 >= inizio And d0 <= scadenza Then altre = altre + 1: date0 = date0 & IIf(Len(date0) > 0, ", ", "") & Format$(d0, "dd/mm/yyyy")
                    Else
                        If d0 > DateAdd("m", -mesiVal, d) And d0 < DateAdd("m", mesiVal, d) Then altre = altre + 1: date0 = date0 & IIf(Len(date0) > 0, ", ", "") & Format$(d0, "dd/mm/yyyy")
                    End If
                End If
            End If
        End If
    Next i

    If esatta Then
        If d < inizio Then
            bloccoPratica = bloccoPratica & "- la seduta del " & Format$(d, "dd/mm/yyyy") & " e' precedente alla registrazione della pratica (" & _
                            Format$(inizio, "dd/mm/yyyy") & ")" & vbLf
        ElseIf d > scadenza Then
            bloccoPratica = bloccoPratica & "- la pratica registrata il " & Format$(inizio, "dd/mm/yyyy") & " scade il " & Format$(scadenza, "dd/mm/yyyy") & _
                            ": la seduta del " & Format$(d, "dd/mm/yyyy") & " e' oltre la scadenza" & vbLf
        End If
        If altre >= ProveMassime() Then
            bloccoPratica = bloccoPratica & "- con questa pratica ci sono gia' " & altre & IIf(altre = 1, " prova", " prove") & " (" & date0 & _
                            "): il massimo e' " & ProveMassime() & vbLf
        End If
    Else
        If altre >= ProveMassime() Then
            avviso = cognome & " " & nome & " ha gia' " & altre & IIf(altre = 1, " prova", " prove") & " entro " & mesiVal & _
                     " mesi da questa data (" & date0 & "): il massimo per pratica e' " & ProveMassime() & _
                     " (data di registrazione della pratica non disponibile: controllo approssimato)."
        End If
    End If
End Sub

' Messaggio standard quando l'intervallo minimo non e' rispettato. True = l'operatore conferma comunque (omonimo).
Public Function ConfermaNonostanteIntervallo(ByVal cognome As String, ByVal nome As String, ByVal d As Date, _
                                             ByVal bloccante As String, ByVal titolo As String) As Boolean
    ConfermaNonostanteIntervallo = (MsgBox("Per " & cognome & " " & nome & " la data del " & Format$(d, "dd/mm/yyyy") & _
        " NON rispetta l'intervallo minimo tra due prove (" & IntervalloMesi() & " mese/i e " & IntervalloGiorni() & " giorno/i):" & _
        vbLf & vbLf & bloccante & vbLf & "Scegli un'altra seduta." & vbLf & vbLf & _
        "Prosegui SOLO se si tratta di un'altra persona con lo stesso cognome e nome. Proseguo?", _
        vbCritical + vbYesNo + vbDefaultButton2, titolo) = vbYes)
End Function

' ============================== Annulla / Sposta ==============================

Public Function AnnullaPrenotazione(ByVal riga As Long, ByVal cognome As String, ByVal d As Date, ByVal ora As Double) As Boolean
    Dim wsEl As Worksheet, cella As Range, marca As String, nome As String
    If SolaLettura("Annulla prenotazione") Then Exit Function

    Set wsEl = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    If Not RigaCorrisponde(riga, cognome, d, ora) Then
        MsgBox "L'elenco e' cambiato nel frattempo: ripeti la ricerca.", vbExclamation, "Annulla prenotazione"
        Exit Function
    End If
    If d < Date Then
        MsgBox "L'esame del " & Format$(d, "dd/mm/yyyy") & " e' gia' passato: la prenotazione non si annulla.", vbExclamation, "Annulla prenotazione"
        Exit Function
    End If
    marca = TestoPulito(wsEl.Cells(riga, 1).Value)
    nome = TestoPulito(wsEl.Cells(riga, 4).Value)
    If MsgBox("Annullo la prenotazione di " & cognome & " " & nome & vbLf & _
              "per " & Format$(d, "dddd dd/mm/yyyy") & " ore " & Format$(ora, "hh:mm") & "?" & vbLf & vbLf & _
              "La riga viene eliminata dall'elenco e il cognome tolto dal Calendario.", _
              vbExclamation + vbYesNo + vbDefaultButton2, "Annulla prenotazione") = vbNo Then Exit Function

    On Error GoTo Errore
    Set cella = TrovaCellaCalendario(cognome, d, ora)
    If Not cella Is Nothing Then cella.ClearContents
    wsEl.Rows(riga).Delete
    ScriviRegistroOperazioni "Annullata", marca, d, ora, 0, 0
    AnnullaPrenotazione = True
    ThisWorkbook.Save
    If cella Is Nothing Then
        MsgBox "Prenotazione annullata." & vbLf & "Nel Calendario pero' non ho trovato " & cognome & _
               " in quel turno: controlla a mano.", vbExclamation, "Annulla prenotazione"
    Else
        Notifica "Annullata la prenotazione di " & cognome & " " & nome & "  -  " & Format$(d, "ddd dd/mm/yyyy") & " ore " & Format$(ora, "hh:mm")
    End If
    Exit Function
Errore:
    MsgBox "Errore durante l'annullamento: " & Err.Description & vbLf & _
           IIf(AnnullaPrenotazione, "La prenotazione e' stata annullata ma il file non e' stato salvato.", _
               "Controlla elenco e Calendario prima di riprovare."), vbCritical, "Annulla prenotazione"
End Function

Public Function SpostaPrenotazione(ByVal riga As Long, ByVal cognome As String, ByVal d As Date, ByVal ora As Double, _
                                   ByVal rigaNuovoTurno As Long) As Boolean
    Dim wsEl As Worksheet, wsCal As Worksheet, vecchia As Range, nuovaData As Date, nuovaOra As Double
    Dim col As Long, marca As String, nome As String, bloccoProve As String, avvisoProve As String
    Dim bloccoPratica As String, dataPraticaRiga As Date
    If SolaLettura("Sposta prenotazione") Then Exit Function

    Set wsEl = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    Set wsCal = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    If Not RigaCorrisponde(riga, cognome, d, ora) Then
        MsgBox "L'elenco e' cambiato nel frattempo: ripeti la ricerca.", vbExclamation, "Sposta prenotazione"
        Exit Function
    End If
    If d < Date Then
        MsgBox "L'esame del " & Format$(d, "dd/mm/yyyy") & " e' gia' passato: la prenotazione non si sposta.", vbExclamation, "Sposta prenotazione"
        Exit Function
    End If
    If Not RigaTurno(rigaNuovoTurno) Then
        MsgBox "Scegli la nuova seduta e il turno.", vbExclamation, "Sposta prenotazione"
        Exit Function
    End If
    nuovaData = Int(CDbl(wsCal.Cells(rigaNuovoTurno, GP_COL_DATA).Value))
    nuovaOra = OraDi(wsCal.Cells(rigaNuovoTurno, GP_COL_ORA).Value2)
    If nuovaData < Date Then
        MsgBox "La nuova seduta e' gia' passata.", vbExclamation, "Sposta prenotazione"
        Exit Function
    End If
    If nuovaData = d And Abs(nuovaOra - ora) < 0.0003 Then
        MsgBox "La prenotazione e' gia' in questo turno.", vbInformation, "Sposta prenotazione"
        Exit Function
    End If
    nome = TestoPulito(wsEl.Cells(riga, 4).Value)
    marca = TestoPulito(wsEl.Cells(riga, 1).Value)
    If nuovaData <> d Then
        If AltraPrenotazioneStessaData(riga, cognome, nome, nuovaData) Then
            MsgBox cognome & " " & nome & " ha gia' un'altra prenotazione il " & Format$(nuovaData, "dd/mm/yyyy") & ".", _
                   vbExclamation, "Sposta prenotazione"
            Exit Function
        End If
    End If
    dataPraticaRiga = 0
    If VarType(wsEl.Cells(riga, GP_COL_EL_PRATICA).Value) = vbDate Then dataPraticaRiga = wsEl.Cells(riga, GP_COL_EL_PRATICA).Value
    ControllaProve cognome, nome, nuovaData, riga, dataPraticaRiga, bloccoProve, bloccoPratica, avvisoProve
    If Len(bloccoPratica) > 0 Then
        MsgBox "Non posso spostare la prenotazione di " & cognome & " " & nome & ":" & vbLf & vbLf & bloccoPratica, vbExclamation, "Sposta prenotazione"
        Exit Function
    End If
    If Len(bloccoProve) > 0 Then
        If Not ConfermaNonostanteIntervallo(cognome, nome, nuovaData, bloccoProve, "Sposta prenotazione") Then Exit Function
    End If
    If Len(avvisoProve) > 0 Then
        If MsgBox(avvisoProve & vbLf & vbLf & "Sposto comunque?", vbExclamation + vbYesNo + vbDefaultButton2, "Sposta prenotazione") = vbNo Then Exit Function
    End If
    col = PrimaPostazioneLibera(rigaNuovoTurno)
    If col = 0 Then
        MsgBox "Il turno scelto e' completo.", vbExclamation, "Sposta prenotazione"
        Exit Function
    End If
    If MsgBox("Sposto la prenotazione di " & cognome & " " & nome & vbLf & vbLf & _
              "da:  " & Format$(d, "dddd dd/mm/yyyy") & " ore " & Format$(ora, "hh:mm") & vbLf & _
              "a:    " & Format$(nuovaData, "dddd dd/mm/yyyy") & " ore " & Format$(nuovaOra, "hh:mm") & _
              ", postazione " & (col - GP_COL_P1 + 1) & "?", vbQuestion + vbYesNo, "Sposta prenotazione") = vbNo Then Exit Function

    On Error GoTo Errore
    Set vecchia = TrovaCellaCalendario(cognome, d, ora)     ' prima di scrivere quella nuova
    wsCal.Cells(rigaNuovoTurno, col).Value = cognome
    If Not vecchia Is Nothing Then vecchia.ClearContents
    wsEl.Cells(riga, 7).Value = nuovaData
    wsEl.Cells(riga, 8).Value = nuovaOra
    wsEl.Cells(riga, 7).NumberFormat = "dd/mm/yyyy"
    wsEl.Cells(riga, 8).NumberFormat = "hh:mm"
    ScriviRegistroOperazioni "Spostata", marca, d, ora, nuovaData, nuovaOra
    SpostaPrenotazione = True
    ThisWorkbook.Save
    If vecchia Is Nothing Then
        MsgBox "Prenotazione spostata." & vbLf & "Nel Calendario pero' non ho trovato " & cognome & _
               " nel turno di prima: controlla a mano che non sia rimasto scritto.", vbExclamation, "Sposta prenotazione"
    Else
        Notifica "Spostato " & cognome & " " & nome & " a " & Format$(nuovaData, "ddd dd/mm/yyyy") & " ore " & Format$(nuovaOra, "hh:mm")
    End If
    Exit Function
Errore:
    MsgBox "Errore durante lo spostamento: " & Err.Description & vbLf & _
           "Controlla elenco e Calendario prima di riprovare.", vbCritical, "Sposta prenotazione"
End Function

' ============================== Registro ==============================

Public Sub ScriviRegistroOperazioni(ByVal operazione As String, ByVal marca As String, _
                                     ByVal d1 As Date, ByVal o1 As Double, ByVal d2 As Date, ByVal o2 As Double)
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_REG)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = GP_FOGLIO_REG
        ws.Range("A1:F1").Value = Array("Data e ora", "Operatore", "Operazione", "Marca operativa", "Esame prima", "Esame dopo")
        ws.Range("A1:F1").Font.Bold = True
        ws.Columns("A:F").ColumnWidth = 20
        ThisWorkbook.Worksheets(GP_FOGLIO_CAL).Activate
    End If
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = Now: ws.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Cells(r, 2).Value = Application.UserName
    ws.Cells(r, 3).Value = operazione
    ws.Cells(r, 4).NumberFormat = "@": ws.Cells(r, 4).Value = marca
    ws.Range(ws.Cells(r, 5), ws.Cells(r, 6)).NumberFormat = "@"   ' testo: Excel non deve scambiare giorno e mese
    ws.Cells(r, 5).Value = Format$(d1, "dd/mm/yyyy") & " " & Format$(o1, "hh:mm")
    If d2 > 0 Then ws.Cells(r, 6).Value = Format$(d2, "dd/mm/yyyy") & " " & Format$(o2, "hh:mm")
End Sub

' ============================== Utilita' ==============================

Public Function TestoPulito(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    TestoPulito = UCase$(Application.WorksheetFunction.Trim(CStr(v)))
End Function

Public Function TestoGrezzo(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    TestoGrezzo = Trim$(CStr(v))
End Function

Public Function OraDi(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNumeric(v) And Len(Trim$(CStr(v))) > 0 Then OraDi = CDbl(v) - Int(CDbl(v))
End Function

Private Function SoloCifreGP(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then SoloCifreGP = SoloCifreGP & ch
    Next i
End Function
