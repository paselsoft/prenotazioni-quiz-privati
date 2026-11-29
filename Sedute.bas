Attribute VB_Name = "modSedute"
Option Explicit

' ============================================================================
' APERTURA DI PIU' SEDUTE INSIEME E GIORNI DI CHIUSURA
'   ScegliNuoveSedute -> pulsante "Nuove sedute" della Home: una sola seduta
'                        oppure tutte le sedute fino a una data
'   ApriPiuSedute     -> apre tutti i martedi' e venerdi' fino alla data scelta,
'                        saltando festivita' e giorni di chiusura
'   EliminaSeduteDal  -> (Alt+F8) elimina tutte le sedute da una data in poi, se sono vuote
'   Festivita d       -> nome della festivita' o del giorno di chiusura ("" se non lo e')
' Festivita' nazionali calcolate da sole (anche Pasquetta); gli altri giorni
' di chiusura (patrono, ponti) si scrivono nel foglio Impostazioni.
' Richiede modGestionePrenotazioni e modImpostazioni.
' ============================================================================

Public Sub ScegliNuoveSedute()
    If SolaLettura("Nuove sedute") Then Exit Sub
    Select Case MsgBox("Vuoi aprire piu' sedute insieme, fino a una data?" & vbLf & vbLf & _
                       "Si' = tutti i martedi' e venerdi' fino alla data che scegli (salta festivita' e giorni di chiusura)" & vbLf & _
                       "No = una sola seduta", vbQuestion + vbYesNoCancel, "Nuove sedute")
        Case vbYes: ApriPiuSedute
        Case vbNo: NuovaSeduta
    End Select
End Sub

Public Sub ApriPiuSedute()
    Const TITOLO As String = "Apri piu' sedute"
    Dim ws As Worksheet, ultTurno As Long, ultData As Date, proposta As Date, risposta As String, fine As Date
    Dim d As Date, festa As String, elencoDate As New Collection, saltate As String, nSaltate As Long, elenco As String
    Dim posti As Long, x As Variant, aperte As Long, i As Long
    If SolaLettura(TITOLO) Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    ultTurno = ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row
    If Not RigaTurno(ultTurno) Then
        MsgBox "Non trovo l'ultima seduta in fondo al Calendario.", vbCritical, TITOLO: Exit Sub
    End If
    ultData = Int(CDbl(ws.Cells(ultTurno, GP_COL_DATA).Value))

    ' proposta: fine del mese successivo a quello dell'ultima seduta
    proposta = DateSerial(Year(ultData), Month(ultData) + 2, 0)
    risposta = InputBox("Ultima seduta nel Calendario: " & Format$(ultData, "dddd dd/mm/yyyy") & vbLf & vbLf & _
                        "Apro tutti i martedi' e venerdi' successivi fino al (gg/mm/aaaa):", TITOLO, Format$(proposta, "dd/mm/yyyy"))
    If Len(Trim$(risposta)) = 0 Then Exit Sub
    If Not IsDate(risposta) Then MsgBox "Data non valida.", vbExclamation, TITOLO: Exit Sub
    fine = Int(CDate(risposta))
    If fine <= ultData Then
        MsgBox "La data deve essere dopo l'ultima seduta (" & Format$(ultData, "dd/mm/yyyy") & ").", vbExclamation, TITOLO: Exit Sub
    End If
    If fine > ultData + 366 Then
        MsgBox "Si possono aprire al massimo le sedute di un anno alla volta.", vbExclamation, TITOLO: Exit Sub
    End If

    ' martedi' e venerdi' tra l'ultima seduta e la data scelta
    For d = ultData + 1 To fine
        If Weekday(d, vbMonday) = 2 Or Weekday(d, vbMonday) = 5 Then
            festa = Festivita(d)
            If Len(festa) > 0 Then
                nSaltate = nSaltate + 1
                saltate = saltate & "- " & Format$(d, "ddd dd/mm/yyyy") & ": " & festa & vbLf
            Else
                elencoDate.Add d
            End If
        End If
    Next d
    If elencoDate.Count = 0 Then
        MsgBox "Fino al " & Format$(fine, "dd/mm/yyyy") & " non ci sono martedi' o venerdi' da aprire." & _
               IIf(nSaltate > 0, vbLf & vbLf & "Saltati per chiusura:" & vbLf & saltate, ""), vbInformation, TITOLO
        Exit Sub
    End If

    posti = ChiediPosti(TITOLO)
    If posti = 0 Then Exit Sub

    For Each x In elencoDate
        i = i + 1
        If i <= 20 Then elenco = elenco & "- " & Format$(x, "ddd dd/mm/yyyy") & vbLf
    Next x
    If elencoDate.Count > 20 Then elenco = elenco & "... e altre " & (elencoDate.Count - 20) & vbLf
    If MsgBox("Apro " & elencoDate.Count & IIf(elencoDate.Count = 1, " seduta", " sedute") & " con " & posti & " posti per turno:" & vbLf & vbLf & elenco & _
              IIf(nSaltate > 0, vbLf & "Saltate per chiusura:" & vbLf & saltate, "") & vbLf & "Confermi?", _
              vbQuestion + vbYesNo, TITOLO) = vbNo Then Exit Sub

    Application.ScreenUpdating = False
    For Each x In elencoDate
        If Not AccodaSeduta(CDate(x), posti) Then Exit For
        aperte = aperte + 1
        Application.StatusBar = "Apertura sedute: " & aperte & " di " & elencoDate.Count
    Next x
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If aperte > 0 Then ThisWorkbook.Save

    If aperte = elencoDate.Count Then
        MsgBox "Aperte " & aperte & IIf(aperte = 1, " seduta", " sedute") & ", fino a " & Format$(elencoDate(elencoDate.Count), "dddd dd/mm/yyyy") & ".", vbInformation, TITOLO
    Else
        MsgBox "Aperte " & aperte & " sedute su " & elencoDate.Count & ": l'apertura si e' fermata per un errore (vedi il messaggio precedente)." & vbLf & _
               "Le sedute aperte sono state salvate; controlla il fondo del Calendario.", vbExclamation, TITOLO
    End If
    ThisWorkbook.Worksheets(GP_FOGLIO_CAL).Activate
    ws.Cells(ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row, 1).Select
End Sub

' Elimina in un colpo tutte le sedute dalla data scelta fino all'ultima del Calendario (Alt+F8 > EliminaSeduteDal).
' Funziona solo se nessuna di quelle sedute ha prenotazioni (nel Calendario o in elenco).
Public Sub EliminaSeduteDal()
    Const TITOLO As String = "Elimina sedute"
    Dim ws As Worksheet, el As Worksheet, ult As Long, r As Long, c As Long, d As Date, ultData As Date
    Dim ultimaPrenotata As Date, proposta As Date, risposta As String, dal As Date, primo As Long
    Dim intestazione As Long, nomi As String, nEl As Long, viste As Object, elenco As String, i As Long, ultEl As Long
    If SolaLettura(TITOLO) Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    Set el = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    ult = ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row
    If Not RigaTurno(ult) Then MsgBox "Non trovo l'ultima seduta in fondo al Calendario.", vbCritical, TITOLO: Exit Sub
    ultData = Int(CDbl(ws.Cells(ult, GP_COL_DATA).Value))

    ' proposta: la prima seduta dopo l'ultima che ha almeno un prenotato
    For r = 7 To ult
        If RigaTurno(r) Then
            If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, GP_COL_P1), ws.Cells(r, GP_COL_PMAX))) > 0 Then
                d = Int(CDbl(ws.Cells(r, GP_COL_DATA).Value))
                If d > ultimaPrenotata Then ultimaPrenotata = d
            End If
        End If
    Next r
    proposta = ultData
    For r = 7 To ult
        If RigaTurno(r) Then
            d = Int(CDbl(ws.Cells(r, GP_COL_DATA).Value))
            If d > ultimaPrenotata And d < proposta Then proposta = d
        End If
    Next r

    risposta = InputBox("Elimino tutte le sedute dalla data che scrivi fino all'ultima del Calendario (" & Format$(ultData, "dd/mm/yyyy") & ")." & vbLf & vbLf & _
                        "Elimina dal (gg/mm/aaaa):", TITOLO, Format$(proposta, "dd/mm/yyyy"))
    If Len(Trim$(risposta)) = 0 Then Exit Sub
    If Not IsDate(risposta) Then MsgBox "Data non valida.", vbExclamation, TITOLO: Exit Sub
    dal = Int(CDate(risposta))
    If dal > ultData Then MsgBox "Dopo il " & Format$(dal, "dd/mm/yyyy") & " non ci sono sedute.", vbInformation, TITOLO: Exit Sub
    If dal <= Date Then MsgBox "Si eliminano solo sedute future.", vbExclamation, TITOLO: Exit Sub

    ' prima riga di turno con data >= dal; da li' in fondo devono esserci solo sedute >= dal
    Set viste = CreateObject("Scripting.Dictionary")
    For r = 7 To ult
        If RigaTurno(r) Then
            d = Int(CDbl(ws.Cells(r, GP_COL_DATA).Value))
            If primo = 0 Then
                If d >= dal Then primo = r
            ElseIf d < dal Then
                MsgBox "Il Calendario non e' in ordine di data dopo il " & Format$(dal, "dd/mm/yyyy") & ": elimina le sedute una alla volta (EliminaSeduta).", vbExclamation, TITOLO
                Exit Sub
            End If
            If primo > 0 Then
                If Not viste.Exists(CLng(d)) Then viste.Add CLng(d), True: elenco = elenco & "- " & Format$(d, "ddd dd/mm/yyyy") & vbLf
                For c = GP_COL_P1 To GP_COL_PMAX
                    If Len(TestoPulito(ws.Cells(r, c).Value)) > 0 Then nomi = nomi & "- " & TestoPulito(ws.Cells(r, c).Value) & " (" & Format$(d, "dd/mm") & ")" & vbLf
                Next c
            End If
        End If
    Next r
    If primo = 0 Then MsgBox "Non trovo sedute dal " & Format$(dal, "dd/mm/yyyy") & ".", vbInformation, TITOLO: Exit Sub

    ultEl = el.Cells(el.Rows.Count, 3).End(xlUp).Row
    For i = 2 To ultEl
        If VarType(el.Cells(i, 7).Value) = vbDate Then
            If Int(CDbl(el.Cells(i, 7).Value)) >= dal Then nEl = nEl + 1
        End If
    Next i
    If Len(nomi) > 0 Or nEl > 0 Then
        MsgBox "Non elimino niente: alcune di queste sedute hanno prenotazioni." & vbLf & vbLf & _
               IIf(Len(nomi) > 0, "Nel Calendario:" & vbLf & Left$(nomi, 600) & vbLf, "") & _
               IIf(nEl > 0, "In Elenco Candidati: " & nEl & " prenotazioni dal " & Format$(dal, "dd/mm/yyyy") & "." & vbLf, "") & vbLf & _
               "Spostale o annullale con ""Cerca"", oppure scegli una data piu' avanti.", vbExclamation, TITOLO
        Exit Sub
    End If

    intestazione = primo
    Do While intestazione > 1 And CStr(ws.Cells(intestazione, 2).Value) <> "Data"
        intestazione = intestazione - 1
    Loop
    If intestazione <= 5 Then MsgBox "La prima seduta in alto non si elimina (contiene le intestazioni del foglio).", vbExclamation, TITOLO: Exit Sub

    If MsgBox("Elimino " & viste.Count & IIf(viste.Count = 1, " seduta", " sedute") & " (righe " & intestazione & "-" & ult & "):" & vbLf & vbLf & _
              Left$(elenco, 900) & vbLf & "L'operazione non si puo' annullare. Confermi?", vbExclamation + vbYesNo + vbDefaultButton2, TITOLO) = vbNo Then Exit Sub

    On Error GoTo Errore
    Application.ScreenUpdating = False
    ' tolgo anche la riga vuota che separava la seduta precedente
    If intestazione > 6 Then
        If Application.WorksheetFunction.CountA(ws.Rows(intestazione - 1)) = 0 Then intestazione = intestazione - 1
    End If
    ws.Rows(intestazione & ":" & ult + 1).Delete
    Application.ScreenUpdating = True
    ThisWorkbook.Save
    MsgBox "Eliminate " & viste.Count & IIf(viste.Count = 1, " seduta", " sedute") & ". Ora il Calendario arriva al " & _
           Format$(Int(CDbl(ws.Cells(ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row, GP_COL_DATA).Value)), "dddd dd/mm/yyyy") & ".", vbInformation, TITOLO
    Exit Sub
Errore:
    Application.ScreenUpdating = True
    MsgBox "Errore durante l'eliminazione: " & Err.Description & vbLf & "Chiudi il file senza salvare e riaprilo.", vbCritical, TITOLO
End Sub

' ---------------------------------------------------------------- festivita' e chiusure
' Nome della festivita' nazionale o del giorno di chiusura scritto nelle Impostazioni; "" se e' un giorno normale
Public Function Festivita(ByVal d As Date) As String
    Dim g As String, p As Variant, t As String, pasquetta As Date
    g = Format$(d, "dd/mm")
    Select Case g
        Case "01/01": Festivita = "Capodanno"
        Case "06/01": Festivita = "Epifania"
        Case "25/04": Festivita = "Festa della Liberazione"
        Case "01/05": Festivita = "Festa del Lavoro"
        Case "02/06": Festivita = "Festa della Repubblica"
        Case "15/08": Festivita = "Ferragosto"
        Case "04/10": If Year(d) >= 2026 Then Festivita = "San Francesco d'Assisi"
        Case "01/11": Festivita = "Ognissanti"
        Case "08/12": Festivita = "Immacolata"
        Case "25/12": Festivita = "Natale"
        Case "26/12": Festivita = "Santo Stefano"
    End Select
    If Len(Festivita) > 0 Then Exit Function

    pasquetta = Pasqua(Year(d)) + 1
    If d = pasquetta Then Festivita = "Lunedi' dell'Angelo": Exit Function

    ' altri giorni di chiusura dalle Impostazioni: gg/mm (ogni anno) o gg/mm/aaaa
    For Each p In Split(Replace(Replace(Impostazione(IMP_GIORNI_CHIUSURA, ""), ",", ";"), " ", ""), ";")
        t = CStr(p)
        If Len(t) = 5 Then
            If t = g Then Festivita = "indicato nelle Impostazioni": Exit Function
        ElseIf Len(t) >= 8 Then
            If t = Format$(d, "dd/mm/yyyy") Or t = Format$(d, "d/m/yyyy") Then Festivita = "indicato nelle Impostazioni": Exit Function
        End If
    Next p
End Function

' Domenica di Pasqua (calendario gregoriano, algoritmo di Meeus)
Private Function Pasqua(ByVal anno As Long) As Date
    Dim a As Long, b As Long, c As Long, d As Long, e As Long, f As Long, g As Long
    Dim h As Long, i As Long, k As Long, l As Long, m As Long, mese As Long, giorno As Long
    a = anno Mod 19
    b = anno \ 100: c = anno Mod 100
    d = b \ 4: e = b Mod 4
    f = (b + 8) \ 25
    g = (b - f + 1) \ 3
    h = (19 * a + b - d - g + 15) Mod 30
    i = c \ 4: k = c Mod 4
    l = (32 + 2 * e + 2 * i - h - k) Mod 7
    m = (a + 11 * h + 22 * l) \ 451
    mese = (h + l - 7 * m + 114) \ 31
    giorno = ((h + l - 7 * m + 114) Mod 31) + 1
    Pasqua = DateSerial(anno, mese, giorno)
End Function
