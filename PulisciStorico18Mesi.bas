Attribute VB_Name = "modPuliziaStorico"
Option Explicit

' ============================================================================
' PULIZIA STORICO - conservazione dei dati personali per 18 mesi
'
' Cosa fa:
'  1. Elenco Candidati: elimina le prenotazioni con DATA ESAME piu' vecchia di
'     18 mesi. Se la data esame manca, usa la Data Prenotazione (solo se e' una
'     data vera, non una formula). Le righe senza nessuna data utilizzabile
'     non vengono toccate: diventano ROSSE per il controllo a mano.
'  2. Calendario: nelle sedute piu' vecchie di 18 mesi cancella i COGNOMI dei
'     candidati (lascia struttura, date e formule).
'  3. Registro operazioni: toglie le righe di annullamenti/spostamenti piu'
'     vecchie di 18 mesi.
'  4. Prima di tutto mostra un riepilogo e chiede conferma; propone una copia
'     di sicurezza; alla fine scrive una riga nel foglio "Registro pulizie"
'     (solo conteggi, nessun dato personale).
' Da eseguire una volta al mese.
' ============================================================================

Private Const FOGLIO_ELENCO As String = "Elenco Candidati"
Private Const FOGLIO_CALENDARIO As String = "Calendario"
Private Const FOGLIO_REGISTRO As String = "Registro pulizie"

Public Sub PulisciStorico()
    Dim wsEl As Worksheet, wsCal As Worksheet
    Dim soglia As Date, r As Long, c As Long, ultEl As Long, ultCal As Long
    Dim daEliminare As Long, daVerificare As Long, nomiCalendario As Long, sedute As Long
    Dim elimina() As Boolean, verifica() As Boolean, dataRif As Variant
    Dim risposta As VbMsgBoxResult, copia As String
    Dim blocco As Range, nAree As Long, ultimaSedutaContata As Variant, righeRegistroOp As Long, mesi As Long
    If SolaLettura("Pulizia mensile") Then Exit Sub

    Set wsEl = ThisWorkbook.Worksheets(FOGLIO_ELENCO)
    Set wsCal = ThisWorkbook.Worksheets(FOGLIO_CALENDARIO)
    mesi = MesiConservazione()                        ' dal foglio Impostazioni (predefinito 18)
    soglia = DateAdd("m", -mesi, Date)

    ' ---------- 1. Analisi (non modifica niente) ----------
    ultEl = UltimaRigaUsata(wsEl)
    ReDim elimina(1 To ultEl): ReDim verifica(1 To ultEl)
    For r = 2 To ultEl
        If Application.WorksheetFunction.CountA(wsEl.Range(wsEl.Cells(r, 1), wsEl.Cells(r, 8))) > 0 Then
            dataRif = DataDiRiferimento(wsEl, r)
            If IsEmpty(dataRif) Then
                verifica(r) = True: daVerificare = daVerificare + 1
            ElseIf dataRif < soglia Then
                elimina(r) = True: daEliminare = daEliminare + 1
            End If
        End If
    Next r

    ultCal = wsCal.Cells(wsCal.Rows.Count, 6).End(xlUp).Row
    For r = 8 To ultCal
        If RigaSedutaVecchia(wsCal, r, soglia) Then
            If ultimaSedutaContata <> wsCal.Cells(r, 4).Value Then
                sedute = sedute + 1: ultimaSedutaContata = wsCal.Cells(r, 4).Value
            End If
            For c = 7 To 10
                If Len(Trim$(CStr(wsCal.Cells(r, c).Value))) > 0 Then nomiCalendario = nomiCalendario + 1
            Next c
        End If
    Next r

    If daEliminare = 0 And nomiCalendario = 0 Then
        MsgBox "Niente da eliminare: non ci sono dati piu' vecchi del " & Format$(soglia, "dd/mm/yyyy") & "." & _
               IIf(daVerificare > 0, vbLf & daVerificare & " righe senza data restano da verificare.", ""), vbInformation, "Pulizia storico"
        Exit Sub
    End If

    risposta = MsgBox("Conservazione: " & mesi & " mesi. Soglia: esami prima del " & Format$(soglia, "dd/mm/yyyy") & vbLf & vbLf & _
        "ELENCO CANDIDATI" & vbLf & _
        "  - prenotazioni da ELIMINARE: " & Format$(daEliminare, "#,##0") & vbLf & _
        "  - righe senza data, da verificare a mano (in rosso): " & daVerificare & vbLf & vbLf & _
        "CALENDARIO" & vbLf & _
        "  - cognomi da cancellare: " & Format$(nomiCalendario, "#,##0") & " in " & sedute & " sedute" & vbLf & _
        "    (date e orari restano)" & vbLf & vbLf & _
        "L'operazione NON si puo' annullare. Procedo?", vbExclamation + vbYesNo + vbDefaultButton2, "Pulizia storico")
    If risposta = vbNo Then Exit Sub

    ' ---------- 2. Copia di sicurezza (facoltativa) ----------
    If MsgBox("Salvo prima una copia di sicurezza del file nella stessa cartella?" & vbLf & vbLf & _
              "Attenzione: la copia contiene ancora i dati vecchi. Dopo aver controllato " & _
              "che la pulizia sia andata bene, va CANCELLATA.", vbQuestion + vbYesNo, "Copia di sicurezza") = vbYes Then
        copia = ThisWorkbook.Path & Application.PathSeparator & "COPIA_PRIMA_DELLA_PULIZIA_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".xlsm"
        ThisWorkbook.SaveCopyAs copia
    End If

    ' ---------- 3. Esecuzione ----------
    On Error GoTo Errore
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    If wsEl.FilterMode Then wsEl.ShowAllData

    ' righe da verificare in rosso
    For r = 2 To ultEl
        If verifica(r) Then wsEl.Range(wsEl.Cells(r, 1), wsEl.Cells(r, 8)).Interior.Color = RGB(255, 180, 180)
    Next r

    ' eliminazione dal basso verso l'alto, a blocchi (piu' veloce)
    For r = ultEl To 2 Step -1
        If elimina(r) Then
            If blocco Is Nothing Then Set blocco = wsEl.Rows(r) Else Set blocco = Union(blocco, wsEl.Rows(r))
            nAree = nAree + 1
            If nAree >= 200 Then blocco.Delete: Set blocco = Nothing: nAree = 0
        End If
    Next r
    If Not blocco Is Nothing Then blocco.Delete

    ' cognomi nel Calendario
    For r = 8 To ultCal
        If RigaSedutaVecchia(wsCal, r, soglia) Then
            For c = 7 To 10
                If Len(Trim$(CStr(wsCal.Cells(r, c).Value))) > 0 Then wsCal.Cells(r, c).ClearContents
            Next c
        End If
    Next r

    righeRegistroOp = PulisciRegistroOperazioni(soglia)
    ScriviRegistro soglia, daEliminare, nomiCalendario, daVerificare

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    ThisWorkbook.Save

    MsgBox "Pulizia completata." & vbLf & _
           "Prenotazioni eliminate: " & Format$(daEliminare, "#,##0") & vbLf & _
           "Cognomi cancellati dal Calendario: " & Format$(nomiCalendario, "#,##0") & vbLf & _
           IIf(righeRegistroOp > 0, "Righe vecchie tolte dal Registro operazioni: " & righeRegistroOp & vbLf, "") & _
           IIf(daVerificare > 0, "Righe da verificare (in rosso): " & daVerificare & vbLf, "") & _
           IIf(Len(copia) > 0, vbLf & "Copia di sicurezza: " & copia & vbLf & "Ricordati di cancellarla dopo il controllo.", ""), _
           vbInformation, "Pulizia storico"
    Exit Sub

Errore:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Errore durante la pulizia: " & Err.Description & vbLf & vbLf & _
           "Il file NON e' stato salvato. Chiudilo senza salvare e riaprilo" & _
           IIf(Len(copia) > 0, ", oppure usa la copia di sicurezza:" & vbLf & copia, "."), vbCritical, "Pulizia storico"
End Sub

' Data esame (colonna G); se manca, Data Prenotazione (colonna B) purche' sia un valore e non una formula.
Private Function DataDiRiferimento(ws As Worksheet, ByVal r As Long) As Variant
    If IsDate(ws.Cells(r, 7).Value) And Not ws.Cells(r, 7).HasFormula And VarType(ws.Cells(r, 7).Value) = vbDate Then
        DataDiRiferimento = CDate(ws.Cells(r, 7).Value)
    ElseIf VarType(ws.Cells(r, 2).Value) = vbDate And Not ws.Cells(r, 2).HasFormula Then
        DataDiRiferimento = CDate(ws.Cells(r, 2).Value)
    Else
        DataDiRiferimento = Empty
    End If
End Function

' Vero se la riga e' un turno (ora in F) di una seduta (data in D) precedente alla soglia.
Private Function RigaSedutaVecchia(ws As Worksheet, ByVal r As Long, ByVal soglia As Date) As Boolean
    If VarType(ws.Cells(r, 4).Value) = vbDate And IsNumeric(ws.Cells(r, 6).Value2) _
       And Len(Trim$(CStr(ws.Cells(r, 6).Value2))) > 0 Then
        RigaSedutaVecchia = (CDate(ws.Cells(r, 4).Value) < soglia)
    End If
End Function

' Toglie dal foglio "Registro operazioni" (annullamenti e spostamenti) le righe piu' vecchie della soglia.
Private Function PulisciRegistroOperazioni(ByVal soglia As Date) As Long
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Registro operazioni")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    For r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        If VarType(ws.Cells(r, 1).Value) = vbDate Then
            If ws.Cells(r, 1).Value < soglia Then ws.Rows(r).Delete: PulisciRegistroOperazioni = PulisciRegistroOperazioni + 1
        End If
    Next r
End Function

Private Function UltimaRigaUsata(ws As Worksheet) As Long
    Dim f As Range
    Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then UltimaRigaUsata = 1 Else UltimaRigaUsata = f.Row
End Function

Private Sub ScriviRegistro(ByVal soglia As Date, ByVal righe As Long, ByVal nomi As Long, ByVal daVerificare As Long)
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_REGISTRO)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = FOGLIO_REGISTRO
        ws.Range("A1:F1").Value = Array("Data e ora", "Operatore", "Soglia (esami prima del)", _
                                        "Prenotazioni eliminate", "Cognomi cancellati dal Calendario", "Righe da verificare")
        ws.Range("A1:F1").Font.Bold = True
        ws.Columns("A:F").ColumnWidth = 22
    End If
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = Now: ws.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Cells(r, 2).Value = Application.UserName
    ws.Cells(r, 3).Value = soglia: ws.Cells(r, 3).NumberFormat = "dd/mm/yyyy"
    ws.Cells(r, 4).Value = righe
    ws.Cells(r, 5).Value = nomi
    ws.Cells(r, 6).Value = daVerificare
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 6)).HorizontalAlignment = xlCenter
End Sub
