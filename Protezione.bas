Attribute VB_Name = "modProtezione"
Option Explicit

' ============================================================================
' PROTEZIONE DEI FOGLI DAGLI ERRORI (senza password)
' I fogli si possono guardare, selezionare e filtrare, ma non modificare a
' mano: le modifiche passano dalle macro (pulsanti e finestre), che restano
' libere di scrivere grazie a UserInterfaceOnly. Excel non salva questa
' opzione, quindi ProteggiFogli si riapplica a ogni apertura del file
' (Workbook_Open in Questa_cartella_di_lavoro).
' Nel foglio Impostazioni resta modificabile solo la colonna B (Valore).
'   ProteggiFogli       -> automatico all'apertura (se "Proteggi i fogli" = SI)
'   SbloccaFogli        -> Alt+F8: sblocca tutto per una correzione a mano
'   ProteggiFogliOra    -> Alt+F8: riprotegge subito
'   ConfiguraProtezione -> (una volta sola) aggiunge "Proteggi i fogli" alle Impostazioni
' ============================================================================

Private Const IMP_PROTEZIONE As String = "Proteggi i fogli"

Private Function FogliDaProteggere() As Variant
    FogliDaProteggere = Array("Home", "Calendario", "Elenco Candidati", "Registro operazioni", "Registro pulizie", _
                              "Impostazioni", "Maschera", "Verifica")
End Function

Public Function ProtezioneAttiva() As Boolean
    ProtezioneAttiva = (UCase$(Left$(Impostazione(IMP_PROTEZIONE, "SI"), 1)) <> "N")
End Function

Public Sub ProteggiFogli()
    Dim n As Variant, ws As Worksheet
    For Each n In FogliDaProteggere()
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(n))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If ProtezioneAttiva() Then RiproteggiFoglio ws Else SbloccaFoglio ws
        End If
    Next n
End Sub

Public Sub ProteggiFogliOra()
    ProteggiFogli
    If ProtezioneAttiva() Then
        MsgBox "Fogli protetti: si modificano solo dai pulsanti e dalle finestre." & vbLf & _
               "Nelle Impostazioni resta modificabile la colonna B.", vbInformation, "Protezione"
    Else
        MsgBox "La protezione e' disattivata nelle Impostazioni (""" & IMP_PROTEZIONE & """ = NO).", vbInformation, "Protezione"
    End If
End Sub

Public Sub SbloccaFogli()
    Dim n As Variant, ws As Worksheet
    For Each n In FogliDaProteggere()
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(n))
        On Error GoTo 0
        If Not ws Is Nothing Then SbloccaFoglio ws
    Next n
    MsgBox "Fogli sbloccati: ora si possono modificare a mano." & vbLf & _
           "La protezione torna alla prossima apertura del file, oppure subito con Alt+F8 > ProteggiFogliOra.", vbExclamation, "Protezione"
End Sub

Public Sub SbloccaFoglio(ws As Worksheet)
    On Error Resume Next
    ws.Unprotect Password:=""
End Sub

' Protegge il foglio (se la protezione e' attiva) lasciando libere le macro
Public Sub RiproteggiFoglio(ws As Worksheet)
    Dim ult As Long
    If Not ProtezioneAttiva() Then Exit Sub
    On Error Resume Next
    ws.Unprotect Password:=""
    If ws.Name = "Impostazioni" Then
        ws.Cells.Locked = True
        ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If ult >= 5 Then ws.Range("B5:B" & ult).Locked = False
    End If
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True, _
               AllowFormattingColumns:=True, AllowFormattingRows:=True, AllowFiltering:=(ws.Name = "Elenco Candidati")
    ws.EnableSelection = xlNoRestrictions
    If ws.Name = "Elenco Candidati" Then ws.EnableAutoFilter = True
End Sub

Public Sub ConfiguraProtezione()
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Impostazioni")
    On Error GoTo 0
    If ws Is Nothing Then MsgBox "Manca il foglio Impostazioni.", vbExclamation, "Protezione": Exit Sub
    SbloccaFoglio ws
    If ws.Columns(1).Find(What:=IMP_PROTEZIONE, LookIn:=xlValues, LookAt:=xlWhole) Is Nothing Then
        r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        ws.Cells(r, 1).Value = IMP_PROTEZIONE
        ws.Cells(r, 2).NumberFormat = "@"
        ws.Cells(r, 2).Value = "SI"
        ws.Cells(r, 3).Value = "SI = i fogli si modificano solo dai pulsanti e dalle finestre (protezione senza password). NO = fogli liberi."
        With ws.Cells(r, 2)
            .HorizontalAlignment = xlCenter
            .Interior.Color = RGB(255, 255, 204)
            .Borders.LineStyle = xlContinuous
            .Validation.Delete
            .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="SI,NO"
        End With
    End If
    ProteggiFogli
    ThisWorkbook.Save
    MsgBox "Protezione configurata e attivata." & vbLf & vbLf & _
           "Per una correzione a mano: Alt+F8 > SbloccaFogli (la protezione torna alla riapertura del file)." & vbLf & _
           "Per disattivarla del tutto: Impostazioni > ""Proteggi i fogli"" = NO.", vbInformation, "Protezione"
End Sub
