Attribute VB_Name = "modRimuoviAutoscuole"
Option Explicit

' ============================================================================
' Da eseguire UNA VOLTA, poi rimuovere il modulo.
' Elimina la funzione "sedute autoscuole", mai usata:
'   - fogli MascheraAutoscuole, Esami Autoscuole, Autoscuole
'   - pulsante "Prenota Autoscuola" nel Calendario
'   - menu a tendina (convalida "Autoscuole") sulle postazioni del Calendario
'   - nomi definiti "Autoscuole" ed "Esami" (quest'ultimo puntava a un file esterno)
'   - collegamenti a file esterni non piu' raggiungibili
' Le macro delle autoscuole (Seduta_Autoscuola, ArchiviaSeduta) stanno nel
' Modulo5, che va rimosso a mano (vedi istruzioni).
' ============================================================================

Public Sub RimuoviFunzioniAutoscuole()
    Dim fogli As Variant, f As Variant, nomi As Variant, n As Variant
    Dim ws As Worksheet, i As Long, ult As Long, azione As String, fatto As String
    Dim collegamenti As Variant

    If MsgBox("Elimino la funzione autoscuole (3 fogli, pulsante ""Prenota Autoscuola""," & vbLf & _
              "menu a tendina delle postazioni, nomi e collegamenti esterni)?" & vbLf & vbLf & _
              "L'operazione non si puo' annullare: fai prima una copia del file.", _
              vbExclamation + vbYesNo + vbDefaultButton2, "Rimuovi autoscuole") = vbNo Then Exit Sub

    ' --- Fogli ---
    fogli = Array("MascheraAutoscuole", "Esami Autoscuole", "Autoscuole")
    Application.DisplayAlerts = False
    For Each f In fogli
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(f))
        On Error GoTo 0
        If Not ws Is Nothing Then ws.Delete: fatto = fatto & "- foglio """ & f & """" & vbLf
    Next f
    Application.DisplayAlerts = True

    ' --- Nomi definiti ---
    nomi = Array("Autoscuole", "Esami")
    For Each n In nomi
        On Error Resume Next
        ThisWorkbook.Names(CStr(n)).Delete
        If Err.Number = 0 Then fatto = fatto & "- nome definito """ & n & """" & vbLf
        Err.Clear
        On Error GoTo 0
    Next n

    ' --- Calendario: pulsante e convalida ---
    Set ws = ThisWorkbook.Worksheets("Calendario")
    For i = ws.Shapes.Count To 1 Step -1
        azione = ""
        On Error Resume Next
        azione = ws.Shapes(i).OnAction
        On Error GoTo 0
        If InStr(1, azione, "Seduta_Autoscuola", vbTextCompare) > 0 Then
            ws.Shapes(i).Delete
            fatto = fatto & "- pulsante ""Prenota Autoscuola""" & vbLf
        End If
    Next i
    ult = ws.Cells(ws.Rows.Count, 6).End(xlUp).Row
    ws.Range("G8:P" & ult).Validation.Delete
    fatto = fatto & "- menu a tendina sulle postazioni del Calendario" & vbLf

    ' --- Collegamenti esterni ---
    collegamenti = ThisWorkbook.LinkSources(xlExcelLinks)
    If Not IsEmpty(collegamenti) Then
        For i = LBound(collegamenti) To UBound(collegamenti)
            On Error Resume Next
            ThisWorkbook.BreakLink Name:=collegamenti(i), Type:=xlLinkTypeExcelLinks
            On Error GoTo 0
        Next i
        fatto = fatto & "- collegamenti a file esterni" & vbLf
    End If

    ThisWorkbook.Save
    MsgBox "Fatto. Eliminati:" & vbLf & fatto & vbLf & _
           "Ora rimuovi questo modulo (modRimuoviAutoscuole).", vbInformation, "Rimuovi autoscuole"
End Sub
