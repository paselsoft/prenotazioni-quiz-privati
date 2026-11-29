Attribute VB_Name = "modNascondiMaschera"
Option Explicit

' ============================================================================
' Da eseguire UNA VOLTA, poi rimuovere il modulo.
'   - elimina il vecchio pulsante "Prenota Candidato" dal Calendario
'   - sposta a sinistra gli altri pulsanti per chiudere lo spazio vuoto
'   - nasconde il foglio "Maschera"
' La Maschera NON va eliminata: il modulo "Nuova prenotazione" la usa,
' nascosta, per passare i dati all'archiviazione con i controlli di sempre.
' ============================================================================

Public Sub NascondiMascheraERimuoviPulsante()
    Dim ws As Worksheet, i As Long, azione As String, vecchio As Shape, sinistra As Single, passo As Single
    Dim s As Shape, fatto As String

    If MsgBox("Tolgo il pulsante ""Prenota Candidato"" e nascondo il foglio ""Maschera""?", _
              vbQuestion + vbYesNo, "Nascondi Maschera") = vbNo Then Exit Sub

    Set ws = ThisWorkbook.Worksheets("Calendario")

    ' --- pulsante "Prenota Candidato" ---
    For i = ws.Shapes.Count To 1 Step -1
        azione = ""
        On Error Resume Next
        azione = ws.Shapes(i).OnAction
        On Error GoTo 0
        If InStr(1, azione, "inserisciCandidato", vbTextCompare) > 0 Then Set vecchio = ws.Shapes(i)
    Next i
    If Not vecchio Is Nothing Then
        sinistra = vecchio.Left
        passo = vecchio.Width + 15
        vecchio.Delete
        fatto = fatto & "- pulsante ""Prenota Candidato"" eliminato" & vbLf
        ' sposta a sinistra i pulsanti che stavano alla sua destra, sulla stessa fascia
        For Each s In ws.Shapes
            If s.Top < ws.Range("A4").Top And s.Left > sinistra Then s.Left = s.Left - passo
        Next s
    End If

    ' --- foglio Maschera ---
    ws.Activate
    ThisWorkbook.Worksheets("Maschera").Visible = xlSheetHidden
    fatto = fatto & "- foglio ""Maschera"" nascosto" & vbLf

    ThisWorkbook.Save
    MsgBox "Fatto:" & vbLf & fatto & vbLf & _
           "Ora rimuovi i moduli modNascondiMaschera e modPrenotaCandidato.", vbInformation, "Nascondi Maschera"
End Sub
