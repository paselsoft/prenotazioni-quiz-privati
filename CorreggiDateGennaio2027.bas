Attribute VB_Name = "modCorrezioneGen2027"
Option Explicit

' Corregge in "Elenco Candidati" le prenotazioni registrate con data esame 08/01/2027
' cercando cognome + ora nel Calendario (sedute di gennaio 2027, colonna D gia' corretta).
' Prima mostra un riepilogo e chiede conferma; le celle corrette diventano GIALLE,
' i casi da verificare a mano diventano ROSSI. Fare una copia del file prima di lanciarla.

Public Sub CorreggiDateGennaio2027()
    Const DATA_ERRATA As Date = #1/8/2027#
    Const DATA_FINE As Date = #1/31/2027#
    Dim wsEl As Worksheet, wsCal As Worksheet
    Dim r As Long, rc As Long, c As Long, ultEl As Long, ultCal As Long
    Dim cognome As String, ora As Double, trovate As Collection, d As Variant
    Dim daCorreggere As Long, giaGiuste As Long, daVerificare As Long, elencoVerifica As String
    Dim nuoveDate() As Variant, stato() As Long, fase As Long

    Set wsEl = ThisWorkbook.Worksheets("Elenco Candidati")
    Set wsCal = ThisWorkbook.Worksheets("Calendario")
    ultEl = wsEl.Cells(wsEl.Rows.Count, 3).End(xlUp).Row
    ultCal = wsCal.Cells(wsCal.Rows.Count, 6).End(xlUp).Row
    ReDim nuoveDate(1 To ultEl): ReDim stato(1 To ultEl)   ' stato: 0 ignora, 1 correggi, 2 gia' giusta, 3 verifica

    For r = 2 To ultEl
        If IsDate(wsEl.Cells(r, 7).Value) Then
            If Int(CDate(wsEl.Cells(r, 7).Value)) = DATA_ERRATA Then
                cognome = UCase$(Trim$(CStr(wsEl.Cells(r, 3).Value)))
                If IsNumeric(wsEl.Cells(r, 8).Value) And Len(CStr(wsEl.Cells(r, 8).Value)) > 0 Then
                    ora = CDbl(wsEl.Cells(r, 8).Value)
                Else
                    ora = -1                                   ' ora non valida: finira' tra i casi da verificare
                End If
                Set trovate = New Collection
                For rc = 8 To ultCal
                    If IsDate(wsCal.Cells(rc, 4).Value) And IsNumeric(wsCal.Cells(rc, 6).Value) Then
                        If CDate(wsCal.Cells(rc, 4).Value) >= DATA_ERRATA And CDate(wsCal.Cells(rc, 4).Value) <= DATA_FINE _
                           And Abs(CDbl(wsCal.Cells(rc, 6).Value) - ora) < 0.0003 Then
                            For c = 7 To 16
                                If UCase$(Trim$(CStr(wsCal.Cells(rc, c).Value))) = cognome Then
                                    On Error Resume Next   ' la Collection scarta le date doppie
                                    trovate.Add CDate(wsCal.Cells(rc, 4).Value), CStr(CLng(CDate(wsCal.Cells(rc, 4).Value)))
                                    On Error GoTo 0
                                End If
                            Next c
                        End If
                    End If
                Next rc
                If trovate.Count = 1 Then
                    nuoveDate(r) = trovate(1)
                    If trovate(1) = DATA_ERRATA Then
                        stato(r) = 2: giaGiuste = giaGiuste + 1
                    Else
                        stato(r) = 1: daCorreggere = daCorreggere + 1
                    End If
                Else
                    stato(r) = 3: daVerificare = daVerificare + 1
                    elencoVerifica = elencoVerifica & "riga " & r & " (" & IIf(trovate.Count = 0, "non trovata", "piu' date") & ")" & vbLf
                End If
            End If
        End If
    Next r

    If MsgBox("Prenotazioni con data esame 08/01/2027: " & daCorreggere + giaGiuste + daVerificare & vbLf & _
              "- da correggere: " & daCorreggere & vbLf & _
              "- effettivamente dell'8 gennaio: " & giaGiuste & vbLf & _
              "- da verificare a mano: " & daVerificare & vbLf & elencoVerifica & vbLf & _
              "Procedo con la correzione?", vbQuestion + vbYesNo, "Correzione date gennaio 2027") = vbNo Then Exit Sub

    For r = 2 To ultEl
        Select Case stato(r)
            Case 1
                wsEl.Cells(r, 7).Value = nuoveDate(r)
                wsEl.Cells(r, 7).Interior.Color = RGB(255, 242, 153)   ' giallo = corretta
            Case 3
                wsEl.Cells(r, 7).Interior.Color = RGB(255, 180, 180)   ' rosso = verificare
        End Select
    Next r

    MsgBox "Fatto: " & daCorreggere & " date corrette (in giallo)." & _
           IIf(daVerificare > 0, vbLf & daVerificare & " righe da verificare (in rosso).", ""), vbInformation
End Sub
