Attribute VB_Name = "modUnisciIntestazioni"
Option Explicit

' ============================================================================
' Da eseguire UNA VOLTA, poi rimuovere il modulo.
' Nel Calendario unisce e centra "Elenco postazioni" sulle colonne G-J
' in tutte le intestazioni delle sedute, come nella prima in alto.
' Le sedute create poi con "Nuova seduta" copiano l'ultima, quindi
' avranno gia' l'intestazione unita.
' ============================================================================

Public Sub UnisciIntestazioniPostazioni()
    Dim ws As Worksheet, r As Long, ult As Long, fatte As Long, saltate As String, zona As Range
    Set ws = ThisWorkbook.Worksheets("Calendario")
    ult = ws.Cells(ws.Rows.Count, 6).End(xlUp).Row

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    For r = 5 To ult
        If CStr(ws.Cells(r, 2).Value) = "Data" Then
            Set zona = ws.Range(ws.Cells(r, 7), ws.Cells(r, 10))           ' G:J
            If Not zona.MergeCells Then
                If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, 8), ws.Cells(r, 10))) = 0 Then
                    ws.Cells(r, 7).Value = "Elenco postazioni"
                    zona.Merge
                    fatte = fatte + 1
                Else
                    saltate = saltate & r & " "
                End If
            End If
            If zona.MergeCells Then
                zona.HorizontalAlignment = xlCenter
                zona.VerticalAlignment = xlCenter
                zona.BorderAround LineStyle:=xlContinuous, Weight:=xlThin
            End If
        End If
    Next r
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ThisWorkbook.Save

    MsgBox "Intestazioni ""Elenco postazioni"" unite e centrate: " & fatte & "." & _
           IIf(Len(saltate) > 0, vbLf & "Non toccate (celle H-J non vuote) alle righe: " & saltate, "") & vbLf & vbLf & _
           "Ora rimuovi questo modulo (modUnisciIntestazioni).", vbInformation, "Calendario"
End Sub
