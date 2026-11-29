Attribute VB_Name = "modConvertiTelefoni"
Option Explicit

' Da eseguire UNA VOLTA. Rende uniforme la colonna E (N. di telefono) di "Elenco Candidati":
'  - converte i numeri in testo (come fa ora la macro di archiviazione);
'  - rimette lo 0 iniziale ai numeri FISSI a 9 cifre che lo hanno perso (es. 577123456 => 0577123456);
'    i numeri a 9 cifre che iniziano con 3 (cellulari) non vengono toccati;
'  - toglie il triangolino verde "numero memorizzato come testo".
' Le celle a cui viene aggiunto lo 0 diventano AZZURRE, per un controllo a vista.
' Fare una copia del file prima di lanciarla.

Public Sub ConvertiTelefoniInTesto()
    Dim ws As Worksheet, ult As Long, r As Long, v As Variant, s As String
    Dim convertiti As Long, zeriAggiunti As Long

    Set ws = ThisWorkbook.Worksheets("Elenco Candidati")
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row

    For r = 2 To ult
        v = ws.Cells(r, 5).Value
        If Not IsError(v) And Not IsEmpty(v) Then
            If VarType(v) <> vbString Then
                s = Format$(v, "0")
                convertiti = convertiti + 1
            Else
                s = Trim$(v)
            End If
            If Len(s) = 9 And s Like "#########" And Left$(s, 1) <> "3" Then
                s = "0" & s
                zeriAggiunti = zeriAggiunti + 1
                ws.Cells(r, 5).Interior.Color = RGB(204, 236, 255)
            End If
            If VarType(v) <> vbString Or s <> v Then
                ws.Cells(r, 5).NumberFormat = "@"
                ws.Cells(r, 5).Value = s
            End If
            On Error Resume Next
            ws.Cells(r, 5).Errors(xlNumberAsText).Ignore = True
            On Error GoTo 0
        End If
    Next r

    ws.Range(ws.Cells(2, 5), ws.Cells(ult, 5)).NumberFormat = "@"   ' anche le celle vuote, per i futuri inserimenti

    MsgBox "Colonna telefono uniformata." & vbLf & _
           "Numeri convertiti in testo: " & convertiti & vbLf & _
           "Fissi a cui e' stato rimesso lo 0 iniziale (in azzurro): " & zeriAggiunti, vbInformation, "Telefoni"
End Sub
