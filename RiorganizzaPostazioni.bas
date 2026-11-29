Attribute VB_Name = "modRiorganizzaPostazioni"
Option Explicit

' ============================================================================
' Da eseguire UNA VOLTA, poi rimuovere il modulo.
' Calendario:
'   1. controlla che le postazioni 5-10 (colonne K-P) siano vuote
'   2. elimina le colonne K-P: restano le postazioni 1-4 (G-J)
'   3. crea in colonna K "Posti": i posti per i privatisti di ogni turno
'      (4 se nella seduta c'e' gia' una prenotazione in postazione 4,
'       altrimenti il valore del foglio Impostazioni, di solito 3)
'   4. colora di grigio la postazione 4 dove non e' attiva
' ============================================================================

Public Sub RiorganizzaPostazioni()
    Dim ws As Worksheet, ult As Long, r As Long, c As Long, occupate As String
    Dim conQuattro As Object, d As Variant, posti As Long

    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_CAL)
    If CStr(ws.Range("K6").Value) <> "5" And CStr(ws.Range("K5").Value) <> "5" And CStr(ws.Range("K7").Value) <> "5" Then
        If MsgBox("La colonna K non sembra piu' la postazione 5: forse la riorganizzazione e' gia' stata fatta." & vbLf & _
                  "Proseguo comunque?", vbExclamation + vbYesNo + vbDefaultButton2, "Riorganizza postazioni") = vbNo Then Exit Sub
    End If
    If MsgBox("Elimino le postazioni da 5 a 10 (colonne K-P) dal Calendario e creo la colonna ""Posti""?" & vbLf & vbLf & _
              "Fai prima una copia del file.", vbQuestion + vbYesNo + vbDefaultButton2, "Riorganizza postazioni") = vbNo Then Exit Sub

    ult = ws.Cells(ws.Rows.Count, GP_COL_ORA).End(xlUp).Row

    ' 1. postazioni 5-10 vuote?
    For r = 8 To ult
        If RigaTurno(r) Then
            For c = 11 To 16
                If Len(TestoPulito(ws.Cells(r, c).Value)) > 0 Then
                    occupate = occupate & "- cella " & ws.Cells(r, c).Address(False, False) & ": " & TestoPulito(ws.Cells(r, c).Value) & vbLf
                End If
            Next c
        End If
    Next r
    If Len(occupate) > 0 Then
        MsgBox "Non procedo: alcune postazioni da 5 a 10 sono occupate." & vbLf & vbLf & Left$(occupate, 800), vbCritical, "Riorganizza postazioni"
        Exit Sub
    End If

    ' sedute che hanno gia' una prenotazione in postazione 4 (colonna J)
    Set conQuattro = CreateObject("Scripting.Dictionary")
    For r = 8 To ult
        If RigaTurno(r) Then
            If Len(TestoPulito(ws.Cells(r, GP_COL_PMAX).Value)) > 0 Then conQuattro(CLng(Int(CDbl(ws.Cells(r, GP_COL_DATA).Value)))) = True
        End If
    Next r

    On Error GoTo Errore
    Application.ScreenUpdating = False

    ' 2. elimina K-P
    ws.Columns("K:P").Delete

    ' 3. colonna "Posti": stesso aspetto della colonna "Ora esame" (F)
    ws.Columns(GP_COL_ORA).Copy
    ws.Columns(GP_COL_POSTI).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    ws.Columns(GP_COL_POSTI).ColumnWidth = 8
    For r = 1 To ult
        If CStr(ws.Cells(r, 2).Value) = "Data" Then
            ws.Cells(r, GP_COL_POSTI).Value = "Posti"
        ElseIf RigaTurno(r) Then
            d = CLng(Int(CDbl(ws.Cells(r, GP_COL_DATA).Value)))
            If conQuattro.Exists(d) Then posti = 4 Else posti = PostiPredefiniti()
            ws.Cells(r, GP_COL_POSTI).NumberFormat = "0"
            ws.Cells(r, GP_COL_POSTI).HorizontalAlignment = xlCenter
            ws.Cells(r, GP_COL_POSTI).Value = posti
            ColoraPostazioni r                                     ' 4. grigio dove la postazione 4 non e' attiva
        End If
    Next r

    Application.ScreenUpdating = True
    ThisWorkbook.Save
    MsgBox "Calendario riorganizzato: postazioni 1-4 e colonna ""Posti"" (K)." & vbLf & _
           "Sedute con 4 posti: " & conQuattro.Count & ". Tutte le altre: " & PostiPredefiniti() & " posti." & vbLf & vbLf & _
           "Ora rimuovi questo modulo (modRiorganizzaPostazioni).", vbInformation, "Riorganizza postazioni"
    Exit Sub
Errore:
    Application.ScreenUpdating = True
    MsgBox "Errore: " & Err.Description & vbLf & "Chiudi il file SENZA salvare e riaprilo.", vbCritical, "Riorganizza postazioni"
End Sub
