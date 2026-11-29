Attribute VB_Name = "modBackup"
Option Explicit

' ============================================================================
' BACKUP AUTOMATICO
'   BackupAutomatico -> all'apertura del file (Workbook_Open): una copia al
'                       giorno nella cartella di backup, si tengono le ultime N
'   BackupOra        -> copia immediata (Alt+F8), anche se oggi c'e' gia'
'   ConfiguraBackup  -> (una volta sola) aggiunge i parametri in Impostazioni
' Le copie contengono dati personali: la cartella deve avere gli stessi
' permessi del file, e le copie piu' vecchie vengono cancellate da sole.
' Richiede modImpostazioni (funzione Impostazione).
' ============================================================================

Private Const IMP_BACKUP_CARTELLA As String = "Cartella dei backup"
Private Const IMP_BACKUP_COPIE As String = "Copie di backup da conservare"
Private Const BACKUP_COPIE_PREDEFINITE As Long = 15
Private Const SUFFISSO As String = "_BACKUP_"

Public Sub BackupAutomatico()
    EseguiBackup False
End Sub

Public Sub BackupOra()
    EseguiBackup True
End Sub

Private Sub EseguiBackup(ByVal manuale As Boolean)
    Dim cartella As String, base As String, ext As String, nomeFile As String, percorso As String, cancellati As Long
    On Error GoTo Errore

    cartella = CartellaBackup()
    If Len(cartella) = 0 Then Err.Raise vbObjectError + 1, , "il file non e' ancora stato salvato in una cartella"
    If Len(Dir(cartella, vbDirectory)) = 0 Then MkDir cartella

    base = ThisWorkbook.Name
    ext = Mid$(base, InStrRev(base, "."))
    base = Left$(base, InStrRev(base, ".") - 1)
    nomeFile = base & SUFFISSO & Format$(Date, "yyyy-mm-dd")
    If manuale Then nomeFile = nomeFile & "_" & Format$(Now, "hhnn")
    percorso = cartella & Application.PathSeparator & nomeFile & ext

    If Not manuale Then
        If Len(Dir(cartella & Application.PathSeparator & base & SUFFISSO & Format$(Date, "yyyy-mm-dd") & "*" & ext)) > 0 Then Exit Sub   ' oggi gia' fatto
    End If

    ThisWorkbook.SaveCopyAs percorso
    cancellati = CancellaVecchi(cartella, base, ext, NumeroCopie())
    Application.StatusBar = "Backup salvato: " & nomeFile & ext
    If manuale Then
        MsgBox "Backup salvato in:" & vbLf & percorso & IIf(cancellati > 0, vbLf & vbLf & "Copie vecchie cancellate: " & cancellati, ""), vbInformation, "Backup"
    End If
    Exit Sub
Errore:
    MsgBox "Backup NON riuscito: " & Err.Description & vbLf & vbLf & _
           "Cartella: " & cartella & vbLf & _
           "Controlla la cartella nel foglio Impostazioni (""" & IMP_BACKUP_CARTELLA & """).", vbExclamation, "Backup"
End Sub

' Cartella dei backup: quella delle Impostazioni, altrimenti la sottocartella "Backup" accanto al file
Private Function CartellaBackup() As String
    Dim c As String
    c = Trim$(Impostazione(IMP_BACKUP_CARTELLA, ""))
    If Len(c) = 0 Then
        If Len(ThisWorkbook.Path) = 0 Then Exit Function
        c = ThisWorkbook.Path & Application.PathSeparator & "Backup"
    End If
    If Right$(c, 1) = Application.PathSeparator Then c = Left$(c, Len(c) - 1)
    CartellaBackup = c
End Function

Private Function NumeroCopie() As Long
    NumeroCopie = Val(Impostazione(IMP_BACKUP_COPIE, CStr(BACKUP_COPIE_PREDEFINITE)))
    If NumeroCopie < 1 Then NumeroCopie = BACKUP_COPIE_PREDEFINITE
End Function

' Tiene le "tenere" copie piu' recenti (il nome contiene la data, quindi l'ordine alfabetico e' quello cronologico)
Private Function CancellaVecchi(ByVal cartella As String, ByVal base As String, ByVal ext As String, ByVal tenere As Long) As Long
    Dim nomi() As String, n As Long, f As String, i As Long, j As Long, tmp As String
    ReDim nomi(1 To 1)
    f = Dir(cartella & Application.PathSeparator & base & SUFFISSO & "*" & ext)
    Do While Len(f) > 0
        n = n + 1
        ReDim Preserve nomi(1 To n)
        nomi(n) = f
        f = Dir()
    Loop
    If n <= tenere Then Exit Function
    For i = 2 To n                                   ' ordinamento alfabetico
        tmp = nomi(i): j = i - 1
        Do While j >= 1
            If nomi(j) <= tmp Then Exit Do
            nomi(j + 1) = nomi(j)
            j = j - 1
        Loop
        nomi(j + 1) = tmp
    Next i
    On Error Resume Next
    For i = 1 To n - tenere
        Kill cartella & Application.PathSeparator & nomi(i)
        If Err.Number = 0 Then CancellaVecchi = CancellaVecchi + 1
        Err.Clear
    Next i
    On Error GoTo 0
End Function

' Aggiunge in fondo al foglio Impostazioni i due parametri del backup, se mancano
Public Sub ConfiguraBackup()
    Dim ws As Worksheet, r As Long, aggiunti As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Impostazioni")
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Manca il foglio Impostazioni: lancia prima CreaFoglioImpostazioni.", vbExclamation, "Backup"
        Exit Sub
    End If
    If ws.Columns(1).Find(What:=IMP_BACKUP_CARTELLA, LookIn:=xlValues, LookAt:=xlWhole) Is Nothing Then
        r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        ws.Cells(r, 1).Value = IMP_BACKUP_CARTELLA
        ws.Cells(r, 2).NumberFormat = "@"
        ws.Cells(r, 3).Value = "Vuoto = sottocartella ""Backup"" accanto al file. Oppure un percorso completo, es. \\SERVER\Condivisa\Backup quiz."
        FormatoValore ws.Cells(r, 2)
        aggiunti = aggiunti + 1
    End If
    If ws.Columns(1).Find(What:=IMP_BACKUP_COPIE, LookIn:=xlValues, LookAt:=xlWhole) Is Nothing Then
        r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        ws.Cells(r, 1).Value = IMP_BACKUP_COPIE
        ws.Cells(r, 2).Value = BACKUP_COPIE_PREDEFINITE
        ws.Cells(r, 3).Value = "Una copia al giorno, all'apertura del file: le piu' vecchie vengono cancellate."
        FormatoValore ws.Cells(r, 2)
        With ws.Cells(r, 2).Validation
            .Delete
            .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="1", Formula2:="365"
            .ErrorMessage = "Inserisci un numero intero da 1 a 365."
        End With
        aggiunti = aggiunti + 1
    End If
    ThisWorkbook.Save
    MsgBox IIf(aggiunti > 0, "Aggiunti " & aggiunti & " parametri del backup in fondo al foglio Impostazioni.", "I parametri del backup ci sono gia'."), vbInformation, "Backup"
End Sub

Private Sub FormatoValore(c As Range)
    c.HorizontalAlignment = xlCenter
    c.Interior.Color = RGB(255, 255, 204)
    c.Borders.LineStyle = xlContinuous
End Sub
