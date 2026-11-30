Attribute VB_Name = "modCollegaTabelle"
Option Compare Database
Option Explicit

' ============================================================================
' COLLEGAMENTO DEL PROGRAMMA (front-end QUIZ_APP.accdb) AL DATABASE DEI DATI
'   CollegaTabelle        -> sceglie il file QUIZ_DATI.accdb e collega le tabelle
'                            (crea i collegamenti o li aggiorna se il file e' stato spostato)
'   ControllaCollegamenti -> da chiamare all'apertura: se i dati non si raggiungono
'                            avvisa e propone di scegliere il file
'   PercorsoDati          -> percorso del file dei dati collegato
'
' Da importare nel file QUIZ_APP.accdb (ogni operatore ne ha una copia sul proprio PC).
' ============================================================================

Private Const TITOLO As String = "Collegamento ai dati"

Public Sub CollegaTabelle()
    Dim percorso As String, db As DAO.Database, n As Variant, collegate As Long
    percorso = ScegliFileDati(PercorsoDati())
    If Len(percorso) = 0 Then Exit Sub
    If StrComp(percorso, CurrentProject.FullName, vbTextCompare) = 0 Then
        MsgBox "Hai scelto questo stesso file: scegli il file dei dati (QUIZ_DATI.accdb).", vbExclamation, TITOLO
        Exit Sub
    End If
    Set db = CurrentDb
    On Error GoTo Errore
    For Each n In TabelleDati()
        Collega db, CStr(n), percorso
        collegate = collegate + 1
    Next n
    Application.RefreshDatabaseWindow
    MsgBox "Collegate " & collegate & " tabelle al file:" & vbLf & vbLf & percorso, vbInformation, TITOLO
    Exit Sub
Errore:
    MsgBox "Errore nel collegamento della tabella " & n & ":" & vbLf & Err.Description & vbLf & vbLf & _
           "Controlla di aver scelto il file dei dati giusto (creato con CreaDatabase).", vbCritical, TITOLO
End Sub

' True se tutte le tabelle collegate si possono leggere. Se no, propone di scegliere il file dei dati.
Public Function ControllaCollegamenti() As Boolean
    Dim db As DAO.Database, n As Variant, rs As DAO.Recordset, problema As String
    Set db = CurrentDb
    For Each n In TabelleDati()
        On Error Resume Next
        Set rs = Nothing
        Set rs = db.OpenRecordset("SELECT TOP 1 * FROM [" & n & "]", dbOpenSnapshot)
        If Err.Number <> 0 Or rs Is Nothing Then problema = problema & "- " & n & vbLf
        If Not rs Is Nothing Then rs.Close
        Err.Clear
        On Error GoTo 0
    Next n
    If Len(problema) = 0 Then ControllaCollegamenti = True: Exit Function
    If MsgBox("Non riesco a leggere i dati delle prenotazioni:" & vbLf & vbLf & problema & vbLf & _
              "File dei dati atteso: " & IIf(Len(PercorsoDati()) > 0, PercorsoDati(), "(nessuno)") & vbLf & vbLf & _
              "Possibili cause: cartella di rete non raggiungibile, file spostato o rinominato." & vbLf & _
              "Vuoi scegliere adesso il file dei dati?", vbExclamation + vbYesNo, TITOLO) = vbYes Then
        CollegaTabelle
        ControllaCollegamenti = ControllaCollegamentiSilenzioso()
    End If
End Function

' Percorso del file dei dati, letto dal collegamento della tabella SEDUTE ("" se non collegata)
Public Function PercorsoDati() As String
    Dim c As String, p As Long
    On Error Resume Next
    c = CurrentDb.TableDefs("SEDUTE").Connect
    On Error GoTo 0
    p = InStr(1, c, "DATABASE=", vbTextCompare)
    If p > 0 Then PercorsoDati = Mid$(c, p + Len("DATABASE="))
    p = InStr(PercorsoDati, ";")
    If p > 0 Then PercorsoDati = Left$(PercorsoDati, p - 1)
End Function

Public Function TabelleDati() As Variant
    TabelleDati = Array("CANDIDATI", "PRATICHE", "SEDUTE", "TURNI", "PRENOTAZIONI", "INVII_EMAIL", _
                        "REGISTRO", "REGISTRO_PULIZIE", "IMPOSTAZIONI", "IMPORT_ANOMALIE")
End Function

' ------------------------------------------------------------------ interne
Private Sub Collega(db As DAO.Database, ByVal nome As String, ByVal percorso As String)
    Dim td As DAO.TableDef, esiste As Boolean
    For Each td In db.TableDefs
        If StrComp(td.Name, nome, vbTextCompare) = 0 Then esiste = True: Exit For
    Next td
    If esiste Then
        Set td = db.TableDefs(nome)
        If Len(td.Connect) = 0 Then
            Err.Raise vbObjectError + 10, , "In questo file c'e' una tabella locale """ & nome & """: eliminala o rinominala, " & _
                                            "i dati devono stare solo nel file dei dati."
        End If
        td.Connect = ";DATABASE=" & percorso
        td.RefreshLink
    Else
        Set td = db.CreateTableDef(nome)
        td.Connect = ";DATABASE=" & percorso
        td.SourceTableName = nome
        db.TableDefs.Append td
    End If
End Sub

Private Function ControllaCollegamentiSilenzioso() As Boolean
    Dim n As Variant, rs As DAO.Recordset
    On Error GoTo Fine
    For Each n In TabelleDati()
        Set rs = CurrentDb.OpenRecordset("SELECT TOP 1 * FROM [" & n & "]", dbOpenSnapshot)
        rs.Close
    Next n
    ControllaCollegamentiSilenzioso = True
Fine:
End Function

Private Function ScegliFileDati(ByVal iniziale As String) As String
    Dim fd As Object
    Set fd = Application.FileDialog(3)               ' msoFileDialogFilePicker
    fd.Title = "Scegli il file dei dati delle prenotazioni (QUIZ_DATI.accdb)"
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add "Database Access", "*.accdb"
    If Len(iniziale) > 0 Then fd.InitialFileName = iniziale
    If fd.Show Then ScegliFileDati = fd.SelectedItems(1)
End Function
