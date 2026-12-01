Attribute VB_Name = "modAggiornamento"
Option Explicit

' ============================================================================
' AGGIORNAMENTO AUTOMATICO DELLE MACRO DA GITHUB
'   ControllaAggiornamenti -> all'apertura (lanciata da ControlliAvvio): se su GitHub
'                             c'e' una versione nuova, chiede se installarla
'   AggiornaMacro          -> Alt+F8: controllo manuale (dice anche "gia' aggiornato")
'
' Su GitHub il file AGGIORNAMENTO.txt elenca la versione pubblicata e i file:
'   versione=01/12/2026
'   note=...
'   modulo=Home.bas                         (il nome del modulo e' in Attribute VB_Name)
'   finestra=frmRicerca|frmRicerca_codice.txt
'   cartella=QuestaCartellaDiLavoro_codice.txt
' Come funziona: si apre una finestra "Aggiornamento macro" (una cartella di lavoro
' temporanea) che mostra tutti i passaggi. Qui si scaricano e controllano TUTTI i file
' (se uno manca non cambia niente) e si fa la copia di backup; poi la finestra temporanea
' sostituisce il codice, quando nessuna macro di questo file e' piu' in esecuzione
' (cambiare il codice di un file mentre le sue macro girano puo' bloccare Excel).
' Il registro dei passaggi resta anche in un file di testo nella cartella dei backup.
' Requisito: File > Opzioni > Centro protezione > Impostazioni macro >
' "Considera attendibile l'accesso al modello a oggetti dei progetti VBA".
' Richiede modImpostazioni (Impostazione) e modVersione (VERSIONE_MACRO).
' ============================================================================

Private Const URL_BASE As String = "https://raw.githubusercontent.com/paselsoft/prenotazioni-quiz-privati/claude/relaxed-carson-g4vkt7/"
Private Const FILE_ELENCO As String = "AGGIORNAMENTO.txt"
Private Const NOME_INSTALLATA As String = "mpVersioneInstallata"    ' nome nascosto: ultima versione installata da qui
Private Const NOME_RIMANDATO As String = "mpAggiornamentoRimandato" ' nome nascosto: "giorno|versione" rimandata con No
Private Const TITOLO As String = "Aggiornamento macro"

Private wsLog As Worksheet
Private rigaLog As Long

' ---------------------------------------------------------------- avvio
' All'apertura: silenziosa se non c'e' niente di nuovo o se manca la rete
Public Sub ControllaAggiornamenti()
    On Error Resume Next
    If ThisWorkbook.ReadOnly Then Exit Sub
    If UCase$(Left$(Impostazione("Controlla aggiornamenti all'apertura", "SI"), 1)) = "N" Then Exit Sub
    Verifica False
End Sub

' Alt+F8: controllo manuale
Public Sub AggiornaMacro()
    If ThisWorkbook.ReadOnly Then
        MsgBox "Il file e' aperto in sola lettura: l'aggiornamento non si puo' salvare.", vbExclamation, TITOLO
        Exit Sub
    End If
    Verifica True
End Sub

' ---------------------------------------------------------------- controllo
Private Sub Verifica(ByVal manuale As Boolean)
    Dim testo As String, errore As String, versione As String, note As String, installata As String
    Dim righe As Collection

    If Not AccessoVBA() Then
        If manuale Then MsgBox "Excel non consente alle macro di aggiornare le macro." & vbLf & vbLf & _
            "Si attiva in: File > Opzioni > Centro protezione > Impostazioni Centro protezione > Impostazioni macro >" & vbLf & _
            """Considera attendibile l'accesso al modello a oggetti dei progetti VBA"".", vbExclamation, TITOLO
        Exit Sub
    End If

    testo = Scarica(URL_BASE & FILE_ELENCO, errore)
    If Len(errore) > 0 Then
        If manuale Then MsgBox "Non riesco a leggere gli aggiornamenti da GitHub:" & vbLf & errore, vbExclamation, TITOLO
        Exit Sub
    End If
    Set righe = LeggiElenco(testo, versione, note)
    If Len(versione) = 0 Or righe.Count = 0 Then
        If manuale Then MsgBox "L'elenco degli aggiornamenti su GitHub non e' valido.", vbExclamation, TITOLO
        Exit Sub
    End If

    installata = VersioneInstallata()
    If versione = installata Then
        If manuale Then MsgBox "Le macro sono gia' aggiornate (versione " & installata & ").", vbInformation, TITOLO
        Exit Sub
    End If
    If Not manuale And ValoreNome(NOME_RIMANDATO) = Format$(Date, "yyyy-mm-dd") & "|" & versione Then Exit Sub

    If MsgBox("E' disponibile una nuova versione delle macro." & vbLf & vbLf & _
              "Installata:  " & installata & vbLf & _
              "Nuova:        " & versione & vbLf & vbLf & _
              IIf(Len(note) > 0, note & vbLf & vbLf, "") & _
              "Aggiorno adesso? Prima viene fatta una copia di backup del file." & vbLf & _
              "(No = te lo richiede domani)", vbQuestion + vbYesNo, TITOLO) = vbNo Then
        ScriviNome NOME_RIMANDATO, Format$(Date, "yyyy-mm-dd") & "|" & versione
        Exit Sub
    End If

    Prepara righe, versione, installata
End Sub

' ---------------------------------------------------------------- preparazione (in questo file)
' Scarica e controlla i file, fa il backup, poi passa il lavoro alla finestra temporanea
Private Sub Prepara(righe As Collection, ByVal versione As String, ByVal installata As String)
    Dim wbLog As Workbook, it As Variant, testo As String, errore As String, cartella As String
    Dim copia As String, elenco As String, comp As Object, cm As Object, nomeFile As String

    Set wsLog = Nothing
    On Error GoTo Errore
    ' finestra dei passaggi
    Set wbLog = Workbooks.Add(xlWBATWorksheet)
    Set wsLog = wbLog.Worksheets(1)
    rigaLog = 0
    With wsLog
        .Name = "Aggiornamento"
        .Cells.Font.Name = "Segoe UI"
        .Cells.Font.Size = 10
        .Columns("A").ColumnWidth = 10
        .Columns("B").ColumnWidth = 120
        .Columns("Z").Hidden = True
    End With
    ActiveWindow.DisplayGridlines = False
    Scrivi "AGGIORNAMENTO MACRO  -  da " & installata & " a " & versione
    wsLog.Cells(1, 2).Font.Bold = True
    wsLog.Cells(1, 2).Font.Size = 13
    Scrivi "File: " & ThisWorkbook.FullName

    ' cartella temporanea pulita
    cartella = Environ$("TEMP") & "\AggiornamentoQuiz\"
    If Len(Dir$(cartella, vbDirectory)) = 0 Then MkDir cartella
    On Error Resume Next
    Kill cartella & "*.*"
    On Error GoTo Errore
    Scrivi "Cartella temporanea: " & cartella

    ' 1. scarica e controlla tutto
    Scrivi "Scarico i file da GitHub..."
    For Each it In righe
        testo = Scarica(URL_BASE & it(1), errore)
        If Len(errore) = 0 Then
            If it(0) = "modulo" Then
                If InStr(testo, "Attribute VB_Name = """) = 0 Then errore = "contenuto non valido"
            ElseIf InStr(testo, "Option Explicit") = 0 Then
                errore = "contenuto non valido"
            End If
        End If
        If Len(errore) > 0 Then
            Scrivi "   ERRORE   " & it(1) & ": " & errore, True
            Scrivi "Aggiornamento interrotto: non e' stato cambiato niente. Chiudi questa finestra.", True
            wbLog.Saved = True
            Exit Sub
        End If
        ScriviFile cartella & it(1), testo
        elenco = elenco & it(0) & "|" & it(2) & "|" & it(1) & vbCrLf
        Scrivi "   scaricato   " & it(1) & "  (" & Len(testo) & " caratteri)"
    Next it
    ScriviFile cartella & "elenco.txt", elenco

    ' 2. copia di backup
    copia = CopiaDiBackup(errore)
    If Len(errore) > 0 Then
        Scrivi "ERRORE nella copia di backup: " & errore, True
        Scrivi "Aggiornamento interrotto: non e' stato cambiato niente. Chiudi questa finestra.", True
        wbLog.Saved = True
        Exit Sub
    End If
    Scrivi "Copia di backup: " & copia

    ' 3. la finestra temporanea fara' la sostituzione appena questa macro e' finita
    wsLog.Range("Z1").Value = ThisWorkbook.Name
    wsLog.Range("Z2").Value = cartella
    wsLog.Range("Z3").NumberFormat = "@"
    wsLog.Range("Z3").Value = versione
    nomeFile = Left$(copia, InStrRev(copia, Application.PathSeparator)) & "Registro_aggiornamento_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".txt"
    wsLog.Range("Z4").Value = nomeFile
    Set comp = wbLog.VBProject.VBComponents.Add(1)
    comp.Name = "modEsegui"
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromString CodiceAiutante()
    Scrivi "Tutti i file scaricati e controllati. Inizio la sostituzione del codice..."
    wbLog.Saved = True
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & wbLog.Name & "'!Esegui"
    Exit Sub
Errore:
    If wsLog Is Nothing Then
        MsgBox "Aggiornamento interrotto: " & Err.Description & vbLf & "Non e' stato cambiato niente.", vbExclamation, TITOLO
    Else
        Scrivi "ERRORE: " & Err.Description, True
        Scrivi "Aggiornamento interrotto: non e' stato cambiato niente. Chiudi questa finestra.", True
        wbLog.Saved = True
    End If
End Sub

Private Function CopiaDiBackup(ByRef errore As String) As String
    Dim cartella As String, base As String, ext As String
    On Error GoTo Errore
    cartella = Trim$(Impostazione("Cartella dei backup", ""))
    If Len(cartella) = 0 Then cartella = ThisWorkbook.Path & Application.PathSeparator & "Backup"
    If Right$(cartella, 1) = Application.PathSeparator Then cartella = Left$(cartella, Len(cartella) - 1)
    If Len(Dir$(cartella, vbDirectory)) = 0 Then MkDir cartella
    base = ThisWorkbook.Name
    ext = Mid$(base, InStrRev(base, "."))
    base = Left$(base, InStrRev(base, ".") - 1)
    CopiaDiBackup = cartella & Application.PathSeparator & base & "_PRIMA_AGGIORNAMENTO_" & Format$(Now, "yyyy-mm-dd_hhnn") & ext
    ThisWorkbook.SaveCopyAs CopiaDiBackup
    Exit Function
Errore:
    errore = Err.Description
End Function

' Una riga nella finestra dei passaggi (visibile subito)
Private Sub Scrivi(ByVal testo As String, Optional ByVal rosso As Boolean = False)
    rigaLog = rigaLog + 1
    wsLog.Cells(rigaLog, 1).Value = Format$(Now, "hh:nn:ss")
    wsLog.Cells(rigaLog, 2).Value = testo
    If rosso Then wsLog.Range(wsLog.Cells(rigaLog, 1), wsLog.Cells(rigaLog, 2)).Font.Color = RGB(185, 28, 28)
    Application.ScreenUpdating = True
    DoEvents
End Sub

Private Sub ScriviFile(ByVal percorso As String, ByVal testo As String)
    Dim n As Integer
    n = FreeFile
    Open percorso For Output As #n
    Print #n, testo;
    Close #n
End Sub

' ---------------------------------------------------------------- elenco
' Restituisce una Collection di Array(tipo, file, nome componente) e legge versione e note
Private Function LeggiElenco(ByVal testo As String, ByRef versione As String, ByRef note As String) As Collection
    Dim ris As New Collection, riga As Variant, chiave As String, valore As String, p As Long, parti() As String
    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)
    For Each riga In Split(testo, vbLf)
        riga = Trim$(riga)
        p = InStr(riga, "=")
        If p > 1 And Left$(riga, 1) <> "#" Then
            chiave = LCase$(Trim$(Left$(riga, p - 1)))
            valore = Trim$(Mid$(riga, p + 1))
            Select Case chiave
                Case "versione": versione = valore
                Case "note": note = valore
                Case "modulo": ris.Add Array("modulo", valore, "")
                Case "cartella": ris.Add Array("cartella", valore, "")
                Case "finestra"
                    parti = Split(valore, "|")
                    If UBound(parti) = 1 Then ris.Add Array("finestra", Trim$(parti(1)), Trim$(parti(0)))
            End Select
        End If
    Next riga
    Set LeggiElenco = ris
End Function

' ---------------------------------------------------------------- utilita'
Private Function VersioneInstallata() As String
    VersioneInstallata = ValoreNome(NOME_INSTALLATA)
    If Len(VersioneInstallata) = 0 Then VersioneInstallata = VERSIONE_MACRO
End Function

Private Function AccessoVBA() As Boolean
    Dim n As Long
    On Error Resume Next
    n = ThisWorkbook.VBProject.VBComponents.Count
    AccessoVBA = (Err.Number = 0)
End Function

' GET di un indirizzo (senza cache), al massimo 15 secondi per tentativo (niente blocchi se la rete non va):
' prima con le impostazioni di rete di Windows (proxy dell'ufficio), poi con WinHTTP
Private Function Scarica(ByVal url As String, ByRef errore As String) As String
    Dim http As Object, tentativo As Long, inizio As Single
    url = url & "?t=" & Format$(Now, "yyyymmddhhnnss")
    For tentativo = 1 To 2
        errore = ""
        Set http = Nothing
        On Error Resume Next
        If tentativo = 1 Then
            Set http = CreateObject("MSXML2.XMLHTTP.6.0")
            http.Open "GET", url, True                         ' asincrona: si aspetta al massimo 15 secondi
            http.setRequestHeader "Cache-Control", "no-cache"
            http.send
            inizio = Timer
            Do While http.readyState <> 4 And Err.Number = 0
                DoEvents
                If Abs(Timer - inizio) > 15 Then
                    http.abort
                    Err.Raise vbObjectError + 1, , "tempo scaduto"
                End If
            Loop
        Else
            Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
            http.SetTimeouts 5000, 5000, 15000, 15000
            http.Open "GET", url, False
            http.setRequestHeader "Cache-Control", "no-cache"
            http.send
        End If
        If Err.Number <> 0 Then
            errore = Err.Description
        ElseIf http.Status <> 200 Then
            errore = "risposta " & http.Status
        Else
            Scarica = http.responseText
            Exit Function
        End If
        On Error GoTo 0
    Next tentativo
End Function

Private Function ValoreNome(ByVal nome As String) As String
    Dim v As String
    On Error Resume Next
    v = ThisWorkbook.Names(nome).RefersTo
    If Len(v) > 0 Then ValoreNome = Replace(Mid$(v, 3, Len(v) - 3), """""", """")   ' ="testo"
End Function

Private Sub ScriviNome(ByVal nome As String, ByVal valore As String)
    On Error Resume Next
    ThisWorkbook.Names(nome).Delete
    ThisWorkbook.Names.Add Name:=nome, RefersTo:="=""" & valore & """", Visible:=False
End Sub

' Codice della cartella di lavoro temporanea (generato: non modificare a mano riga per riga)
Private Function CodiceAiutante() As String
    Dim s As String
    R s, "Option Explicit"
    R s, ""
    R s, "' Cartella di lavoro temporanea dell'aggiornamento: sostituisce il codice nel file delle prenotazioni"
    R s, "' mentre nessuna macro di quel file e' in esecuzione, e scrive qui tutti i passaggi."
    R s, "Private wsLog As Worksheet"
    R s, "Private riga As Long"
    R s, ""
    R s, "Public Sub Esegui()"
    R s, "    Dim wbQ As Workbook, cartella As String, versione As String, testo As String, righe() As String"
    R s, "    Dim i As Long, parti() As String, errore As String, fatti As Long, problemi As Long"
    R s, "    Set wsLog = ThisWorkbook.Worksheets(1)"
    R s, "    riga = wsLog.Cells(wsLog.Rows.Count, 2).End(xlUp).Row"
    R s, "    Application.EnableEvents = False"
    R s, "    On Error GoTo Errore"
    R s, "    Set wbQ = Workbooks(CStr(wsLog.Range(""Z1"").Value))"
    R s, "    cartella = CStr(wsLog.Range(""Z2"").Value)"
    R s, "    versione = CStr(wsLog.Range(""Z3"").Value)"
    R s, "    Scrivi ""Sostituzione del codice nel file "" & wbQ.Name & ""..."""
    R s, "    testo = Leggi(cartella & ""elenco.txt"")"
    R s, "    righe = Split(testo, vbCrLf)"
    R s, "    For i = 0 To UBound(righe)"
    R s, "        If Len(righe(i)) > 0 Then"
    R s, "            parti = Split(righe(i), ""|"")"
    R s, "            errore = Sostituisci(wbQ, parti(0), parti(1), Leggi(cartella & parti(2)))"
    R s, "            If Len(errore) = 0 Then"
    R s, "                fatti = fatti + 1"
    R s, "                Scrivi ""   OK       "" & parti(2)"
    R s, "            Else"
    R s, "                problemi = problemi + 1"
    R s, "                Scrivi ""   ERRORE   "" & parti(2) & "": "" & errore, True"
    R s, "            End If"
    R s, "        End If"
    R s, "    Next i"
    R s, "    If problemi = 0 Then"
    R s, "        On Error Resume Next"
    R s, "        wbQ.Names(""mpVersioneInstallata"").Delete"
    R s, "        On Error GoTo Errore"
    R s, "        wbQ.Names.Add Name:=""mpVersioneInstallata"", RefersTo:=""="""""" & versione & """""""", Visible:=False"
    R s, "    End If"
    R s, "    Scrivi ""Salvataggio del file delle prenotazioni..."""
    R s, "    wbQ.Save"
    R s, "    Scrivi ""File salvato."""
    R s, "    If problemi = 0 Then"
    R s, "        Scrivi ""FINITO: "" & fatti & "" file aggiornati alla versione "" & versione & ""."""
    R s, "        Scrivi ""Chiudi questa finestra (senza salvare), poi chiudi e riapri il file delle prenotazioni."""
    R s, "    Else"
    R s, "        Scrivi ""FINITO CON "" & problemi & "" ERRORI: manda una foto di questa finestra."", True"
    R s, "        Scrivi ""Se il file non funziona, chiudilo senza salvare e usa la copia di backup indicata sopra."", True"
    R s, "    End If"
    R s, "    GoTo Fine"
    R s, "Errore:"
    R s, "    Scrivi ""ERRORE: "" & Err.Description, True"
    R s, "    Scrivi ""Manda una foto di questa finestra. La copia di backup e' indicata sopra."", True"
    R s, "Fine:"
    R s, "    SalvaRegistro"
    R s, "    Application.EnableEvents = True"
    R s, "    ThisWorkbook.Saved = True"
    R s, "    MsgBox ""Aggiornamento terminato: leggi i passaggi in questa finestra."", vbInformation, ""Aggiornamento macro"""
    R s, "End Sub"
    R s, ""
    R s, "' Sostituisce tutto il codice di un componente del file delle prenotazioni (lo crea se manca)"
    R s, "Private Function Sostituisci(wbQ As Workbook, ByVal tipo As String, ByVal nome As String, ByVal testo As String) As String"
    R s, "    Dim comp As Object, cm As Object, p As Long, q As Long"
    R s, "    On Error GoTo Errore"
    R s, "    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)"
    R s, "    If tipo = ""modulo"" Then"
    R s, "        p = InStr(testo, ""Attribute VB_Name = """""") + Len(""Attribute VB_Name = """""")"
    R s, "        q = InStr(p, testo, """""""")"
    R s, "        nome = Mid$(testo, p, q - p)"
    R s, "        Do While Left$(testo, 10) = ""Attribute """
    R s, "            testo = Mid$(testo, InStr(testo, vbLf) + 1)"
    R s, "        Loop"
    R s, "    ElseIf tipo = ""cartella"" Then"
    R s, "        nome = wbQ.CodeName"
    R s, "    End If"
    R s, "    On Error Resume Next"
    R s, "    Set comp = wbQ.VBProject.VBComponents(nome)"
    R s, "    On Error GoTo Errore"
    R s, "    If comp Is Nothing Then"
    R s, "        If tipo = ""modulo"" Then"
    R s, "            Set comp = wbQ.VBProject.VBComponents.Add(1)"
    R s, "        ElseIf tipo = ""finestra"" Then"
    R s, "            Set comp = wbQ.VBProject.VBComponents.Add(3)"
    R s, "        Else"
    R s, "            Sostituisci = ""componente "" & nome & "" non trovato"""
    R s, "            Exit Function"
    R s, "        End If"
    R s, "        comp.Name = nome"
    R s, "    End If"
    R s, "    Set cm = comp.CodeModule"
    R s, "    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines"
    R s, "    cm.AddFromString Replace(testo, vbLf, vbCrLf)"
    R s, "    Exit Function"
    R s, "Errore:"
    R s, "    Sostituisci = Err.Description"
    R s, "End Function"
    R s, ""
    R s, "Private Function Leggi(ByVal percorso As String) As String"
    R s, "    Dim n As Integer"
    R s, "    n = FreeFile"
    R s, "    Open percorso For Binary Access Read As #n"
    R s, "    Leggi = Space$(LOF(n))"
    R s, "    Get #n, , Leggi"
    R s, "    Close #n"
    R s, "End Function"
    R s, ""
    R s, "Private Sub Scrivi(ByVal testo As String, Optional ByVal rosso As Boolean = False)"
    R s, "    riga = riga + 1"
    R s, "    wsLog.Cells(riga, 1).Value = Format$(Now, ""hh:nn:ss"")"
    R s, "    wsLog.Cells(riga, 2).Value = testo"
    R s, "    If rosso Then wsLog.Range(wsLog.Cells(riga, 1), wsLog.Cells(riga, 2)).Font.Color = RGB(185, 28, 28)"
    R s, "    If InStr(testo, ""FINITO"") = 1 Then wsLog.Cells(riga, 2).Font.Bold = True"
    R s, "    Application.ScreenUpdating = True"
    R s, "    If riga > 30 Then ActiveWindow.ScrollRow = riga - 25"
    R s, "    DoEvents"
    R s, "End Sub"
    R s, ""
    R s, "' Copia dei passaggi in un file di testo nella cartella dei backup"
    R s, "Private Sub SalvaRegistro()"
    R s, "    Dim n As Integer, r As Long"
    R s, "    On Error Resume Next"
    R s, "    n = FreeFile"
    R s, "    Open CStr(wsLog.Range(""Z4"").Value) For Output As #n"
    R s, "    For r = 1 To riga"
    R s, "        Print #n, wsLog.Cells(r, 1).Text & ""  "" & wsLog.Cells(r, 2).Text"
    R s, "    Next r"
    R s, "    Close #n"
    R s, "    Scrivi ""Registro salvato in "" & CStr(wsLog.Range(""Z4"").Value)"
    R s, "End Sub"
    R s, ""
    CodiceAiutante = s
End Function

Private Sub R(ByRef s As String, ByVal riga As String)
    s = s & riga & vbCrLf
End Sub
