Attribute VB_Name = "modAggiornamento"
Option Explicit

' ============================================================================
' AGGIORNAMENTO AUTOMATICO DELLE MACRO DA GITHUB
'   ControllaAggiornamenti -> all'apertura (lanciata da ControlliAvvio): se su GitHub
'                             c'e' una versione nuova, chiede se installarla
'   AggiornaMacro          -> Alt+F8: controllo manuale (dice anche "gia' aggiornato")
'   ReinstallaMacro        -> Alt+F8: reinstalla la versione pubblicata anche se e' la stessa
'                             (per riparare il codice o per provare la finestra)
'
' Su GitHub il file AGGIORNAMENTO.txt elenca la versione pubblicata e i file:
'   versione=01/12/2026
'   note=...
'   modulo=Home.bas                         (il nome del modulo e' in Attribute VB_Name)
'   finestra=frmRicerca|frmRicerca_codice.txt
'   cartella=QuestaCartellaDiLavoro_codice.txt
' Come funziona: dopo la conferma questo modulo crea una cartella di lavoro temporanea
' NASCOSTA con una finestra "Aggiornamento macro" e le passa il lavoro, poi finisce.
' La finestra (con elenco dei passaggi e barra di avanzamento) scarica e controlla tutti
' i file (se uno manca non cambia niente), fa la copia di backup, sostituisce il codice
' quando nessuna macro di questo file e' piu' in esecuzione, salva e - con "Riapri il
' file" - chiude e riapre questo file con le macro nuove. Se qualcosa va storto non salva:
' riaprendo torna la versione di prima. Il registro resta nella cartella dei backup.
' Requisito: File > Opzioni > Centro protezione > Impostazioni macro >
' "Considera attendibile l'accesso al modello a oggetti dei progetti VBA".
' Richiede modImpostazioni (Impostazione) e modVersione (VERSIONE_MACRO).
' ============================================================================

Private Const URL_BASE As String = "https://raw.githubusercontent.com/paselsoft/prenotazioni-quiz-privati/claude/relaxed-carson-g4vkt7/"
Private Const FILE_ELENCO As String = "AGGIORNAMENTO.txt"
Private Const NOME_INSTALLATA As String = "mpVersioneInstallata"    ' nome nascosto: ultima versione installata da qui
Private Const NOME_RIMANDATO As String = "mpAggiornamentoRimandato" ' nome nascosto: "giorno|versione" rimandata con No
Private Const TITOLO As String = "Aggiornamento macro"

' ---------------------------------------------------------------- avvio
' All'apertura: silenziosa se non c'e' niente di nuovo o se manca la rete
Public Sub ControllaAggiornamenti()
    On Error Resume Next
    If ThisWorkbook.ReadOnly Then Exit Sub
    If UCase$(Left$(Impostazione("Controlla aggiornamenti all'apertura", "SI"), 1)) = "N" Then Exit Sub
    Verifica False, False
End Sub

' Alt+F8: controllo manuale
Public Sub AggiornaMacro()
    If ThisWorkbook.ReadOnly Then
        MsgBox "Il file e' aperto in sola lettura: l'aggiornamento non si puo' salvare.", vbExclamation, TITOLO
        Exit Sub
    End If
    Verifica True, False
End Sub

' Alt+F8: reinstalla la versione pubblicata anche se coincide con quella installata
Public Sub ReinstallaMacro()
    If ThisWorkbook.ReadOnly Then
        MsgBox "Il file e' aperto in sola lettura: l'aggiornamento non si puo' salvare.", vbExclamation, TITOLO
        Exit Sub
    End If
    Verifica True, True
End Sub

' ---------------------------------------------------------------- controllo
Private Sub Verifica(ByVal manuale As Boolean, ByVal forza As Boolean)
    Dim testo As String, errore As String, versione As String, note As String, installata As String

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
    LeggiIntestazione testo, versione, note
    If Len(versione) = 0 Then
        If manuale Then MsgBox "L'elenco degli aggiornamenti su GitHub non e' valido.", vbExclamation, TITOLO
        Exit Sub
    End If

    installata = VersioneInstallata()
    If forza Then
        If MsgBox("Reinstallo le macro della versione pubblicata (" & versione & ")?" & vbLf & _
                  "Versione installata: " & installata & vbLf & vbLf & _
                  "Prima viene fatta una copia di backup del file.", vbQuestion + vbYesNo, TITOLO) = vbNo Then Exit Sub
    Else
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
    End If

    AvviaFinestra versione, installata
End Sub

' Crea la cartella di lavoro temporanea nascosta con la finestra e le passa il lavoro
Private Sub AvviaFinestra(ByVal versione As String, ByVal installata As String)
    Dim wb As Workbook, ws As Worksheet, comp As Object, cartella As String, base As String, ext As String, ora As String

    On Error GoTo Errore
    ' percorsi della copia di backup e del registro
    cartella = Trim$(Impostazione("Cartella dei backup", ""))
    If Len(cartella) = 0 Then cartella = ThisWorkbook.Path & Application.PathSeparator & "Backup"
    If Right$(cartella, 1) = Application.PathSeparator Then cartella = Left$(cartella, Len(cartella) - 1)
    If Len(Dir$(cartella, vbDirectory)) = 0 Then MkDir cartella
    base = ThisWorkbook.Name
    ext = Mid$(base, InStrRev(base, "."))
    base = Left$(base, InStrRev(base, ".") - 1)
    ora = Format$(Now, "yyyy-mm-dd_hhnn")

    Application.ScreenUpdating = False
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Range("A1:A6").NumberFormat = "@"
    ws.Range("A1").Value = ThisWorkbook.Name
    ws.Range("A2").Value = URL_BASE
    ws.Range("A3").Value = versione
    ws.Range("A4").Value = installata
    ws.Range("A5").Value = cartella & Application.PathSeparator & base & "_PRIMA_AGGIORNAMENTO_" & ora & ext
    ws.Range("A6").Value = cartella & Application.PathSeparator & "Registro_aggiornamento_" & ora & ".txt"

    Set comp = wb.VBProject.VBComponents.Add(1)
    comp.Name = "modAvvia"
    ScriviCodice comp, CodiceModulo()
    Set comp = wb.VBProject.VBComponents.Add(3)
    comp.Name = "frmAgg"
    ScriviCodice comp, CodiceFinestra()

    wb.Windows(1).Visible = False                       ' la cartella temporanea non si vede: si vede solo la finestra
    wb.Saved = True
    ThisWorkbook.Activate
    Application.ScreenUpdating = True
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & wb.Name & "'!Avvia"
    Exit Sub
Errore:
    Application.ScreenUpdating = True
    MsgBox "Non riesco a preparare l'aggiornamento: " & Err.Description & vbLf & "Non e' stato cambiato niente.", vbExclamation, TITOLO
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

Private Sub ScriviCodice(comp As Object, ByVal testo As String)
    With comp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromString testo
    End With
End Sub

' ---------------------------------------------------------------- utilita'
Private Sub LeggiIntestazione(ByVal testo As String, ByRef versione As String, ByRef note As String)
    Dim riga As Variant, p As Long
    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)
    For Each riga In Split(testo, vbLf)
        riga = Trim$(riga)
        p = InStr(riga, "=")
        If p > 1 And Left$(riga, 1) <> "#" Then
            Select Case LCase$(Trim$(Left$(riga, p - 1)))
                Case "versione": versione = Trim$(Mid$(riga, p + 1))
                Case "note": note = Trim$(Mid$(riga, p + 1))
            End Select
        End If
    Next riga
End Sub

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
            http.Open "GET", url, True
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

' ---------------------------------------------------------------- codice della cartella temporanea
' (generato: modulo che apre la finestra e codice della finestra "Aggiornamento macro")
Private Function CodiceModulo() As String
    Dim s As String
    R s, "Option Explicit"
    R s, "' Cartella di lavoro temporanea (nascosta) dell'aggiornamento macro: apre la finestra."
    R s, "Public Sub Avvia()"
    R s, "    frmAgg.Show"
    R s, "End Sub"
    R s, ""
    CodiceModulo = s
End Function

Private Function CodiceFinestra() As String
    Dim s As String
    R s, "Option Explicit"
    R s, ""
    R s, "' Finestra ""Aggiornamento macro"": scarica i file, fa la copia di backup e sostituisce il codice"
    R s, "' nel file delle prenotazioni mentre nessuna sua macro e' in esecuzione. Alla fine riapre il file."
    R s, "' I dati arrivano dal foglio nascosto di questa cartella di lavoro temporanea:"
    R s, "' A1 nome del file, A2 indirizzo GitHub, A3 nuova versione, A4 versione installata,"
    R s, "' A5 percorso della copia di backup, A6 percorso del registro."
    R s, ""
    R s, "Private WithEvents btnFine As MSForms.CommandButton"
    R s, "Private lstLog As MSForms.ListBox"
    R s, "Private lblStato As MSForms.Label"
    R s, "Private lblBarra As MSForms.Label"
    R s, "Private wbQ As Workbook"
    R s, "Private mAvviato As Boolean, mInCorso As Boolean, mCambiato As Boolean, mRiuscito As Boolean"
    R s, "Private mRegistro As String, mRegistroTesto As String"
    R s, ""
    R s, "Private Const BLU As Long = 7949855          ' RGB(31, 78, 121)"
    R s, "Private Const BLU_TESTO As Long = 6044182    ' RGB(22, 58, 92)"
    R s, "Private Const GRIGIO As Long = 7562587        ' RGB(91, 101, 115)"
    R s, "Private Const LARGHEZZA_BARRA As Single = 444"
    R s, ""
    R s, "Private Sub UserForm_Initialize()"
    R s, "    Dim ws As Worksheet, lb As MSForms.Label"
    R s, "    Set ws = ThisWorkbook.Worksheets(1)"
    R s, "    Me.Caption = ""Aggiornamento macro"""
    R s, "    Me.Width = 492"
    R s, "    Me.Height = 430"
    R s, "    Me.BackColor = RGB(243, 245, 248)"
    R s, "    Etichetta ""Aggiornamento macro"", 18, 12, 440, 15, True, BLU_TESTO"
    R s, "    Etichetta ""Dalla versione "" & ws.Range(""A4"").Value & "" alla versione "" & ws.Range(""A3"").Value, 18, 36, 440, 10, False, GRIGIO"
    R s, ""
    R s, "    Set lstLog = Me.Controls.Add(""Forms.ListBox.1"", ""lstLog"")"
    R s, "    With lstLog"
    R s, "        .Left = 18: .Top = 60: .Width = LARGHEZZA_BARRA: .Height = 236"
    R s, "        .Font.Name = ""Segoe UI"": .Font.Size = 9"
    R s, "        .SpecialEffect = fmSpecialEffectFlat"
    R s, "        .BorderStyle = fmBorderStyleSingle"
    R s, "        .BorderColor = RGB(201, 211, 223)"
    R s, "    End With"
    R s, ""
    R s, "    Set lb = Etichetta("""", 18, 306, LARGHEZZA_BARRA, 8, False, 0)"
    R s, "    lb.Height = 8: lb.BackStyle = fmBackStyleOpaque: lb.BackColor = RGB(226, 232, 240)"
    R s, "    Set lblBarra = Etichetta("""", 18, 306, 1, 8, False, 0)"
    R s, "    lblBarra.Height = 8: lblBarra.Width = 0: lblBarra.BackStyle = fmBackStyleOpaque: lblBarra.BackColor = BLU"
    R s, ""
    R s, "    Set lblStato = Etichetta(""Preparazione..."", 18, 322, LARGHEZZA_BARRA, 10, True, BLU_TESTO)"
    R s, "    lblStato.Height = 34"
    R s, "    lblStato.WordWrap = True"
    R s, ""
    R s, "    Set btnFine = Me.Controls.Add(""Forms.CommandButton.1"", ""btnFine"")"
    R s, "    With btnFine"
    R s, "        .Left = 18 + LARGHEZZA_BARRA - 160: .Top = 362: .Width = 160: .Height = 30"
    R s, "        .Caption = ""Attendi..."""
    R s, "        .Enabled = False"
    R s, "        .Font.Name = ""Segoe UI"": .Font.Size = 10: .Font.Bold = True"
    R s, "        .BackColor = BLU: .ForeColor = RGB(255, 255, 255)"
    R s, "    End With"
    R s, "End Sub"
    R s, ""
    R s, "Private Function Etichetta(ByVal t As String, ByVal l As Single, ByVal tp As Single, ByVal w As Single, ByVal dimensione As Single, ByVal grassetto As Boolean, ByVal colore As Long) As MSForms.Label"
    R s, "    Dim lb As MSForms.Label"
    R s, "    Set lb = Me.Controls.Add(""Forms.Label.1"")"
    R s, "    lb.Caption = t"
    R s, "    lb.Left = l: lb.Top = tp: lb.Width = w"
    R s, "    lb.Height = dimensione * 1.7 + 4"
    R s, "    lb.Font.Name = ""Segoe UI"""
    R s, "    lb.Font.Size = dimensione"
    R s, "    lb.Font.Bold = grassetto"
    R s, "    lb.ForeColor = colore"
    R s, "    lb.BackStyle = fmBackStyleTransparent"
    R s, "    Set Etichetta = lb"
    R s, "End Function"
    R s, ""
    R s, "' Il lavoro parte appena la finestra e' visibile"
    R s, "Private Sub UserForm_Activate()"
    R s, "    If mAvviato Then Exit Sub"
    R s, "    mAvviato = True"
    R s, "    mInCorso = True"
    R s, "    Esegui"
    R s, "    mInCorso = False"
    R s, "    btnFine.Enabled = True"
    R s, "    If mCambiato Then btnFine.Caption = ""Riapri il file"" Else btnFine.Caption = ""Chiudi"""
    R s, "    SalvaRegistro"
    R s, "End Sub"
    R s, ""
    R s, "Private Sub Esegui()"
    R s, "    Dim ws As Worksheet, base As String, testo As String, errore As String, righe As Collection"
    R s, "    Dim contenuti As New Collection, it As Variant, passo As Long, passi As Long, j As Long, problemi As Long"
    R s, "    Dim versione As String, copia As String"
    R s, ""
    R s, "    On Error GoTo Errore"
    R s, "    Set ws = ThisWorkbook.Worksheets(1)"
    R s, "    Set wbQ = Workbooks(CStr(ws.Range(""A1"").Value))"
    R s, "    base = CStr(ws.Range(""A2"").Value)"
    R s, "    versione = CStr(ws.Range(""A3"").Value)"
    R s, "    copia = CStr(ws.Range(""A5"").Value)"
    R s, "    mRegistro = CStr(ws.Range(""A6"").Value)"
    R s, "    Scrivi ""File: "" & wbQ.FullName"
    R s, ""
    R s, "    ' 1. elenco e file da GitHub (se qualcosa manca non si cambia niente)"
    R s, "    Stato ""Leggo l'elenco degli aggiornamenti..."""
    R s, "    testo = Scarica(base & ""AGGIORNAMENTO.txt"", errore)"
    R s, "    If Len(errore) > 0 Then Fallito ""Non riesco a leggere l'elenco da GitHub ("" & errore & ""). Non e' stato cambiato niente."": Exit Sub"
    R s, "    Set righe = LeggiElenco(testo)"
    R s, "    If righe.Count = 0 Then Fallito ""L'elenco degli aggiornamenti non e' valido. Non e' stato cambiato niente."": Exit Sub"
    R s, "    passi = righe.Count * 2 + 2"
    R s, ""
    R s, "    Stato ""Scarico i file da GitHub..."""
    R s, "    For Each it In righe"
    R s, "        testo = Scarica(base & it(1), errore)"
    R s, "        If Len(errore) = 0 Then"
    R s, "            If it(0) = ""modulo"" Then"
    R s, "                If InStr(testo, ""Attribute VB_Name = """""") = 0 Then errore = ""contenuto non valido"""
    R s, "            ElseIf InStr(testo, ""Option Explicit"") = 0 Then"
    R s, "                errore = ""contenuto non valido"""
    R s, "            End If"
    R s, "        End If"
    R s, "        If Len(errore) > 0 Then Fallito ""Non riesco a scaricare "" & it(1) & "" ("" & errore & ""). Non e' stato cambiato niente."": Exit Sub"
    R s, "        contenuti.Add testo"
    R s, "        Scrivi ""Scaricato:  "" & it(1)"
    R s, "        passo = passo + 1: Avanza passo, passi"
    R s, "    Next it"
    R s, ""
    R s, "    ' 2. copia di backup"
    R s, "    Stato ""Copia di backup del file..."""
    R s, "    wbQ.SaveCopyAs copia"
    R s, "    Scrivi ""Copia di backup: "" & copia"
    R s, "    passo = passo + 1: Avanza passo, passi"
    R s, ""
    R s, "    ' 3. sostituzione del codice"
    R s, "    Stato ""Aggiorno le macro..."""
    R s, "    mCambiato = True"
    R s, "    For Each it In righe"
    R s, "        j = j + 1"
    R s, "        errore = Sostituisci(CStr(it(0)), CStr(it(2)), contenuti(j))"
    R s, "        If Len(errore) = 0 Then"
    R s, "            Scrivi ChrW(10003) & ""  "" & it(1)"
    R s, "        Else"
    R s, "            problemi = problemi + 1"
    R s, "            Scrivi ""ERRORE  "" & it(1) & "": "" & errore"
    R s, "        End If"
    R s, "        passo = passo + 1: Avanza passo, passi"
    R s, "    Next it"
    R s, ""
    R s, "    If problemi > 0 Then"
    R s, "        ' niente salvataggio: riaprendo senza salvare il file resta com'era"
    R s, "        Fallito problemi & IIf(problemi = 1, "" file non aggiornato"", "" file non aggiornati"") & "": il file NON e' stato salvato. "" & _"
    R s, "                ""Premi """"Riapri il file"""": si riapre la versione di prima."""
    R s, "        Exit Sub"
    R s, "    End If"
    R s, ""
    R s, "    ' 4. versione installata e salvataggio"
    R s, "    On Error Resume Next"
    R s, "    wbQ.Names(""mpVersioneInstallata"").Delete"
    R s, "    On Error GoTo Errore"
    R s, "    wbQ.Names.Add Name:=""mpVersioneInstallata"", RefersTo:=""="""""" & versione & """""""", Visible:=False"
    R s, "    Stato ""Salvo il file..."""
    R s, "    Application.EnableEvents = False"
    R s, "    wbQ.Save"
    R s, "    Application.EnableEvents = True"
    R s, "    Scrivi ""File salvato."""
    R s, "    passo = passo + 1: Avanza passo, passi"
    R s, "    mRiuscito = True"
    R s, "    Scrivi ""Aggiornamento completato: "" & righe.Count & "" file, versione "" & versione & ""."""
    R s, "    Stato ""Aggiornamento completato. Premi """"Riapri il file"""" per usare la nuova versione."""
    R s, "    Exit Sub"
    R s, "Errore:"
    R s, "    Application.EnableEvents = True"
    R s, "    If mCambiato Then"
    R s, "        Fallito ""Errore: "" & Err.Description & "". Il file NON e' stato salvato: premi """"Riapri il file"""" per tornare alla versione di prima."""
    R s, "    Else"
    R s, "        Fallito ""Errore: "" & Err.Description & "". Non e' stato cambiato niente."""
    R s, "    End If"
    R s, "End Sub"
    R s, ""
    R s, "' Riapre il file delle prenotazioni (salvato se l'aggiornamento e' riuscito, com'era prima se no) e chiude questa cartella temporanea"
    R s, "Private Sub btnFine_Click()"
    R s, "    Dim percorso As String, wb As Workbook, riapri As Boolean"
    R s, "    If mInCorso Then Exit Sub"
    R s, "    riapri = mCambiato                                 ' copie locali: dopo Unload le variabili della finestra non valgono piu'"
    R s, "    Set wb = wbQ"
    R s, "    If riapri Then percorso = wb.FullName"
    R s, "    Unload Me"
    R s, "    If riapri Then"
    R s, "        Application.EnableEvents = False"
    R s, "        wb.Close SaveChanges:=False                    ' gia' salvato se l'aggiornamento e' riuscito; se no torna com'era"
    R s, "        Application.EnableEvents = True"
    R s, "        Workbooks.Open percorso"
    R s, "    End If"
    R s, "    ThisWorkbook.Close SaveChanges:=False"
    R s, "End Sub"
    R s, ""
    R s, "' La X della finestra non chiude: si usa il pulsante (che riapre il file o chiude)"
    R s, "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)"
    R s, "    If CloseMode = 0 Then Cancel = True"
    R s, "End Sub"
    R s, ""
    R s, "' ---------------------------------------------------------------- avanzamento"
    R s, "Private Sub Scrivi(ByVal testo As String)"
    R s, "    lstLog.AddItem Format$(Now, ""hh:nn:ss"") & ""   "" & testo"
    R s, "    lstLog.ListIndex = lstLog.ListCount - 1"
    R s, "    mRegistroTesto = mRegistroTesto & Format$(Now, ""hh:nn:ss"") & ""  "" & testo & vbCrLf"
    R s, "    Me.Repaint"
    R s, "    DoEvents"
    R s, "End Sub"
    R s, ""
    R s, "Private Sub Stato(ByVal testo As String)"
    R s, "    lblStato.Caption = testo"
    R s, "    Me.Repaint"
    R s, "    DoEvents"
    R s, "End Sub"
    R s, ""
    R s, "Private Sub Fallito(ByVal testo As String)"
    R s, "    Scrivi ""ERRORE: "" & testo"
    R s, "    lblStato.Caption = testo"
    R s, "    lblStato.ForeColor = RGB(185, 28, 28)"
    R s, "    lblBarra.BackColor = RGB(185, 28, 28)"
    R s, "    Me.Repaint"
    R s, "End Sub"
    R s, ""
    R s, "Private Sub Avanza(ByVal passo As Long, ByVal passi As Long)"
    R s, "    If passi > 0 Then lblBarra.Width = LARGHEZZA_BARRA * passo / passi"
    R s, "    Me.Repaint"
    R s, "    DoEvents"
    R s, "End Sub"
    R s, ""
    R s, "Private Sub SalvaRegistro()"
    R s, "    Dim n As Integer"
    R s, "    On Error Resume Next"
    R s, "    If Len(mRegistro) = 0 Then Exit Sub"
    R s, "    n = FreeFile"
    R s, "    Open mRegistro For Output As #n"
    R s, "    Print #n, ""AGGIORNAMENTO MACRO - "" & Format$(Now, ""dd/mm/yyyy hh:nn"")"
    R s, "    Print #n, mRegistroTesto;"
    R s, "    Close #n"
    R s, "End Sub"
    R s, ""
    R s, "' ---------------------------------------------------------------- codice"
    R s, "' Sostituisce tutto il codice di un componente del file delle prenotazioni (lo crea se manca)"
    R s, "Private Function Sostituisci(ByVal tipo As String, ByVal nome As String, ByVal testo As String) As String"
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
    R s, "' Collection di Array(tipo, file, nome componente)"
    R s, "Private Function LeggiElenco(ByVal testo As String) As Collection"
    R s, "    Dim ris As New Collection, riga As Variant, chiave As String, valore As String, p As Long, parti() As String"
    R s, "    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)"
    R s, "    For Each riga In Split(testo, vbLf)"
    R s, "        riga = Trim$(riga)"
    R s, "        p = InStr(riga, ""="")"
    R s, "        If p > 1 And Left$(riga, 1) <> ""#"" Then"
    R s, "            chiave = LCase$(Trim$(Left$(riga, p - 1)))"
    R s, "            valore = Trim$(Mid$(riga, p + 1))"
    R s, "            Select Case chiave"
    R s, "                Case ""modulo"": ris.Add Array(""modulo"", valore, """")"
    R s, "                Case ""cartella"": ris.Add Array(""cartella"", valore, """")"
    R s, "                Case ""finestra"""
    R s, "                    parti = Split(valore, ""|"")"
    R s, "                    If UBound(parti) = 1 Then ris.Add Array(""finestra"", Trim$(parti(1)), Trim$(parti(0)))"
    R s, "            End Select"
    R s, "        End If"
    R s, "    Next riga"
    R s, "    Set LeggiElenco = ris"
    R s, "End Function"
    R s, ""
    R s, "' GET senza cache, al massimo 15 secondi per tentativo"
    R s, "Private Function Scarica(ByVal url As String, ByRef errore As String) As String"
    R s, "    Dim http As Object, tentativo As Long, inizio As Single"
    R s, "    url = url & ""?t="" & Format$(Now, ""yyyymmddhhnnss"")"
    R s, "    For tentativo = 1 To 2"
    R s, "        errore = """""
    R s, "        Set http = Nothing"
    R s, "        On Error Resume Next"
    R s, "        If tentativo = 1 Then"
    R s, "            Set http = CreateObject(""MSXML2.XMLHTTP.6.0"")"
    R s, "            http.Open ""GET"", url, True"
    R s, "            http.setRequestHeader ""Cache-Control"", ""no-cache"""
    R s, "            http.send"
    R s, "            inizio = Timer"
    R s, "            Do While http.readyState <> 4 And Err.Number = 0"
    R s, "                DoEvents"
    R s, "                If Abs(Timer - inizio) > 15 Then"
    R s, "                    http.abort"
    R s, "                    Err.Raise vbObjectError + 1, , ""tempo scaduto"""
    R s, "                End If"
    R s, "            Loop"
    R s, "        Else"
    R s, "            Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")"
    R s, "            http.SetTimeouts 5000, 5000, 15000, 15000"
    R s, "            http.Open ""GET"", url, False"
    R s, "            http.setRequestHeader ""Cache-Control"", ""no-cache"""
    R s, "            http.send"
    R s, "        End If"
    R s, "        If Err.Number <> 0 Then"
    R s, "            errore = Err.Description"
    R s, "        ElseIf http.Status <> 200 Then"
    R s, "            errore = ""risposta "" & http.Status"
    R s, "        Else"
    R s, "            Scarica = http.responseText"
    R s, "            Exit Function"
    R s, "        End If"
    R s, "        On Error GoTo 0"
    R s, "    Next tentativo"
    R s, "End Function"
    R s, ""
    CodiceFinestra = s
End Function

Private Sub R(ByRef s As String, ByVal riga As String)
    s = s & riga & vbCrLf
End Sub
