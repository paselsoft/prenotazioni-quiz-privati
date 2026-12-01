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
'   modulo=Home.bas                         (modulo: il nome e' in Attribute VB_Name)
'   finestra=frmRicerca|frmRicerca_codice.txt
'   cartella=QuestaCartellaDiLavoro_codice.txt
' Prima di cambiare qualcosa: scarica e controlla TUTTI i file (se uno manca non
' cambia niente), poi fa una copia di backup del file, poi sostituisce il codice.
' Questo modulo non aggiorna se stesso: quando cambia va reimportato a mano.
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

    Installa righe, versione
End Sub

' ---------------------------------------------------------------- installazione
Private Sub Installa(righe As Collection, ByVal versione As String)
    Dim it As Variant, contenuti As New Collection, testo As String, errore As String, copia As String
    Dim fatti As Long, problemi As String, i As Long

    Application.StatusBar = "Aggiornamento: scarico i file..."
    ' 1. scarica e controlla tutto prima di toccare qualcosa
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
            Application.StatusBar = False
            MsgBox "Aggiornamento interrotto: non riesco a scaricare " & it(1) & " (" & errore & ")." & vbLf & _
                   "Non e' stato cambiato niente.", vbExclamation, TITOLO
            Exit Sub
        End If
        contenuti.Add testo
    Next it

    ' 2. copia di backup
    copia = CopiaDiBackup(versione, errore)
    If Len(errore) > 0 Then
        Application.StatusBar = False
        MsgBox "Aggiornamento interrotto: non riesco a fare la copia di backup (" & errore & ")." & vbLf & _
               "Non e' stato cambiato niente.", vbExclamation, TITOLO
        Exit Sub
    End If

    ' 3. sostituzione del codice
    Application.ScreenUpdating = False
    i = 0
    For Each it In righe
        i = i + 1
        Application.StatusBar = "Aggiornamento: " & it(1) & "..."
        errore = SostituisciCodice(CStr(it(0)), CStr(it(2)), contenuti(i))
        If Len(errore) = 0 Then fatti = fatti + 1 Else problemi = problemi & "- " & it(1) & ": " & errore & vbLf
    Next it
    Application.ScreenUpdating = True
    Application.StatusBar = False

    If Len(problemi) = 0 Then ScriviNome NOME_INSTALLATA, versione
    ThisWorkbook.Save

    If Len(problemi) = 0 Then
        MsgBox "Macro aggiornate alla versione " & versione & " (" & fatti & " file)." & vbLf & vbLf & _
               "Copia di backup: " & copia & vbLf & vbLf & _
               "Chiudi e riapri il file per usare la nuova versione.", vbInformation, TITOLO
    Else
        MsgBox "Aggiornamento incompleto: " & fatti & " file aggiornati, problemi con:" & vbLf & problemi & vbLf & _
               "Il file e' stato salvato. Se qualcosa non funziona, chiudilo e usa la copia di backup:" & vbLf & copia, vbExclamation, TITOLO
    End If
End Sub

' Sostituisce tutto il codice di un componente (lo crea se manca). Restituisce "" o la descrizione dell'errore.
Private Function SostituisciCodice(ByVal tipo As String, ByVal nome As String, ByVal testo As String) As String
    Dim comp As Object, cm As Object, p As Long, q As Long
    On Error GoTo Errore
    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)
    If tipo = "modulo" Then
        ' il nome e' nella prima riga (Attribute VB_Name = "..."), che poi si toglie con le altre righe Attribute
        p = InStr(testo, "Attribute VB_Name = """) + Len("Attribute VB_Name = """)
        q = InStr(p, testo, """")
        nome = Mid$(testo, p, q - p)
        Do While Left$(testo, 10) = "Attribute "
            testo = Mid$(testo, InStr(testo, vbLf) + 1)
        Loop
    ElseIf tipo = "cartella" Then
        nome = ThisWorkbook.CodeName
    End If
    If nome = "modAggiornamento" Then SostituisciCodice = "questo modulo va reimportato a mano": Exit Function

    On Error Resume Next
    Set comp = ThisWorkbook.VBProject.VBComponents(nome)
    On Error GoTo Errore
    If comp Is Nothing Then
        Select Case tipo
            Case "modulo": Set comp = ThisWorkbook.VBProject.VBComponents.Add(1)      ' modulo standard
            Case "finestra": Set comp = ThisWorkbook.VBProject.VBComponents.Add(3)    ' UserForm (vuota: i controlli li crea il codice)
            Case Else: SostituisciCodice = "componente " & nome & " non trovato": Exit Function
        End Select
        comp.Name = nome
    End If
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromString Replace(testo, vbLf, vbCrLf)
    Exit Function
Errore:
    SostituisciCodice = Err.Description
End Function

Private Function CopiaDiBackup(ByVal versione As String, ByRef errore As String) As String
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
