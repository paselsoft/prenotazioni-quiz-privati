Attribute VB_Name = "modIstruzioni"
Option Explicit

' ============================================================================
' FOGLIO ISTRUZIONI
'   CreaFoglioIstruzioni -> crea (o riscrive) il foglio "Istruzioni" con la
'                           guida rapida (Home in stile app, Settimana, Sedute aperte,
'                           finestre). Dalla Home si apre con la voce "Istruzioni".
'   AggiornaIstruzioni   -> all'apertura del foglio (Questa_cartella_di_lavoro): se le
'                           macro sono state aggiornate riscrive la guida, senza messaggi
' Nel testo i segni {a} {e} {i} {o} {u} {E} {<} {>} diventano a' e' i' o' u'
' accentate, E' maiuscola e le virgolette basse (il codice VBA resta ASCII).
' ============================================================================

Public Const FOGLIO_ISTRUZIONI As String = "Istruzioni"
Private Const CELLA_VERSIONE As String = "Z1"       ' versione delle macro che ha scritto la guida (testo nascosto)

Public Sub CreaFoglioIstruzioni()
    ScriviIstruzioni False
End Sub

' All'apertura del foglio: guida riscritta se e' di una versione precedente delle macro
Public Sub AggiornaIstruzioni()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_ISTRUZIONI)
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Range(CELLA_VERSIONE).Value) <> VERSIONE_MACRO And Not ThisWorkbook.ReadOnly Then
        ScriviIstruzioni True
    Else
        NascondiSelezione ws
    End If
End Sub

Private Sub ScriviIstruzioni(ByVal silenzioso As Boolean)
    Dim ws As Worksheet, home As Worksheet, dopo As Worksheet, r As Long, n As Variant, eventi As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_ISTRUZIONI)
    Set home = ThisWorkbook.Worksheets("Home")
    For Each n In Array("Sedute aperte", "Settimana", "Home")      ' posizione: dopo l'ultimo di questi fogli
        If dopo Is Nothing Then Set dopo = ThisWorkbook.Worksheets(CStr(n))
    Next n
    On Error GoTo 0
    eventi = Application.EnableEvents
    Application.EnableEvents = False                    ' niente AggiornaIstruzioni mentre si scrive
    Application.ScreenUpdating = False
    If ws Is Nothing Then
        If dopo Is Nothing Then
            Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        Else
            Set ws = ThisWorkbook.Worksheets.Add(After:=dopo)
        End If
        ws.Name = FOGLIO_ISTRUZIONI
    End If
    ws.Unprotect Password:=""
    ws.Cells.Clear
    ws.Hyperlinks.Delete
    ws.Rows.RowHeight = ws.StandardHeight              ' azzera le altezze lasciate dalla versione precedente
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10.5
    ws.Cells.Interior.Color = RGB(243, 245, 248)
    ws.Cells.VerticalAlignment = xlTop
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 5
    ws.Columns("C").ColumnWidth = 120
    ws.Columns("D").ColumnWidth = 3

    r = 2
    If Not home Is Nothing Then
        ws.Hyperlinks.Add Anchor:=ws.Cells(1, 2), Address:="", SubAddress:="'Home'!A1", TextToDisplay:=Accenti("{<} Home")
        StileLink ws.Cells(1, 2)
    End If
    Riga ws, r, "T", "Istruzioni"
    Riga ws, r, "P", "Guida rapida. I dati si modificano sempre da pulsanti e finestre: i fogli sono protetti contro le modifiche a mano."

    Riga ws, r, "H", "La Home"
    Riga ws, r, "S", "All'apertura il file salva il backup del giorno e mostra la Home, che si aggiorna da sola ogni volta che ci torni."
    Riga ws, r, "S", "Il file si apre come un'app, senza barra multifunzione e barra della formula: Ctrl+Maiusc+B le mostra o le nasconde (negli altri file restano visibili)."
    Riga ws, r, "S", "Barra laterale blu: Home, Prenota, Cerca, Calendario, Sedute aperte, Scadenze, Email, Nuove sedute, Verifica, Istruzioni, Impostazioni."
    Riga ws, r, "S", "Riquadri in alto: prossima seduta, prenotazioni future, posti liberi, incongruenze; un clic apre il dettaglio (settimana, Cerca, Sedute aperte, Verifica). Sotto: prossime sedute (clic su {<}Apri{>} per vederle nel Calendario), Avvisi e Azioni rapide."
    Riga ws, r, "S", "Dopo prenotazioni, spostamenti, annullamenti e modifiche compare in alto una fascia verde di conferma, che sparisce da sola (un clic la chiude subito)."
    Riga ws, r, "S", "Tasti rapidi: Ctrl+Maiusc+N nuova prenotazione, Ctrl+Maiusc+F Cerca, Ctrl+Maiusc+H Home, Ctrl+Maiusc+B barre di Excel."
    Riga ws, r, "S", "Registro pulizie, Registro operazioni, Impostazioni e Verifica non hanno la linguetta in basso: si aprono dalla Home. Per vederle tutte: Alt+F8 > MostraFogliTecnici (fino alla chiusura del file)."
    Riga ws, r, "S", "Avvisi in rosso: email da inviare per una seduta vicina, posti liberi in esaurimento (soglia nel foglio Impostazioni: apri nuove sedute), file aperto da un collega."

    Riga ws, r, "H", "Prenotare un candidato"
    Riga ws, r, "1", "Apri la finestra: {<}+ Nuova prenotazione{>} o {<}Prenota{>} nella Home (o Ctrl+Maiusc+N); oppure clic su un posto {<}libero{>} nel foglio Settimana o su un turno libero in Sedute aperte (seduta, turno e posto sono gi{a} scelti)."
    Riga ws, r, "2", "Candidato gi{a} presente: nel pannello {<}1. Candidato{>} scrivi le prime lettere del cognome (o almeno 4 cifre del telefono) e sceglilo dalla lista (nome, telefono, email e pratica si compilano). Candidato nuovo: {<}+ Nuovo candidato{>} e scrivi i dati a destra."
    Riga ws, r, "3", "Scrivi le 6 cifre della marca operativa. Nella {<}Registrazione pratica{>} c'{e} gi{a} la data di oggi: cambiala se la pratica {e} di un altro giorno (accanto compare la scadenza)."
    Riga ws, r, "4", "Il riquadro azzurro mostra la {<}Prima data utile{>}: premi {<}Usa questa data{>} oppure scegli la seduta dall'elenco."
    Riga ws, r, "5", "Scegli il turno con i pulsanti (quelli completi sono disattivati): il turno scelto diventa blu e compare la postazione."
    Riga ws, r, "6", "Premi {<}Prenota{>}, controlla il riepilogo e conferma."

    Riga ws, r, "H", "Vedere le sedute"
    Riga ws, r, "S", "{<}Calendario{>} (Home) apre il foglio Settimana: una scheda per seduta. Nome in azzurro = prenotato (clic: lo mostra nel Calendario); {<}libero{>} in verde = clic per prenotare; grigio = postazione non attiva."
    Riga ws, r, "S", "Nel foglio Settimana: frecce < e > e {<}Oggi{>} per cambiare settimana, {<}Stampa{>} per l'anteprima, {<}Calendario{>} per quello completo."
    Riga ws, r, "S", "La seduta di oggi ha il bordo blu e l'etichetta {<}OGGI{>}; le altre schede dicono {<}Domani{>}, {<}Tra N giorni{>} o {<}Passata{>}."
    Riga ws, r, "S", "{<}Sedute aperte{>}: tutte le sedute future con almeno un posto libero, con i posti di ogni turno e lo stato dell'email. Clic su un turno libero per prenotare, su {<}Settimana >{>} per vedere la settimana."
    Riga ws, r, "S", "Sotto la tabella di Sedute aperte c'{e} il dettaglio di ogni seduta aperta, come nel foglio Settimana: cognomi per turno e postazione, clic su {<}libero{>} per prenotare."

    Riga ws, r, "H", "Cercare, modificare, spostare o annullare"
    Riga ws, r, "S", "Premi {<}Cerca{>} (Home, Settimana o Sedute aperte), cerca per cognome, nome, marca o telefono e seleziona la prenotazione."
    Riga ws, r, "S", "{<}Modifica dati{>}: cognome, nome, telefono, email, marca, registrazione pratica (data e ora si cambiano con {<}Sposta{>})."
    Riga ws, r, "S", "{<}Sposta{>}: scegli nuova seduta e turno, poi premi {<}Sposta{>}.   {<}Annulla prenotazione{>}: elimina la prenotazione e libera il posto."
    Riga ws, r, "S", "{<}Mostra nel Calendario{>} (o doppio clic sulla riga) e {<}Mostra nell'elenco{>} portano alla prenotazione."
    Riga ws, r, "S", "Cerca trova anche i cognomi scritti solo nel Calendario, senza prenotazione in elenco: hanno nome {<}(solo nel Calendario){>}. Sposta, Modifica e Mostra nell'elenco propongono di completare la prenotazione (seduta e turno gi{a} scelti); Annulla libera il posto."

    Riga ws, r, "H", "Sedute"
    Riga ws, r, "S", "{<}Nuove sedute{>} (Home): S{i} = tutti i marted{i} e venerd{i} fino alla data che scegli; No = una sola seduta. Festivit{a} e giorni di chiusura sono saltati da soli."
    Riga ws, r, "S", "Giorni di chiusura in pi{u} (patrono, ponti): foglio Impostazioni, ""Altri giorni di chiusura"" (es. 24/06; 02/01/2027)."
    Riga ws, r, "S", "{<}Posti seduta{>} (nel Calendario, cliccando prima su un turno della seduta): passa da 3 a 4 posti o viceversa."
    Riga ws, r, "S", "Seduta creata per errore: clicca su un suo turno nel Calendario, poi Alt+F8 > EliminaSeduta (solo se non ha prenotazioni)."
    Riga ws, r, "S", "Pi{u} sedute aperte per errore: Alt+F8 > EliminaSeduteDal, scrivi la data della prima da togliere (solo se sono tutte vuote)."

    Riga ws, r, "H", "Email ai candidati di una seduta"
    Riga ws, r, "S", "Qualche giorno prima: {<}Email{>} (Home) apre gi{a} la prossima seduta da avvisare. {<}Apri email{>} apre il nuovo messaggio in Outlook sul web con oggetto e testo e copia gli indirizzi: clic nel campo Ccn, Ctrl+V, controlla e premi Invia."
    Riga ws, r, "S", "Se mancano 3 giorni o meno e l'email non {e} partita, la Home lo segnala in rosso in cima agli Avvisi."
    Riga ws, r, "S", "Se l'email non si apre (o il testo {e} troppo lungo): {<}Copia indirizzi{>}, {<}Copia oggetto{>} e {<}Copia testo{>} e incolla in Outlook. Chi non ha l'email {e} segnalato: va avvisato per telefono. Come aprire l'email si sceglie nel foglio Impostazioni."
    Riga ws, r, "S", "Dopo l'invio premi {<}Segna come inviata{>}: Home, Settimana e Sedute aperte mostreranno {<}Email inviata{>}."

    Riga ws, r, "H", "Controlli e manutenzione"
    Riga ws, r, "S", "Se la Home segnala incongruenze: {<}Verifica{>}. Nel foglio Verifica (si aggiorna ogni volta che lo apri): {<}Vai{>} mostra il punto, le due correzioni accanto lo sistemano (chiedono conferma)."
    Riga ws, r, "S", "Pulizia mensile: quando {e} il momento il file la propone all'apertura (S{i} = subito, No = domani); a mano: Alt+F8 > PulisciStorico."
    Riga ws, r, "S", "{<}Pratiche in scadenza{>} (Home, Azioni rapide): candidati con la pratica che scade presto e nessuna prova prenotata, con la prima data utile."
    Riga ws, r, "S", "Se una seduta dei prossimi " & GiorniPostiVicini() & " giorni ha ancora posti liberi, la Home lo avvisa e in Pratiche in scadenza i candidati che possono prenderli sono in verde: chiamali per primi."
    Riga ws, r, "S", "Se all'apertura compare {<}SOLA LETTURA{>}, il file lo sta usando il collega indicato: puoi consultare, non modificare. Riapri quando lo ha chiuso."
    Riga ws, r, "S", "Copia di sicurezza in pi{u}: Alt+F8 > BackupOra. I backup giornalieri sono nella cartella Backup accanto al file (ultime 15 copie)."
    Riga ws, r, "S", "Correzione a mano di un foglio: Alt+F8 > SbloccaFogli, correggi, poi Alt+F8 > ProteggiFogliOra (o riapri il file)."

    Riga ws, r, "H", "Aggiornamento delle macro"
    Riga ws, r, "S", "All'apertura il file controlla se ci sono macro nuove e chiede se installarle (No = te lo richiede domani). A mano: Alt+F8 > AggiornaMacro."
    Riga ws, r, "S", "Con S{i} si apre la finestra {<}Aggiornamento macro{>} con i passaggi e la barra di avanzamento: prima viene fatta una copia del file nella cartella Backup. Alla fine premi {<}Riapri il file{>}: il file si chiude e si riapre con le macro nuove. Per reinstallare la stessa versione: Alt+F8 > ReinstallaMacro."
    Riga ws, r, "S", "Serve l'opzione di Excel {<}Considera attendibile l'accesso al modello a oggetti dei progetti VBA{>} (File > Opzioni > Centro protezione > Impostazioni macro). Il controllo si spegne nel foglio Impostazioni."

    Riga ws, r, "H", "Regole"
    Riga ws, r, "S", "Marca operativa: prefisso in uso + 6 cifre. Pratica valida 6 mesi dalla registrazione, al massimo 2 prove."
    Riga ws, r, "S", "Tra una prova e la successiva devono passare almeno 1 mese e 1 giorno."
    Riga ws, r, "S", "Prefisso della marca, posti, regole, testo dell'email e backup si cambiano nel foglio Impostazioni (colonna B)."
    r = r + 1

    If Not home Is Nothing Then
        ws.Hyperlinks.Add Anchor:=ws.Cells(r, 2), Address:="", SubAddress:="'Home'!A1", TextToDisplay:=Accenti("{<} Torna alla Home")
        StileLink ws.Cells(r, 2)
        ' il vecchio link "Istruzioni" in H3 della Home non serve piu' (c'e' la voce nella barra laterale)
        home.Unprotect Password:=""
        If home.Range("H3").Hyperlinks.Count > 0 Then
            home.Range("H3").Hyperlinks.Delete
            home.Range("H3").ClearContents
        End If
        RiproteggiFoglio home
    End If

    ws.Range(CELLA_VERSIONE).NumberFormat = "@"
    ws.Range(CELLA_VERSIONE).Value = VERSIONE_MACRO
    ws.Range(CELLA_VERSIONE).Font.Color = RGB(243, 245, 248)
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, Scenarios:=True
    NascondiSelezione ws                               ' bordo della cella selezionata fuori vista (modHome)
    Application.ScreenUpdating = True
    Application.EnableEvents = eventi
    If silenzioso Then Exit Sub
    ThisWorkbook.Save
    MsgBox "Foglio ""Istruzioni"" aggiornato." & IIf(home Is Nothing, "", vbLf & "Dalla Home si apre con la voce ""Istruzioni"" della barra laterale."), vbInformation, "Istruzioni"
End Sub

' Link con l'aspetto di un pulsante di testo (blu, senza sottolineatura)
Private Sub StileLink(cella As Range)
    cella.Font.Name = "Segoe UI"
    cella.Font.Size = 10
    cella.Font.Bold = True
    cella.Font.Underline = xlUnderlineStyleNone
    cella.Font.Color = RGB(31, 78, 121)
End Sub

Private Sub Riga(ws As Worksheet, ByRef r As Long, ByVal stile As String, ByVal testo As String)
    Select Case stile
        Case "T"
            ws.Rows(r).RowHeight = 34
            ws.Cells(r, 2).Value = Accenti(testo)
            ws.Cells(r, 2).Font.Size = 20
            ws.Cells(r, 2).Font.Bold = True
            ws.Cells(r, 2).Font.Color = RGB(22, 58, 92)
            ws.Cells(r, 2).VerticalAlignment = xlCenter
        Case "H"
            r = r + 1
            ws.Rows(r).RowHeight = 24
            ws.Cells(r, 2).Value = Accenti(testo)
            ws.Cells(r, 2).Font.Size = 13
            ws.Cells(r, 2).Font.Bold = True
            ws.Cells(r, 2).Font.Color = RGB(22, 58, 92)
            ws.Cells(r, 2).VerticalAlignment = xlBottom
            With ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Color = RGB(201, 211, 223)
            End With
        Case "P"
            ws.Cells(r, 2).Value = Accenti(testo)
            ws.Cells(r, 2).Font.Color = RGB(91, 101, 115)
        Case "S"
            ws.Cells(r, 2).Value = ChrW(8226)
            ws.Cells(r, 2).HorizontalAlignment = xlCenter
            ws.Cells(r, 2).Font.Color = RGB(31, 78, 121)
            ws.Cells(r, 3).Value = Accenti(testo)
            ws.Cells(r, 3).WrapText = True
            ws.Rows(r).AutoFit
        Case Else                                  ' passo numerato
            ws.Cells(r, 2).Value = stile & "."
            ws.Cells(r, 2).HorizontalAlignment = xlCenter
            ws.Cells(r, 2).Font.Bold = True
            ws.Cells(r, 2).Font.Color = RGB(31, 78, 121)
            ws.Cells(r, 3).Value = Accenti(testo)
            ws.Cells(r, 3).WrapText = True
            ws.Rows(r).AutoFit
    End Select
    r = r + 1
End Sub

Private Function Accenti(ByVal s As String) As String
    s = Replace(s, "{a}", ChrW(224))
    s = Replace(s, "{e}", ChrW(232))
    s = Replace(s, "{i}", ChrW(236))
    s = Replace(s, "{o}", ChrW(242))
    s = Replace(s, "{u}", ChrW(249))
    s = Replace(s, "{E}", ChrW(200))
    s = Replace(s, "{<}", ChrW(171))
    s = Replace(s, "{>}", ChrW(187))
    Accenti = s
End Function
