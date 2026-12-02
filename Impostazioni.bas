Attribute VB_Name = "modImpostazioni"
Option Explicit

' ============================================================================
' IMPOSTAZIONI
' Legge i parametri dal foglio "Impostazioni" (colonna A = parametro,
' colonna B = valore). Se il foglio o un parametro manca, usa il valore
' predefinito scritto qui sotto.
'   CreaFoglioImpostazioni -> crea il foglio, oppure aggiunge i parametri nuovi che mancano
' ============================================================================

Public Const FOGLIO_IMPOSTAZIONI As String = "Impostazioni"

Public Const IMP_MARCA_PREFISSO As String = "Prefisso marca operativa in uso"
Public Const IMP_MARCA_ACCETTATI As String = "Prefissi marca operativa accettati"
Public Const IMP_MARCA_CIFRE As String = "Cifre dopo il prefisso"
Public Const IMP_MESI_CONSERVAZIONE As String = "Mesi di conservazione dei dati"
Public Const IMP_PUNTO_VIRGOLA As String = "Aggiungi ; dopo l'email"
Public Const IMP_INTERVALLO_MESI As String = "Intervallo minimo tra due prove: mesi"
Public Const IMP_INTERVALLO_GIORNI As String = "Intervallo minimo tra due prove: giorni in piu'"
Public Const IMP_PROVE_MAX As String = "Prove di teoria per pratica"
Public Const IMP_VALIDITA_MESI As String = "Mesi di validita' della pratica"
Public Const IMP_POSTI_TURNO As String = "Posti privatisti per turno (nuove sedute)"
Public Const IMP_EMAIL_OGGETTO As String = "Email seduta: oggetto"
Public Const IMP_GIORNI_CHIUSURA As String = "Altri giorni di chiusura (niente sedute)"
Public Const IMP_PROMEMORIA_EMAIL As String = "Promemoria email: giorni prima della seduta"
Public Const IMP_AVVISO_SCADENZA As String = "Pratiche in scadenza: giorni di anticipo"
Public Const IMP_PROPONI_PULIZIA As String = "Proponi la pulizia mensile all'apertura"
Public Const IMP_MODALITA_APP As String = "Nascondi barra multifunzione e barra della formula"
Public Const IMP_SOGLIA_POSTI As String = "Avviso posti in esaurimento: soglia posti liberi"
Public Const IMP_POSTI_VICINI As String = "Posti liberi a ridosso: giorni prima della seduta"
Public Const IMP_AGGIORNAMENTI As String = "Controlla aggiornamenti all'apertura"
Public Const IMP_FOGLI_TECNICI As String = "Nascondi le linguette dei fogli tecnici"
Public Const IMP_EMAIL_MODO As String = "Email seduta: apri con"
Public Const IMP_EMAIL_WEB As String = "Email seduta: indirizzo di Outlook sul web"
Public Const IMP_EMAIL_BROWSER As String = "Email seduta: browser per Outlook sul web"
Public Const IMP_EMAIL_CASELLA As String = "Email seduta: casella mittente (condivisa)"
Public Const IMP_EMAIL_TESTO As String = "Email seduta: testo"

Private Const EMAIL_OGGETTO_PREDEFINITO As String = "Convocazione esame di teoria - [DATA]"
Private Const EMAIL_TESTO_PREDEFINITO As String = "Gentile candidata/o,|ricordiamo che [DATA] e' in programma il suo esame di teoria per la patente di guida, nella fascia oraria indicata al momento della prenotazione.|[ISTRUZIONI: documenti da portare, sede, orario di arrivo]|Cordiali saluti|[UFFICIO]"

' Crea il foglio Impostazioni; se esiste gia', aggiunge solo i parametri che mancano.
Public Sub CreaFoglioImpostazioni()
    Dim ws As Worksheet, aggiunti As Long, nuovo As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_IMPOSTAZIONI)
    On Error GoTo 0
    If ws Is Nothing Then
        nuovo = True
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = FOGLIO_IMPOSTAZIONI
        ws.Range("A1").Value = "IMPOSTAZIONI"
        ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Size = 14
        ws.Range("A2").Value = "Modifica solo la colonna B (Valore). Non cambiare i nomi in colonna A."
        ws.Range("A2").Font.Italic = True
        ws.Range("A4:C4").Value = Array("Parametro", "Valore", "Descrizione")
        ws.Range("A4:C4").Font.Bold = True
        ws.Range("A4:C4").Interior.Color = RGB(226, 239, 218)
        ws.Columns("A").ColumnWidth = 42
        ws.Columns("B").ColumnWidth = 16
        ws.Columns("C").ColumnWidth = 95
        ws.Activate
        ActiveWindow.DisplayGridlines = False
    End If
    SbloccaFoglio ws                        ' con il foglio protetto la convalida dei dati non si puo' impostare

    aggiunti = aggiunti + AggiungiParametro(ws, IMP_MARCA_PREFISSO, "01SI", "", _
        "Prefisso proposto nel modulo di prenotazione: basta scrivere le cifre.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_MARCA_ACCETTATI, "01SI;02SI", "", _
        "Prefissi considerati validi, separati da ; (per le marche delle serie precedenti).")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_MARCA_CIFRE, 6, "numero", _
        "Numero di cifre che seguono il prefisso.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_MESI_CONSERVAZIONE, 18, "numero", _
        "Usato dalla pulizia mensile (PulisciStorico): si eliminano le prenotazioni con esame piu' vecchio.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_PUNTO_VIRGOLA, "SI", "SINO", _
        "SI = l'email viene salvata con ; finale (comodo per incollare gli indirizzi in Outlook). NO = senza.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_INTERVALLO_MESI, 1, "numero", _
        "Tra due prove della stessa persona devono passare almeno questi mesi...")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_INTERVALLO_GIORNI, 1, "numero0", _
        "...piu' questi giorni (1 mese e 1 giorno: dopo una prova del 10/01 la successiva non prima dell'11/02).")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_PROVE_MAX, 2, "numero", _
        "Numero massimo di prove di teoria per la stessa pratica: raggiunto il massimo, la prenotazione si blocca.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_VALIDITA_MESI, 6, "numero", _
        "Validita' della pratica dalla data di registrazione: le prove devono cadere entro la scadenza.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_POSTI_TURNO, 3, "posti", _
        "Valore proposto quando apri una nuova seduta (3 o 4). Per una seduta gia' aperta usa il pulsante ""Posti seduta"".")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_EMAIL_OGGETTO, EMAIL_OGGETTO_PREDEFINITO, "", _
        "Oggetto dell'email ai candidati di una seduta. [DATA] diventa la data della seduta (es. venerdi' 27/11/2026).")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_EMAIL_TESTO, EMAIL_TESTO_PREDEFINITO, "", _
        "Testo dell'email. [DATA] diventa la data della seduta. Per andare a capo nella cella: Alt+Invio. Completa le parti tra parentesi quadre.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_GIORNI_CHIUSURA, "", "", _
        "Giorni senza sedute oltre alle festivita' nazionali (che il file calcola da solo). Separati da ; . gg/mm = ogni anno (es. 24/06 per il patrono), gg/mm/aaaa = solo quella data (es. 02/01/2027).")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_PROMEMORIA_EMAIL, 3, "numero", _
        "Quanti giorni prima della seduta la Home segnala in rosso l'email ai candidati non ancora inviata.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_AVVISO_SCADENZA, 45, "numero", _
        "Il foglio Scadenze elenca i candidati con la pratica che scade entro questi giorni, prove ancora disponibili e nessuna prova prenotata.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_PROPONI_PULIZIA, "SI", "SINO", _
        "SI = all'apertura del file, se la pulizia mensile e' da fare, il file la propone (una volta al giorno). NO = solo l'avviso sulla Home.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_MODALITA_APP, "SI", "SINO", _
        "SI = il file si apre come un'app, senza barra multifunzione e barra della formula (tornano negli altri file). Ctrl+Maiusc+B le mostra o le nasconde.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_SOGLIA_POSTI, 10, "numero", _
        "Se i posti liberi di tutte le sedute aperte scendono sotto questo numero, la Home avvisa in rosso di aprire nuove sedute.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_POSTI_VICINI, 7, "numero", _
        "Se una seduta entro questi giorni ha ancora posti liberi, la Home avvisa e il foglio Scadenze evidenzia in verde i candidati in scadenza che possono prenderli.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_AGGIORNAMENTI, "SI", "SINO", _
        "SI = all'apertura il file controlla su GitHub se ci sono macro nuove e chiede se installarle. NO = solo a mano (Alt+F8 > AggiornaMacro).")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_FOGLI_TECNICI, "SI", "SINO", _
        "SI = Registro pulizie, Registro operazioni, Impostazioni e Verifica non hanno la linguetta in basso: si aprono dalla Home. Alt+F8 > MostraFogliTecnici le rimostra fino alla chiusura.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_EMAIL_MODO, "WEB", "EMAILMODO", _
        "Pulsante ""Apri email"" della finestra Email: WEB = Outlook sul web nel browser, OUTLOOK = Outlook installato sul PC (classico), PREDEFINITO = programma di posta predefinito di Windows.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_EMAIL_WEB, "https://outlook.cloud.microsoft", "", _
        "Indirizzo della posta sul web usato con WEB: solo l'inizio (es. https://outlook.cloud.microsoft), senza /mail/...")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_EMAIL_BROWSER, "EDGE", "BROWSER", _
        "Browser in cui aprire Outlook sul web: EDGE o CHROME (anche se il predefinito e' un altro), PREDEFINITO = il browser predefinito di Windows.")
    aggiunti = aggiunti + AggiungiParametro(ws, IMP_EMAIL_CASELLA, "patenti.upsi@mit.gov.it", "", _
        "Con WEB: il messaggio si apre gia' con questa casella nel campo Da (serve il permesso di invio sulla casella condivisa). Vuoto = la casella personale di chi usa il file.")

    RiproteggiFoglio ws
    ThisWorkbook.Save
    If nuovo Then
        MsgBox "Foglio ""Impostazioni"" creato.", vbInformation, "Impostazioni"
    ElseIf aggiunti > 0 Then
        MsgBox "Aggiunti " & aggiunti & " parametri nuovi in fondo al foglio ""Impostazioni""." & vbLf & _
               "Controlla i valori proposti.", vbInformation, "Impostazioni"
        ws.Visible = xlSheetVisible
        ws.Activate
    Else
        MsgBox "Il foglio ""Impostazioni"" contiene gia' tutti i parametri.", vbInformation, "Impostazioni"
    End If
End Sub

' Aggiunge in fondo una riga per il parametro, se non c'e' gia'. Restituisce 1 se l'ha aggiunta.
Private Function AggiungiParametro(ws As Worksheet, ByVal nome As String, ByVal valore As Variant, _
                                   ByVal tipo As String, ByVal descrizione As String) As Long
    Dim r As Long
    If Not ws.Columns(1).Find(What:=nome, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False) Is Nothing Then Exit Function
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < 5 Then r = 5
    ws.Cells(r, 1).Value = nome
    If VarType(valore) = vbString Then
        ws.Cells(r, 2).NumberFormat = "@"          ' testo (es. 01SI): niente conversioni automatiche
        If InStr(valore, "|") > 0 Then
            ws.Cells(r, 2).Value = Replace(CStr(valore), "|", vbLf & vbLf)   ' testo su piu' righe
            ws.Cells(r, 2).WrapText = True
            ws.Cells(r, 2).HorizontalAlignment = xlLeft
            ws.Columns(2).ColumnWidth = 60
        Else
            ws.Cells(r, 2).Value = CStr(valore)
        End If
    Else
        ws.Cells(r, 2).Value = valore              ' numeri come numeri
    End If
    ws.Cells(r, 3).Value = descrizione
    ws.Cells(r, 3).WrapText = True
    With ws.Cells(r, 2)
        If Not .WrapText Then .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(255, 255, 204)       ' celle modificabili in giallo chiaro
        .Borders.LineStyle = xlContinuous
        .Validation.Delete
        Select Case tipo
            Case "numero"
                .Validation.Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="1", Formula2:="120"
                .Validation.ErrorMessage = "Inserisci un numero intero da 1 a 120."
            Case "numero0"
                .Validation.Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="0", Formula2:="60"
                .Validation.ErrorMessage = "Inserisci un numero intero da 0 a 60."
            Case "posti"
                .Validation.Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="1", Formula2:="4"
                .Validation.ErrorMessage = "Inserisci un numero da 1 a 4."
            Case "BROWSER"
                .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="EDGE,CHROME,PREDEFINITO"
            Case "EMAILMODO"
                .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="WEB,OUTLOOK,PREDEFINITO"
            Case "SINO"
                .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="SI,NO"
        End Select
    End With
    AggiungiParametro = 1
End Function

' Valore di un parametro (testo), oppure il predefinito se manca
Public Function Impostazione(ByVal nome As String, ByVal predefinito As String) As String
    Dim ws As Worksheet, trovata As Range
    Impostazione = predefinito
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOGLIO_IMPOSTAZIONI)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Set trovata = ws.Columns(1).Find(What:=nome, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If trovata Is Nothing Then Exit Function
    If IsError(trovata.Offset(0, 1).Value) Then Exit Function
    If Len(Trim$(CStr(trovata.Offset(0, 1).Value))) > 0 Then Impostazione = Trim$(CStr(trovata.Offset(0, 1).Value))
End Function

' ----------------------------------------------------------- marca operativa
Public Function MarcaPrefisso() As String
    MarcaPrefisso = UCase$(Replace(Impostazione(IMP_MARCA_PREFISSO, "01SI"), " ", ""))
End Function

Public Function MarcaCifre() As Long
    MarcaCifre = Val(Impostazione(IMP_MARCA_CIFRE, "6"))
    If MarcaCifre < 1 Then MarcaCifre = 6
End Function

Private Function MarcaPrefissiAccettati() As Variant
    Dim s As String
    s = UCase$(Replace(Replace(Impostazione(IMP_MARCA_ACCETTATI, "01SI;02SI"), ",", ";"), " ", ""))
    If InStr(";" & s & ";", ";" & MarcaPrefisso() & ";") = 0 Then s = s & ";" & MarcaPrefisso()
    MarcaPrefissiAccettati = Split(s, ";")
End Function

' Normalizza: maiuscolo, senza spazi; se sono state scritte solo le cifre aggiunge il prefisso in uso
Public Function MarcaNormalizzata(ByVal marca As String) As String
    marca = UCase$(Replace(Trim$(marca), " ", ""))
    If Len(marca) = MarcaCifre() And marca Like String$(MarcaCifre(), "#") Then marca = MarcaPrefisso() & marca
    MarcaNormalizzata = marca
End Function

Public Function MarcaValida(ByVal marca As String) As Boolean
    Dim p As Variant
    For Each p In MarcaPrefissiAccettati()
        If Len(p) > 0 Then
            If Left$(marca, Len(p)) = p Then
                If Len(marca) = Len(p) + MarcaCifre() Then
                    If Mid$(marca, Len(p) + 1) Like String$(MarcaCifre(), "#") Then MarcaValida = True: Exit Function
                End If
            End If
        End If
    Next p
End Function

' Testo per i messaggi, es. "01SI o 02SI + 6 cifre"
Public Function MarcaFormatoTesto() As String
    Dim p As Variant, s As String
    For Each p In MarcaPrefissiAccettati()
        If Len(p) > 0 Then s = s & IIf(Len(s) > 0, " o ", "") & p
    Next p
    MarcaFormatoTesto = s & " + " & MarcaCifre() & " cifre"
End Function

' ----------------------------------------------------------- altri parametri
Public Function MesiConservazione() As Long
    MesiConservazione = Val(Impostazione(IMP_MESI_CONSERVAZIONE, "18"))
    If MesiConservazione < 1 Then MesiConservazione = 18
End Function

Public Function AggiungiPuntoVirgola() As Boolean
    AggiungiPuntoVirgola = (UCase$(Left$(Impostazione(IMP_PUNTO_VIRGOLA, "SI"), 1)) <> "N")
End Function

' ----------------------------------------------------------- prove di teoria
Public Function IntervalloMesi() As Long
    IntervalloMesi = Val(Impostazione(IMP_INTERVALLO_MESI, "1"))
End Function

Public Function IntervalloGiorni() As Long
    IntervalloGiorni = Val(Impostazione(IMP_INTERVALLO_GIORNI, "1"))
End Function

Public Function ProveMassime() As Long
    ProveMassime = Val(Impostazione(IMP_PROVE_MAX, "2"))
    If ProveMassime < 1 Then ProveMassime = 2
End Function

Public Function MesiValiditaPratica() As Long
    MesiValiditaPratica = Val(Impostazione(IMP_VALIDITA_MESI, "6"))
    If MesiValiditaPratica < 1 Then MesiValiditaPratica = 6
End Function

' ----------------------------------------------------------- posti
Public Function PostiPredefiniti() As Long
    PostiPredefiniti = Val(Impostazione(IMP_POSTI_TURNO, "3"))
    If PostiPredefiniti < 1 Or PostiPredefiniti > 4 Then PostiPredefiniti = 3
End Function

' ----------------------------------------------------------- email della seduta
Public Function GiorniAvvisoScadenza() As Long
    GiorniAvvisoScadenza = Val(Impostazione(IMP_AVVISO_SCADENZA, "45"))
    If GiorniAvvisoScadenza < 1 Then GiorniAvvisoScadenza = 45
End Function

Public Function ProponiPuliziaAttiva() As Boolean
    ProponiPuliziaAttiva = (UCase$(Left$(Impostazione(IMP_PROPONI_PULIZIA, "SI"), 1)) <> "N")
End Function

Public Function ModalitaAppAttiva() As Boolean
    ModalitaAppAttiva = (UCase$(Left$(Impostazione(IMP_MODALITA_APP, "SI"), 1)) <> "N")
End Function

Public Function SogliaPostiLiberi() As Long
    SogliaPostiLiberi = Val(Impostazione(IMP_SOGLIA_POSTI, "10"))
    If SogliaPostiLiberi < 1 Then SogliaPostiLiberi = 10
End Function

Public Function GiorniPostiVicini() As Long
    GiorniPostiVicini = Val(Impostazione(IMP_POSTI_VICINI, "7"))
    If GiorniPostiVicini < 1 Then GiorniPostiVicini = 7
End Function

Public Function GiorniPromemoriaEmail() As Long
    GiorniPromemoriaEmail = Val(Impostazione(IMP_PROMEMORIA_EMAIL, "3"))
    If GiorniPromemoriaEmail < 0 Then GiorniPromemoriaEmail = 3
End Function

Public Function EmailOggetto(ByVal d As Date) As String
    EmailOggetto = Replace(Impostazione(IMP_EMAIL_OGGETTO, EMAIL_OGGETTO_PREDEFINITO), "[DATA]", Format$(d, "dddd dd/mm/yyyy"))
End Function

Public Function EmailTesto(ByVal d As Date) As String
    Dim t As String
    t = Impostazione(IMP_EMAIL_TESTO, Replace(EMAIL_TESTO_PREDEFINITO, "|", vbLf & vbLf))
    t = Replace(t, vbCrLf, vbLf)
    EmailTesto = Replace(Replace(t, "[DATA]", Format$(d, "dddd dd/mm/yyyy")), vbLf, vbCrLf)
End Function
