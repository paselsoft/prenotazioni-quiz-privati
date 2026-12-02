Attribute VB_Name = "modArchiviaPrenotazione"
Option Explicit

' ============================================================================
' ARCHIVIA PRENOTAZIONE - versione completa di Macro4, con validazioni
'
' Il nome resta "Macro4" cosi' il pulsante "Archivia prenotazione esame"
' della Maschera continua a funzionare senza modifiche.
' PRIMA DI IMPORTARE: cancellare la vecchia "Sub Macro4 ... End Sub" dal Modulo1,
' altrimenti Excel segnala "nome ambiguo".
'
' Controlli:
'   BLOCCANTI  marca nel formato del foglio Impostazioni, cognome, nome, telefono,
'              email valida (se presente), data e ora esame, data non passata,
'              stessa persona gia' prenotata per lo stesso giorno
'   AVVISI     (si puo' proseguire) marca gia' usata, persona con un'altra
'              prenotazione futura, cognome non trovato nel Calendario in quel
'              turno, email mancante, esame oltre 2 anni
' Scrive solo VALORI (niente formule ne' link), la data di prenotazione e'
' sempre quella del giorno, e registra operatore e ora di inserimento (I, J).
' ============================================================================

' Il ";" in fondo all'email e il formato della marca operativa si impostano
' nel foglio "Impostazioni" (modulo modImpostazioni).

Private Const FOGLIO_MASCHERA As String = "Maschera"
Private Const FOGLIO_ELENCO As String = "Elenco Candidati"
Private Const FOGLIO_CALENDARIO As String = "Calendario"

Public Sub Macro4()
    ArchiviaDaMaschera
End Sub

' Restituisce True se la prenotazione e' stata scritta in Elenco Candidati.
' Usata dal pulsante della Maschera (Macro4) e dal modulo di prenotazione guidato.
Public Function ArchiviaDaMaschera() As Boolean
    Dim m As Worksheet, wsEl As Worksheet
    Dim marca As String, cognome As String, nome As String, telefono As String, email As String
    Dim dataEsame As Date, oraEsame As Double
    Dim errori As String, avvisi As String, msg As String
    Dim altre As String, riga As Long
    Dim passo As String, scritto As Boolean, bloccoProve As String, avvisoProve As String
    Dim dataPratica As Date, bloccoPratica As String

    Set m = ThisWorkbook.Worksheets(FOGLIO_MASCHERA)
    Set wsEl = ThisWorkbook.Worksheets(FOGLIO_ELENCO)

    ' ---------------- Lettura e normalizzazione ----------------
    If VarType(m.Range("A5").Value) = vbDate Then
        errori = errori & "- Marca operativa: Excel l'ha trasformata in data/ora. Riscrivila." & vbLf
    Else
        marca = MarcaNormalizzata(CStr(m.Range("A5").Value))   ' se ci sono solo le cifre aggiunge il prefisso in uso
    End If
    cognome = PulisciNome(m.Range("C5").Value)
    nome = PulisciNome(m.Range("D5").Value)
    telefono = PulisciTelefono(CStr(m.Range("E5").Value))
    email = LCase$(Trim$(Replace(Replace(CStr(m.Range("F5").Value), ";", ""), " ", "")))

    ' ---------------- Controlli bloccanti ----------------
    If Len(marca) = 0 And Len(errori) = 0 Then
        errori = errori & "- Marca operativa obbligatoria" & vbLf
    ElseIf Len(marca) > 0 And Not MarcaValida(marca) Then
        errori = errori & "- Marca operativa """ & marca & """: formato atteso " & MarcaFormatoTesto() & vbLf
    End If
    If Len(cognome) = 0 Then errori = errori & "- Cognome obbligatorio" & vbLf
    If Len(nome) = 0 Then errori = errori & "- Nome obbligatorio" & vbLf
    If Len(telefono) = 0 Then
        errori = errori & "- Telefono obbligatorio" & vbLf
    ElseIf telefono = "?" Then
        errori = errori & "- Telefono non valido: 9-11 cifre (due numeri: separarli con /)" & vbLf
    End If
    If Len(email) > 0 And Not EmailValida(email) Then errori = errori & "- Email non valida" & vbLf

    If VarType(m.Range("G5").Value) <> vbDate Then
        errori = errori & "- Data esame mancante: usa ""Prenota Candidato"" dal Calendario" & vbLf
    Else
        dataEsame = Int(CDate(m.Range("G5").Value))
        If dataEsame < Date Then errori = errori & "- La data esame (" & Format$(dataEsame, "dd/mm/yyyy") & ") e' gia' passata" & vbLf
    End If
    If Not IsNumeric(m.Range("H5").Value2) Or Len(Trim$(CStr(m.Range("H5").Value2))) = 0 Then
        errori = errori & "- Ora esame mancante" & vbLf
    Else
        oraEsame = CDbl(m.Range("H5").Value2) - Int(CDbl(m.Range("H5").Value2))
        If oraEsame <= 0 Then errori = errori & "- Ora esame non valida" & vbLf
    End If

    If Len(errori) = 0 Then
        If StessaPersonaStessaData(wsEl, cognome, nome, dataEsame) Then
            errori = errori & "- " & cognome & " " & nome & " e' gia' prenotato/a per il " & Format$(dataEsame, "dd/mm/yyyy") & vbLf
        End If
    End If

    If Len(errori) > 0 Then
        MsgBox "Prenotazione NON archiviata. Correggi:" & vbLf & vbLf & errori, vbExclamation, "Dati da correggere"
        Exit Function
    End If

    ' ---------------- Prove di teoria: intervallo minimo e numero di prove ----------------
    ' data di registrazione della pratica (Maschera I5, scritta dal modulo di prenotazione; vuota = cercata nelle altre prenotazioni)
    If VarType(m.Range("I5").Value) = vbDate Then dataPratica = Int(CDbl(m.Range("I5").Value))
    ControllaProve cognome, nome, dataEsame, 0, dataPratica, bloccoProve, bloccoPratica, avvisoProve
    If Len(bloccoPratica) > 0 Then
        MsgBox "Prenotazione NON archiviata per " & cognome & " " & nome & ":" & vbLf & vbLf & bloccoPratica, vbExclamation, "Pratica"
        Exit Function
    End If
    If Len(bloccoProve) > 0 Then
        If Not ConfermaNonostanteIntervallo(cognome, nome, dataEsame, bloccoProve, "Prenotazione") Then Exit Function
    End If

    ' ---------------- Avvisi (si puo' proseguire) ----------------
    ' marca: la stessa e' giusta per un'altra prova della stessa persona sulla stessa pratica (entro i 6 mesi);
    ' e' sospetta se e' di un'altra persona o di una pratica precedente della stessa persona
    riga = RigaMarcaAltraPersona(wsEl, marca, cognome, nome)
    If riga > 0 Then
        avvisi = avvisi & "- La marca " & marca & " e' gia' usata da un'altra persona (riga " & riga & ", " & _
                 wsEl.Cells(riga, 3).Value & " " & wsEl.Cells(riga, 4).Value & "): controlla la marca." & vbLf
    Else
        riga = RigaMarcaPraticaPrecedente(wsEl, marca, cognome, nome, dataPratica)
        If riga > 0 Then avvisi = avvisi & "- La marca " & marca & " e' della pratica precedente (registrata il " & _
                 Format$(wsEl.Cells(riga, GP_COL_EL_PRATICA).Value, "dd/mm/yyyy") & "): con una pratica nuova serve una marca nuova." & vbLf
    End If
    If Len(avvisoProve) > 0 Then avvisi = avvisi & "- " & avvisoProve & vbLf
    altre = AltrePrenotazioniFuture(wsEl, cognome, nome)
    If Len(altre) > 0 Then avvisi = avvisi & "- " & cognome & " " & nome & " ha gia' un esame prenotato il " & altre & vbLf
    If Not InCalendario(cognome, dataEsame, oraEsame) Then avvisi = avvisi & "- Nel Calendario non trovo " & cognome & _
                               " il " & Format$(dataEsame, "dd/mm/yyyy") & " alle " & Format$(oraEsame, "hh:mm") & vbLf
    If Len(email) = 0 Then avvisi = avvisi & "- Email non inserita" & vbLf
    If dataEsame > DateAdd("yyyy", 2, Date) Then avvisi = avvisi & "- Data esame oltre 2 anni: e' corretta?" & vbLf

    ' ---------------- Riepilogo e conferma ----------------
    msg = "Marca:      " & marca & vbLf & _
          "Candidato:  " & cognome & " " & nome & vbLf & _
          "Telefono:   " & telefono & vbLf & _
          "Email:      " & IIf(Len(email) > 0, email, "(nessuna)") & vbLf & _
          "Esame:      " & Format$(dataEsame, "dddd dd/mm/yyyy") & " ore " & Format$(oraEsame, "hh:mm") & vbLf
    If Len(avvisi) > 0 Then msg = msg & vbLf & "ATTENZIONE:" & vbLf & avvisi
    If MsgBox(msg & vbLf & "Archivio la prenotazione?", _
              IIf(Len(avvisi) > 0, vbExclamation, vbQuestion) + vbYesNo + IIf(Len(avvisi) > 0, vbDefaultButton2, 0), _
              "Conferma prenotazione") = vbNo Then Exit Function

    ' ---------------- Scrittura (solo valori, in riga 2 come prima) ----------------
    On Error GoTo Errore
    passo = "preparazione dell'elenco"
    Application.ScreenUpdating = False
    If wsEl.FilterMode Then wsEl.ShowAllData
    If Len(Trim$(CStr(wsEl.Range("K1").Value))) = 0 Then
        wsEl.Range("K1").Value = "Registrazione pratica"
        wsEl.Range("H1").Copy: wsEl.Range("K1").PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        wsEl.Columns("K").ColumnWidth = 14
    End If
    If Len(Trim$(CStr(wsEl.Range("I1").Value))) = 0 Then
        wsEl.Range("I1").Value = "Operatore"
        wsEl.Range("J1").Value = "Inserito il"
        wsEl.Range("H1").Copy: wsEl.Range("I1:J1").PasteSpecial Paste:=xlPasteFormats   ' stesso aspetto delle altre intestazioni
        Application.CutCopyMode = False
        wsEl.Columns("I").ColumnWidth = 14: wsEl.Columns("J").ColumnWidth = 17
    End If

    passo = "scrittura della riga in Elenco Candidati"
    wsEl.Rows(2).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromRightOrBelow
    With wsEl
        .Range("A2").NumberFormat = "@"
        .Range("E2").NumberFormat = "@"
        .Range("B2").NumberFormat = "dd/mm/yyyy"
        .Range("G2").NumberFormat = "dd/mm/yyyy"
        .Range("H2").NumberFormat = "hh:mm"
        .Range("J2").NumberFormat = "dd/mm/yyyy hh:mm"
        .Range("A2").Value = marca
        .Range("B2").Value = Date
        .Range("C2").Value = cognome
        .Range("D2").Value = nome
        .Range("E2").Value = telefono
        .Range("F2").Value = IIf(Len(email) > 0 And AggiungiPuntoVirgola(), email & ";", email)
        .Range("G2").Value = dataEsame
        .Range("H2").Value = oraEsame
        .Range("I2").Value = Application.UserName
        .Range("J2").Value = Now
        If dataPratica > 0 Then
            .Range("K2").NumberFormat = "dd/mm/yyyy"
            .Range("K2").Value = dataPratica
        End If
        scritto = True
        ArchiviaDaMaschera = True
        passo = "formattazione della riga in Elenco Candidati"
        If .Range("A2:J2").Hyperlinks.Count > 0 Then .Range("A2:J2").Hyperlinks.Delete
        .Range("A2:K2").Interior.ColorIndex = xlNone   ' niente colori ereditati dalla riga sotto
        .Range("A2:J2").Font.Underline = xlUnderlineStyleNone   ' niente stile "link" (blu sottolineato)
        .Range("A2:J2").Font.ColorIndex = xlAutomatic
        .Range("I2:J2").HorizontalAlignment = xlCenter
        On Error Resume Next                      ' toglie il triangolino verde "numero memorizzato come testo"
        .Range("E2").Errors(xlNumberAsText).Ignore = True
        On Error GoTo Errore
    End With

    ' ---------------- Pulizia maschera ----------------
    passo = "pulizia della Maschera"
    On Error Resume Next                           ' passo solo estetico: se non riesce, si prosegue
    If m.Range("F5").Hyperlinks.Count > 0 Then m.Range("F5").Hyperlinks.Delete
    On Error GoTo Errore
    m.Range("A5").ClearContents
    m.Range("C5:I5").ClearContents
    m.Range("A5").NumberFormat = "@"              ' marca e telefono come testo: niente piu' conversioni
    m.Range("E5").NumberFormat = "@"
    On Error Resume Next
    m.Range("E5").Errors(xlNumberAsText).Ignore = True
    On Error GoTo Errore
    m.Range("B5").Value = Date
    m.Range("B5").NumberFormat = "dd/mm/yyyy"
    m.Range("G5").NumberFormat = "dd/mm/yyyy"
    m.Range("H5").NumberFormat = "hh:mm"
    Application.ScreenUpdating = True

    On Error GoTo ErroreSalvataggio
    ThisWorkbook.Save
    On Error GoTo 0

    ThisWorkbook.Worksheets(FOGLIO_CALENDARIO).Activate
    Notifica "Prenotato " & cognome & " " & nome & "  -  " & Format$(dataEsame, "ddd dd/mm/yyyy") & " ore " & Format$(oraEsame, "hh:mm")
    Exit Function

Errore:
    Application.ScreenUpdating = True
    If scritto Then
        MsgBox "La prenotazione di " & cognome & " " & nome & " E' STATA ARCHIVIATA (riga 2 di '" & FOGLIO_ELENCO & "')," & vbLf & _
               "ma si e' verificato un errore durante: " & passo & "." & vbLf & Err.Description & vbLf & vbLf & _
               "NON premere di nuovo Archivia. Svuota a mano i campi della Maschera e salva il file.", vbExclamation, "Archiviata con avviso"
    Else
        MsgBox "Prenotazione NON archiviata. Errore durante: " & passo & "." & vbLf & Err.Description & vbLf & _
               "Controlla la riga 2 di '" & FOGLIO_ELENCO & "' prima di riprovare.", vbCritical, "Errore"
    End If
    Exit Function
ErroreSalvataggio:
    MsgBox "Prenotazione archiviata, ma il file NON e' stato salvato:" & vbLf & Err.Description & vbLf & vbLf & _
           "Se il file e' aperto da un collega in sola lettura, salva con un altro nome e avvisa.", vbExclamation, "Salvataggio"
End Function

' ============================ Funzioni di supporto ============================

Private Function PulisciNome(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = UCase$(Application.WorksheetFunction.Trim(CStr(v)))   ' toglie anche gli spazi doppi interni
    PulisciNome = s
End Function

' Restituisce le cifre del numero (o "num1 / num2"), "" se vuoto, "?" se non valido.
Private Function PulisciTelefono(ByVal s As String) As String
    Dim parti() As String, i As Long, cifre As String, risultato As String
    s = Replace(Replace(s, ";", "/"), "|", "/")
    If Len(Trim$(s)) = 0 Then Exit Function
    parti = Split(s, "/")
    For i = LBound(parti) To UBound(parti)
        cifre = SoloCifre(parti(i))
        If Left$(cifre, 4) = "0039" Then cifre = Mid$(cifre, 5)
        If Left$(cifre, 2) = "39" And Len(cifre) >= 12 Then cifre = Mid$(cifre, 3)
        If Len(cifre) > 0 Then
            If Len(cifre) < 9 Or Len(cifre) > 11 Then PulisciTelefono = "?": Exit Function
            risultato = risultato & IIf(Len(risultato) > 0, " / ", "") & cifre
        End If
    Next i
    If Len(risultato) = 0 Then risultato = "?"
    PulisciTelefono = risultato
End Function

Private Function SoloCifre(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then SoloCifre = SoloCifre & ch
    Next i
End Function

Private Function EmailValida(ByVal e As String) As Boolean
    Dim chiocciola As Long, dominio As String
    chiocciola = InStr(e, "@")
    If chiocciola < 2 Or InStr(chiocciola + 1, e, "@") > 0 Then Exit Function
    dominio = Mid$(e, chiocciola + 1)
    If InStr(dominio, ".") < 2 Or Right$(dominio, 1) = "." Or InStr(e, "..") > 0 Then Exit Function
    EmailValida = (Len(dominio) - InStrRev(dominio, ".") >= 2)
End Function

Private Function DatiElenco(ws As Worksheet) As Variant
    Dim ult As Long
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If ult < 2 Then ult = 2
    DatiElenco = ws.Range("A2:H" & ult).Value
End Function

Private Function StessaPersonaStessaData(ws As Worksheet, ByVal cognome As String, ByVal nome As String, ByVal d As Date) As Boolean
    Dim v As Variant, i As Long
    v = DatiElenco(ws)
    For i = 1 To UBound(v, 1)
        If VarType(v(i, 7)) = vbDate Then
            If Int(v(i, 7)) = d Then
                If PulisciNome(v(i, 3)) = cognome And PulisciNome(v(i, 4)) = nome Then StessaPersonaStessaData = True: Exit Function
            End If
        End If
    Next i
End Function

Private Function AltrePrenotazioniFuture(ws As Worksheet, ByVal cognome As String, ByVal nome As String) As String
    Dim v As Variant, i As Long, s As String
    v = DatiElenco(ws)
    For i = 1 To UBound(v, 1)
        If VarType(v(i, 7)) = vbDate Then
            If v(i, 7) >= Date Then
                If PulisciNome(v(i, 3)) = cognome And PulisciNome(v(i, 4)) = nome Then
                    s = s & IIf(Len(s) > 0, ", ", "") & Format$(v(i, 7), "dd/mm/yyyy")
                End If
            End If
        End If
    Next i
    AltrePrenotazioniFuture = s
End Function

' Prima riga in cui la marca e' usata da una persona diversa (0 = nessuna)
Private Function RigaMarcaAltraPersona(ws As Worksheet, ByVal marca As String, ByVal cognome As String, ByVal nome As String) As Long
    Dim v As Variant, i As Long
    v = DatiElenco(ws)
    For i = 1 To UBound(v, 1)
        If UCase$(Trim$(CStr(v(i, 1)))) = marca Then
            If PulisciNome(v(i, 3)) <> cognome Or PulisciNome(v(i, 4)) <> nome Then RigaMarcaAltraPersona = i + 1: Exit Function
        End If
    Next i
End Function

' Prima riga in cui la stessa persona ha usato la marca con un'altra data di registrazione della pratica (0 = nessuna)
Private Function RigaMarcaPraticaPrecedente(ws As Worksheet, ByVal marca As String, ByVal cognome As String, _
                                            ByVal nome As String, ByVal dataPratica As Date) As Long
    Dim i As Long, ult As Long, p As Variant
    If dataPratica = 0 Then Exit Function
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    For i = 2 To ult
        If UCase$(Trim$(CStr(ws.Cells(i, 1).Value))) = marca Then
            If PulisciNome(ws.Cells(i, 3).Value) = cognome And PulisciNome(ws.Cells(i, 4).Value) = nome Then
                p = ws.Cells(i, GP_COL_EL_PRATICA).Value
                If VarType(p) = vbDate Then
                    If Int(CDbl(p)) <> CLng(dataPratica) Then RigaMarcaPraticaPrecedente = i: Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function RigaMarca(ws As Worksheet, ByVal marca As String) As Long
    Dim v As Variant, i As Long
    v = DatiElenco(ws)
    For i = 1 To UBound(v, 1)
        If UCase$(Trim$(CStr(v(i, 1)))) = marca Then RigaMarca = i + 1: Exit Function
    Next i
End Function

' Vero se nel Calendario, nella seduta del giorno d all'ora indicata, una postazione contiene il cognome.
Private Function InCalendario(ByVal cognome As String, ByVal d As Date, ByVal ora As Double) As Boolean
    Dim ws As Worksheet, v As Variant, i As Long, c As Long, ult As Long
    Set ws = ThisWorkbook.Worksheets(FOGLIO_CALENDARIO)
    ult = ws.Cells(ws.Rows.Count, 6).End(xlUp).Row
    v = ws.Range("D1:J" & ult).Value2                    ' Value2: date e ore come numeri. 1 = D, 3 = F, 4..7 = G..J
    For i = 8 To UBound(v, 1)
        If IsNumeric(v(i, 1)) And IsNumeric(v(i, 3)) And Len(CStr(v(i, 1))) > 0 And Len(CStr(v(i, 3))) > 0 Then
            If Int(CDbl(v(i, 1))) = CLng(d) And Abs(CDbl(v(i, 3)) - ora) < 0.0003 Then
                For c = 4 To 7
                    If PulisciNome(v(i, c)) = cognome Then InCalendario = True: Exit Function
                Next c
            End If
        End If
    Next i
End Function
