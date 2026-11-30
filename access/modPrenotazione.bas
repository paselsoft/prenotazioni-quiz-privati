Attribute VB_Name = "modPrenotazione"
Option Compare Database
Option Explicit

' ============================================================================
' NUOVA PRENOTAZIONE (front-end QUIZ_APP.accdb)
'   CreaMascheraPrenotazione -> (una volta, o per ricrearla) costruisce frmPrenotazione
'   ApriNuovaPrenotazione    -> apre la finestra (dalla Home: Prenota, + Nuova prenotazione)
'
' 1. Candidato: si cerca per cognome tra quelli gia' presenti (con telefono, ultima prova
'    e data della pratica, per riconoscere gli omonimi) oppure "+ Nuovo candidato".
'    Un omonimo e' un candidato diverso: le sue prove non si mescolano.
' 2. Dati: registrazione della pratica (oggi per un nuovo candidato, l'ultima per uno
'    gia' presente), marca, prima data utile, seduta e turno (pulsanti con i posti liberi).
' Al salvataggio: stessi controlli di Excel; la postazione viene ricalcolata e bloccata
' nella transazione, e se un collega l'ha appena presa si passa alla successiva.
' La maschera non contiene codice: gli eventi chiamano le funzioni Pren... qui sotto.
' Richiede modHome, modRegole, modImpostazioni, modQueryBase.
' ============================================================================

Public Const MASCHERA_PREN As String = "frmPrenotazione"
Private Const MAX_TURNI As Long = 6
Private Const TITOLO As String = "Nuova prenotazione"

Private mIDCandidato As Long                  ' 0 = nuovo candidato
Private mIDSeduta As Long
Private mIDTurno As Long
Private mTurni(1 To MAX_TURNI) As Long        ' IDTurno di ogni pulsante
Private mPrimaSeduta As Long, mPrimoTurno As Long
Private mPreSeduta As Long, mPreTurno As Long ' seduta e turno gia' scelti da un'altra finestra

' ============================== Apertura ==============================

Public Sub ApriNuovaPrenotazione(Optional ByVal idSeduta As Long = 0, Optional ByVal idTurno As Long = 0)
    If Not EsisteMaschera(MASCHERA_PREN) Then
        MsgBox "Manca la finestra di prenotazione: lancia CreaMascheraPrenotazione (Ctrl+G).", vbExclamation, TITOLO
        Exit Sub
    End If
    If CurrentProject.AllForms(MASCHERA_PREN).IsLoaded Then DoCmd.Close acForm, MASCHERA_PREN
    mPreSeduta = idSeduta: mPreTurno = idTurno
    DoCmd.OpenForm MASCHERA_PREN
End Sub

' ============================== Costruzione della maschera ==============================

Public Sub CreaMascheraPrenotazione()
    Dim f As Form, n As String, c As Control, k As Long, y As Double, campi As Variant, etichette As Variant

    EliminaMascheraSeEsiste MASCHERA_PREN
    Set f = CreateForm()
    n = f.Name
    With f
        .Caption = TITOLO
        .PopUp = True
        .Modal = True
        .BorderStyle = 3                          ' finestra di dialogo
        .AutoCenter = True
        .RecordSelectors = False
        .NavigationButtons = False
        .DividingLines = False
        .ScrollBars = 0
        .AllowDatasheetView = False
        .AllowLayoutView = False
        .Width = 26.5 * CM
        .Section(acDetail).Height = 15 * CM
        .Section(acDetail).BackColor = RGB(243, 245, 248)
        .OnLoad = "=PrenApertura()"
    End With
    Etichetta n, "lblTitolo", TITOLO, 0.5, 0.3, 10, 0.8, 16, True, RGB(31, 78, 121)

    ' ---------- 1. Candidato ----------
    Riquadro n, "box1", 0.5, 1.3, 13.8, 13.2, RGB(255, 255, 255), RGB(226, 232, 240)
    Etichetta n, "lbl1", "1. Candidato", 0.8, 1.5, 6, 0.6, 12, True, RGB(31, 41, 55)
    Etichetta n, "lblCerca", "Cerca: scrivi le prime lettere del cognome", 0.8, 2.2, 7, 0.45, 9, False, RGB(91, 101, 115)
    Set c = Casella(n, "txtCerca", 0.8, 2.7, 9.5, 0.65)
    c.OnChange = "=PrenCerca()"
    Pulsante n, "btnNuovoCand", "+ Nuovo candidato", "=PrenNuovoCandidato()", 10.5, 2.62, 3.5, 0.8, False

    Set c = CreateControl(n, acListBox, acDetail, , , 0.8 * CM, 3.55 * CM, 13.2 * CM, 4.5 * CM)
    With c
        .Name = "lstCandidati"
        .RowSourceType = "Table/Query"
        .ColumnCount = 6
        .ColumnHeads = True
        .ColumnWidths = "0;2268;1814;1134;992;992"     ' cm: 4 - 3,2 - 2 - 1,75 - 1,75 (+ spazio per la barra di scorrimento)
        .BoundColumn = 1
        .FontName = "Segoe UI"
        .FontSize = 9
        .SpecialEffect = 0
        .BorderColor = RGB(203, 213, 225)
        .OnClick = "=PrenScegliCandidato()"
    End With
    Etichetta n, "lblStatoCand", "", 0.8, 8.15, 13.2, 0.75, 9, False, RGB(91, 101, 115)

    campi = Array("txtCognome", "txtNome", "txtTelefono", "txtTelefono2", "txtEmail")
    etichette = Array("Cognome", "Nome", "Telefono", "Telefono 2", "Email")
    For k = 0 To 4
        y = 9.05 + k * 0.9
        Etichetta n, "lbl" & Mid$(campi(k), 4), CStr(etichette(k)), 0.8, y + 0.08, 2.1, 0.5, 10, False, RGB(31, 41, 55)
        Casella n, CStr(campi(k)), 3, y, 11, 0.65
    Next k
    Etichetta n, "lblNotaRecapiti", "Telefono 2 ed email sono facoltativi. Se cambi i recapiti di un candidato gia' presente, vengono aggiornati.", _
              0.8, 13.6, 13.2, 0.8, 8, False, RGB(91, 101, 115)

    ' ---------- 2. Dati della prenotazione ----------
    Riquadro n, "box2", 14.7, 1.3, 11.3, 13.2, RGB(255, 255, 255), RGB(226, 232, 240)
    Etichetta n, "lbl2", "2. Dati della prenotazione", 15, 1.5, 8, 0.6, 12, True, RGB(31, 41, 55)

    Etichetta n, "lblPratica", "Registrazione pratica", 15, 2.38, 3.6, 0.5, 10, False, RGB(31, 41, 55)
    Set c = Casella(n, "txtDataPratica", 18.6, 2.3, 2.4, 0.65)
    c.Format = "Short Date"
    c.AfterUpdate = "=PrenDataPratica()"
    Etichetta n, "lblScadenza", "", 21.15, 2.3, 4.7, 0.85, 9, False, RGB(91, 101, 115)

    Etichetta n, "lblMarca", "Marca operativa", 15, 3.33, 3.6, 0.5, 10, False, RGB(31, 41, 55)
    Set c = CreateControl(n, acComboBox, acDetail, , , 18.6 * CM, 3.25 * CM, 1.75 * CM, 0.65 * CM)
    With c
        .Name = "cboPrefisso"
        .RowSourceType = "Value List"
        .ColumnCount = 1
        .LimitToList = True
        .FontName = "Segoe UI"
        .FontSize = 10
        .FontBold = True
        .ForeColor = RGB(31, 78, 121)
        .SpecialEffect = 0
        .BorderColor = RGB(203, 213, 225)
    End With
    Set c = Casella(n, "txtMarca", 20.45, 3.25, 1.9, 0.65)
    c.OnChange = "=PrenMarcaCambiata()"
    Etichetta n, "lblIstruzioneMarca", "", 22.5, 3.25, 3.3, 0.85, 8, False, RGB(91, 101, 115)

    Riquadro n, "boxPrima", 15, 4.3, 10.7, 1.45, RGB(239, 246, 255), RGB(191, 219, 254)
    Etichetta n, "lblPrimaTit", "Prima data utile", 15.3, 4.4, 5, 0.45, 9, False, RGB(91, 101, 115)
    Etichetta n, "lblPrimaData", "", 15.3, 4.85, 6.7, 0.7, 11, True, RGB(31, 78, 121)
    Pulsante n, "btnUsaData", "Usa questa data", "=PrenUsaPrimaData()", 22.1, 4.6, 3.4, 0.85, False

    Etichetta n, "lblSeduta", "Seduta", 15, 6.18, 3.6, 0.5, 10, False, RGB(31, 41, 55)
    Set c = CreateControl(n, acComboBox, acDetail, , , 18.6 * CM, 6.1 * CM, 7.1 * CM, 0.65 * CM)
    With c
        .Name = "cboSeduta"
        .RowSourceType = "Table/Query"
        .ColumnCount = 2
        .BoundColumn = 1
        .ColumnWidths = "0;4026"
        .ListWidth = 4026
        .ListRows = 16
        .LimitToList = True
        .FontName = "Segoe UI"
        .FontSize = 10
        .SpecialEffect = 0
        .BorderColor = RGB(203, 213, 225)
        .AfterUpdate = "=PrenScegliSeduta()"
    End With

    Etichetta n, "lblTurno", "Turno", 15, 7.05, 3.1, 0.5, 10, False, RGB(31, 41, 55)
    For k = 1 To MAX_TURNI
        Pulsante n, "btnTurno" & k, "-", "=PrenScegliTurno(" & k & ")", _
                 15 + ((k - 1) Mod 3) * 3.6, 7.55 + ((k - 1) \ 3) * 1.4, 3.4, 1.2, False
        f.Controls("btnTurno" & k).Visible = False
    Next k
    Etichetta n, "lblNessunTurno", "Scegli prima la seduta.", 15, 7.6, 10.7, 0.5, 9, False, RGB(91, 101, 115)

    Etichetta n, "lblPostazione", "", 15, 10.5, 10.7, 0.6, 11, True, RGB(31, 41, 55)

    Pulsante n, "btnChiudi", "Chiudi", "=PrenChiudi()", 18.3, 13.4, 3.6, 0.95, False
    Pulsante n, "btnPrenota", "Prenota", "=PrenSalva()", 22.1, 13.4, 3.6, 0.95, True

    DoCmd.Close acForm, n, acSaveYes
    DoCmd.Rename MASCHERA_PREN, acForm, n
    Application.RefreshDatabaseWindow
    MsgBox "Finestra ""Nuova prenotazione"" creata." & vbLf & _
           "Si apre dalla Home: Prenota oppure + Nuova prenotazione.", vbInformation, TITOLO
End Sub

Private Function Casella(ByVal nomeForm As String, ByVal nome As String, ByVal x As Double, ByVal y As Double, _
                         ByVal w As Double, ByVal h As Double) As Control
    Dim c As Control
    Set c = CreateControl(nomeForm, acTextBox, acDetail, , , x * CM, y * CM, w * CM, h * CM)
    c.Name = nome
    c.FontName = "Segoe UI"
    c.FontSize = 10
    c.SpecialEffect = 0
    c.BorderStyle = 1
    c.BorderColor = RGB(203, 213, 225)
    c.ForeColor = RGB(31, 41, 55)
    Set Casella = c
End Function

' ============================== Eventi ==============================

Public Function PrenApertura()
    Dim f As Form
    Set f = Forms(MASCHERA_PREN)
    RileggiImpostazioni
    mIDCandidato = 0: mIDSeduta = 0: mIDTurno = 0: mPrimaSeduta = 0: mPrimoTurno = 0
    f!cboPrefisso.RowSource = PrefissiAccettati()
    f!cboPrefisso = MarcaPrefisso()
    f!txtMarca = Null
    f!txtMarca.InputMask = ""                               ' niente maschera: le cifre le controlla PrenMarcaCambiata
    f!lblIstruzioneMarca.Caption = "serie e " & MarcaCifre() & " cifre"
    f!lstCandidati.RowSource = ""
    PulisciCandidato f
    f!txtDataPratica = Date
    f!cboSeduta.RowSource = "SELECT IDSeduta, Format(DataSeduta,'ddd dd/mm/yyyy') & '   -   ' & Liberi & " & _
                            "IIf(Liberi=1,' posto libero',' posti liberi') AS Testo " & _
                            "FROM qSeduteFuture WHERE Liberi > 0 ORDER BY DataSeduta"
    f!cboSeduta.Requery
    f!cboSeduta = Null
    MostraTurni f
    AggiornaPratica f
    If mPreSeduta > 0 Then
        f!cboSeduta = mPreSeduta
        PrenScegliSeduta
        If mPreTurno > 0 Then SelezionaTurno mPreTurno
    End If
    mPreSeduta = 0: mPreTurno = 0
    f!txtCerca.SetFocus
End Function

Public Function PrenCerca()
    Dim f As Form
    Set f = Forms(MASCHERA_PREN)
    CercaCandidati f, f!txtCerca.Text
End Function

Public Function PrenScegliCandidato()
    Dim f As Form, rs As DAO.Recordset, id As Variant, dp As Variant, n As Long
    Set f = Forms(MASCHERA_PREN)
    id = f!lstCandidati.Value
    If IsNull(id) Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM CANDIDATI WHERE IDCandidato = " & id, dbOpenSnapshot)
    If rs.EOF Then rs.Close: Exit Function
    mIDCandidato = id
    f!txtCognome = rs!Cognome
    f!txtNome = rs!Nome
    f!txtTelefono = rs!Telefono
    f!txtTelefono2 = rs!Telefono2
    f!txtEmail = rs!Email
    rs.Close
    BloccaNome f, True
    dp = DMax("DataRegistrazione", "PRATICHE", "IDCandidato = " & id)
    f!txtDataPratica = dp
    n = ProveCandidato(mIDCandidato).Count
    f!lblStatoCand.Caption = "Candidato gia' presente: " & n & IIf(n = 1, " prova", " prove") & " in archivio. " & _
                             "Se e' una persona diversa con lo stesso nome, premi ""+ Nuovo candidato""."
    f!lblStatoCand.ForeColor = RGB(31, 78, 121)
    AggiornaPratica f
End Function

Public Function PrenNuovoCandidato()
    Dim f As Form, cerca As String
    Set f = Forms(MASCHERA_PREN)
    cerca = TestoPulito(Nz(f!txtCerca.Value, ""))
    mIDCandidato = 0
    f!lstCandidati = Null
    PulisciCandidato f
    If Len(cerca) > 0 And InStr(cerca, " ") = 0 Then f!txtCognome = cerca
    f!txtDataPratica = Date
    AggiornaPratica f
    If Len(Nz(f!txtCognome, "")) > 0 Then f!txtNome.SetFocus Else f!txtCognome.SetFocus
End Function

Public Function PrenDataPratica()
    AggiornaPratica Forms(MASCHERA_PREN)
End Function

Public Function PrenUsaPrimaData()
    Dim f As Form
    If mPrimaSeduta = 0 Then Exit Function
    Set f = Forms(MASCHERA_PREN)
    f!cboSeduta = mPrimaSeduta
    PrenScegliSeduta
    SelezionaTurno mPrimoTurno
End Function

Public Function PrenScegliSeduta()
    Dim f As Form
    Set f = Forms(MASCHERA_PREN)
    mIDSeduta = Nz(f!cboSeduta, 0)
    mIDTurno = 0
    MostraTurni f
End Function

Public Function PrenScegliTurno(ByVal k As Long)
    Dim f As Form, j As Long, posto As Long
    If k < 1 Or k > MAX_TURNI Then Exit Function
    If mTurni(k) = 0 Then Exit Function
    Set f = Forms(MASCHERA_PREN)
    mIDTurno = mTurni(k)
    For j = 1 To MAX_TURNI
        ColoraPulsante f.Controls("btnTurno" & j), (j = k)
    Next j
    posto = PostazioneLibera(mIDTurno)
    If posto > 0 Then
        f!lblPostazione.Caption = "Postazione assegnata: " & posto
        f!lblPostazione.ForeColor = RGB(31, 41, 55)
    Else
        f!lblPostazione.Caption = "Turno completo: scegline un altro."
        f!lblPostazione.ForeColor = RGB(185, 28, 28)
    End If
End Function

' Casella delle cifre della marca, mentre si scrive: tiene solo le cifre, al massimo quelle previste.
' Se si scrive o incolla la marca intera (es. 02SI123456) la serie va nel menu e restano le cifre.
Public Function PrenMarcaCambiata()
    Static occupato As Boolean
    Dim f As Form, c As Control, t As String, pulito As String, i As Long, serie As String
    If occupato Then Exit Function
    occupato = True
    On Error GoTo Fine
    Set f = Forms(MASCHERA_PREN)
    Set c = f!txtMarca
    t = UCase$(Replace(c.Text, " ", ""))
    If Len(t) >= 4 Then
        serie = Left$(t, 4)
        If serie Like "##[A-Z][A-Z]" And InStr(";" & PrefissiAccettati() & ";", ";" & serie & ";") > 0 Then
            f!cboPrefisso = serie
            t = Mid$(t, 5)
        End If
    End If
    For i = 1 To Len(t)
        If Mid$(t, i, 1) Like "#" Then pulito = pulito & Mid$(t, i, 1)
    Next i
    If Len(pulito) > MarcaCifre() Then pulito = Left$(pulito, MarcaCifre())
    If pulito <> c.Text Then
        c.Text = pulito
        c.SelStart = Len(pulito)
    End If
Fine:
    occupato = False
End Function

Public Function PrenChiudi()
    DoCmd.Close acForm, MASCHERA_PREN
End Function

' ============================== Salvataggio ==============================

Public Function PrenSalva()
    Dim f As Form, cognome As String, nome As String, tel As String, tel2 As String, email As String, marca As String
    Dim dp As Date, d As Date, ora As Date, errori As String, avvisi As String, bl As String, blP As String
    Dim omonimi As Long, testo As String, posto As Long, rs As DAO.Recordset, recapiti As String, cifreMarca As String

    Set f = Forms(MASCHERA_PREN)
    cognome = TestoPulito(f!txtCognome)
    nome = TestoPulito(f!txtNome)
    tel = PulisciTelefono(f!txtTelefono)
    tel2 = PulisciTelefono(f!txtTelefono2)
    email = LCase$(Replace(Replace(Trim$(Nz(f!txtEmail, "")), " ", ""), ";", ""))
    cifreMarca = Replace(Trim$(Nz(f!txtMarca, "")), " ", "")
    marca = UCase$(Nz(f!cboPrefisso, "")) & cifreMarca
    dp = DataPratica(f)

    ' ---------- controlli bloccanti ----------
    If Len(cognome) = 0 Then errori = errori & "- Cognome obbligatorio" & vbLf
    If Len(nome) = 0 Then errori = errori & "- Nome obbligatorio" & vbLf
    If Len(tel) = 0 Then
        errori = errori & "- Telefono obbligatorio" & vbLf
    ElseIf tel = "?" Then
        errori = errori & "- Telefono non valido: 9-11 cifre" & vbLf
    End If
    If tel2 = "?" Then errori = errori & "- Telefono 2 non valido: 9-11 cifre (oppure lascialo vuoto)" & vbLf
    If Len(email) > 0 And Not EmailValida(email) Then errori = errori & "- Email non valida" & vbLf
    If Len(cifreMarca) = 0 Then
        errori = errori & "- Marca operativa obbligatoria" & vbLf
    ElseIf Len(cifreMarca) <> MarcaCifre() Then
        errori = errori & "- Marca operativa: scrivi tutte le " & MarcaCifre() & " cifre (ne hai scritte " & Len(cifreMarca) & ")" & vbLf
    ElseIf Not MarcaValida(marca) Then
        errori = errori & "- Marca operativa """ & marca & """: formato atteso " & MarcaFormatoTesto() & vbLf
    End If
    If dp = 0 Then
        errori = errori & "- Data di registrazione della pratica mancante o non valida" & vbLf
    ElseIf dp > Date Then
        errori = errori & "- La data di registrazione della pratica e' nel futuro" & vbLf
    End If
    If mIDSeduta = 0 Or mIDTurno = 0 Then
        errori = errori & "- Scegli la seduta e il turno" & vbLf
    Else
        Set rs = CurrentDb.OpenRecordset("SELECT S.DataSeduta, T.Ora FROM TURNI AS T INNER JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
                                         "WHERE T.IDTurno = " & mIDTurno, dbOpenSnapshot)
        If rs.EOF Then
            errori = errori & "- Il turno scelto non esiste piu': riapri la finestra" & vbLf
        Else
            d = rs!DataSeduta: ora = rs!ora
            If d < Date Then errori = errori & "- La seduta del " & Format$(d, "dd/mm/yyyy") & " e' gia' passata" & vbLf
        End If
        rs.Close
    End If
    If Len(errori) > 0 Then
        MsgBox "Prenotazione NON salvata. Correggi:" & vbLf & vbLf & errori, vbExclamation, TITOLO
        Exit Function
    End If

    ' ---------- omonimi: un nuovo candidato con lo stesso nome di uno gia' presente ----------
    If mIDCandidato = 0 Then
        omonimi = DCount("*", "CANDIDATI", "Cognome = '" & Replace(cognome, "'", "''") & "' AND Nome = '" & Replace(nome, "'", "''") & "'")
        If omonimi > 0 Then
            If MsgBox("In archivio c'e' gia' " & IIf(omonimi = 1, "un candidato", omonimi & " candidati") & " con il nome " & cognome & " " & nome & "." & vbLf & vbLf & _
                      "Se e' la stessa persona premi NO: te lo mostro nell'elenco in alto, sceglilo da li'." & vbLf & _
                      "Premi SI' solo se e' una persona diversa con lo stesso nome.", _
                      vbExclamation + vbYesNo + vbDefaultButton2, TITOLO) = vbNo Then
                f!txtCerca = cognome & " " & nome
                CercaCandidati f, cognome & " " & nome
                f!lstCandidati.SetFocus
                Exit Function
            End If
        End If
    End If

    ' ---------- regole sulle prove ----------
    If mIDCandidato > 0 Then
        If StessoGiorno(mIDCandidato, d, 0) Then
            MsgBox cognome & " " & nome & " ha gia' una prova il " & Format$(d, "dd/mm/yyyy") & ".", vbExclamation, TITOLO
            Exit Function
        End If
    End If
    ControllaProve mIDCandidato, d, dp, 0, bl, blP
    If Len(blP) > 0 Then
        MsgBox "Prenotazione NON salvata per " & cognome & " " & nome & ":" & vbLf & vbLf & blP, vbExclamation, "Pratica"
        Exit Function
    End If
    If Len(bl) > 0 Then
        MsgBox "Per " & cognome & " " & nome & " la data del " & Format$(d, "dd/mm/yyyy") & " NON rispetta l'intervallo minimo tra due prove (" & _
               IntervalloMesi() & " mese/i e " & IntervalloGiorni() & " giorno/i):" & vbLf & vbLf & bl & vbLf & _
               "Scegli un'altra seduta (""Prima data utile"" ti propone la prima possibile)." & vbLf & vbLf & _
               "Se invece e' una persona diversa con lo stesso nome, premi ""+ Nuovo candidato"".", vbExclamation, TITOLO
        Exit Function
    End If

    ' ---------- avvisi (si puo' proseguire) ----------
    testo = MarcaGiaUsata(marca, 0)
    If Len(testo) > 0 Then avvisi = avvisi & "- La marca " & marca & " e' gia' usata (" & testo & "): e' un rinvio della stessa pratica?" & vbLf
    testo = AltrePrenotazioniFuture(mIDCandidato, 0)
    If Len(testo) > 0 Then avvisi = avvisi & "- " & cognome & " " & nome & " ha gia' un esame prenotato il " & testo & vbLf
    If Len(email) = 0 Then avvisi = avvisi & "- Email non inserita" & vbLf
    If mIDCandidato > 0 Then recapiti = RecapitiCambiati(mIDCandidato, tel, tel2, email)

    posto = PostazioneLibera(mIDTurno)
    If posto = 0 Then
        MsgBox "Il turno scelto e' appena stato completato: scegline un altro.", vbExclamation, TITOLO
        MostraTurni f
        Exit Function
    End If

    ' ---------- riepilogo e conferma ----------
    testo = "Candidato:  " & cognome & " " & nome & IIf(mIDCandidato = 0, "   (NUOVO)", "") & vbLf & _
            "Telefono:   " & tel & IIf(Len(tel2) > 0, " / " & tel2, "") & vbLf & _
            "Email:      " & IIf(Len(email) > 0, email, "(nessuna)") & vbLf & _
            "Pratica:    registrata il " & Format$(dp, "dd/mm/yyyy") & ", scade il " & Format$(DateAdd("m", MesiValiditaPratica(), dp), "dd/mm/yyyy") & vbLf & _
            "Marca:      " & marca & vbLf & _
            "Esame:      " & Format$(d, "dddd dd/mm/yyyy") & " ore " & Format$(ora, "hh:nn") & ", postazione " & posto & vbLf
    If Len(recapiti) > 0 Then testo = testo & vbLf & "Recapiti aggiornati sul candidato: " & recapiti & vbLf
    If Len(avvisi) > 0 Then testo = testo & vbLf & "ATTENZIONE:" & vbLf & avvisi
    If MsgBox(testo & vbLf & "Salvo la prenotazione?", _
              IIf(Len(avvisi) > 0, vbExclamation + vbYesNo + vbDefaultButton2, vbQuestion + vbYesNo), "Conferma prenotazione") = vbNo Then Exit Function

    ' ---------- scrittura ----------
    If Not ScriviPrenotazione(cognome, nome, tel, tel2, email, marca, dp, posto) Then
        MostraTurni f
        Exit Function
    End If
    MsgBox "Prenotazione salvata:" & vbLf & vbLf & cognome & " " & nome & vbLf & _
           Format$(d, "dddd dd/mm/yyyy") & " ore " & Format$(ora, "hh:nn") & ", postazione " & posto, vbInformation, TITOLO
    DoCmd.Close acForm, MASCHERA_PREN
    If CurrentProject.AllForms(MASCHERA_HOME).IsLoaded Then HomeAggiorna
End Function

' Scrive candidato (nuovo o recapiti aggiornati), pratica e prenotazione in una transazione.
' La postazione viene ricalcolata qui: se un collega l'ha appena presa (indice univoco) si prova la successiva.
Private Function ScriviPrenotazione(ByVal cognome As String, ByVal nome As String, ByVal tel As String, ByVal tel2 As String, _
                                    ByVal email As String, ByVal marca As String, ByVal dp As Date, ByRef posto As Long) As Boolean
    Dim ws As DAO.Workspace, db As DAO.Database, rs As DAO.Recordset, idCand As Long, idPrat As Long
    Dim inTransazione As Boolean, tentativo As Long, nErr As Long, descr As String, passo As String

    Set ws = DBEngine(0)
    Set db = CurrentDb
    On Error GoTo Errore
    ws.BeginTrans
    inTransazione = True

    passo = "candidato"
    If mIDCandidato = 0 Then
        Set rs = db.OpenRecordset("SELECT * FROM CANDIDATI WHERE IDCandidato = 0", dbOpenDynaset)
        rs.AddNew
        rs!Cognome = Left$(cognome, 60)
        rs!Nome = Left$(nome, 60)
        rs!Telefono = Left$(tel, 40)
        rs!Telefono2 = NullSeVuoto(tel2)
        rs!Email = NullSeVuoto(email)
        rs.Update
        rs.Bookmark = rs.LastModified
        idCand = rs!IDCandidato
        rs.Close
    Else
        idCand = mIDCandidato
        Set rs = db.OpenRecordset("SELECT * FROM CANDIDATI WHERE IDCandidato = " & idCand, dbOpenDynaset)
        rs.Edit
        rs!Telefono = Left$(tel, 40)
        rs!Telefono2 = NullSeVuoto(tel2)
        rs!Email = NullSeVuoto(email)
        rs.Update
        rs.Close
    End If

    passo = "pratica"
    Set rs = db.OpenRecordset("SELECT * FROM PRATICHE WHERE IDCandidato = " & idCand & " AND DataRegistrazione = " & SqlData(dp), dbOpenDynaset)
    If rs.EOF Then
        rs.AddNew
        rs!IDCandidato = idCand
        rs!DataRegistrazione = dp
        rs.Update
        rs.Bookmark = rs.LastModified
    End If
    idPrat = rs!IDPratica
    rs.Close

    passo = "prenotazione"
    Set rs = db.OpenRecordset("SELECT * FROM PRENOTAZIONI WHERE IDPrenotazione = 0", dbOpenDynaset)
    For tentativo = 1 To 4
        posto = PostazioneLibera(mIDTurno)
        If posto = 0 Then Err.Raise vbObjectError + 100, , "il turno e' appena stato completato da un collega: scegline un altro."
        rs.AddNew
        rs!IDPratica = idPrat
        rs!IDTurno = mIDTurno
        rs!Postazione = posto
        rs!MarcaOperativa = Left$(marca, 20)
        rs!DataPrenotazione = Date
        rs!Operatore = Left$(NomeOperatore(), 60)
        rs!InseritoIl = Now
        On Error Resume Next
        rs.Update
        nErr = Err.Number: descr = Err.Description
        On Error GoTo Errore
        If nErr = 0 Then Exit For
        rs.CancelUpdate
        If nErr <> 3022 Then Err.Raise vbObjectError + 101, , descr      ' 3022 = postazione appena occupata: si riprova
    Next tentativo
    If nErr <> 0 Then Err.Raise vbObjectError + 102, , "le postazioni del turno sono state occupate mentre salvavi: riprova."
    rs.Close

    ws.CommitTrans
    inTransazione = False
    ScriviPrenotazione = True
    Exit Function
Errore:
    descr = Err.Description
    On Error Resume Next
    If inTransazione Then ws.Rollback
    MsgBox "Prenotazione NON salvata (" & passo & "): " & descr, vbCritical, TITOLO
End Function

' ============================== Utilita' ==============================

Private Sub CercaCandidati(f As Form, ByVal testo As String)
    Dim t As String
    t = TestoPulito(testo)
    If Len(t) < 2 Then
        f!lstCandidati.RowSource = ""
        Exit Sub
    End If
    t = Replace(Replace(Replace(t, "'", "''"), "[", "[[]"), "*", "")
    f!lstCandidati.RowSource = _
        "SELECT TOP 50 C.IDCandidato, C.Cognome, C.Nome, C.Telefono, " & _
        "Format(Max(S.DataSeduta),'dd/mm/yyyy') AS Ultima, Format(Max(PR.DataRegistrazione),'dd/mm/yyyy') AS Pratica " & _
        "FROM (((CANDIDATI AS C LEFT JOIN PRATICHE AS PR ON C.IDCandidato = PR.IDCandidato) " & _
        "LEFT JOIN PRENOTAZIONI AS P ON PR.IDPratica = P.IDPratica) " & _
        "LEFT JOIN TURNI AS T ON P.IDTurno = T.IDTurno) " & _
        "LEFT JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
        "WHERE C.Cognome Like '" & t & "*' OR (C.Cognome & ' ' & C.Nome) Like '" & t & "*' " & _
        "GROUP BY C.IDCandidato, C.Cognome, C.Nome, C.Telefono " & _
        "ORDER BY C.Cognome, C.Nome"
End Sub

Private Sub PulisciCandidato(f As Form)
    f!txtCognome = Null
    f!txtNome = Null
    f!txtTelefono = Null
    f!txtTelefono2 = Null
    f!txtEmail = Null
    BloccaNome f, False
    f!lblStatoCand.Caption = "Nuovo candidato: scrivi i dati qui sotto (oppure cercalo e sceglilo dall'elenco)."
    f!lblStatoCand.ForeColor = RGB(91, 101, 115)
End Sub

' Cognome e nome di un candidato gia' presente non si cambiano da qui (si correggeranno con "Modifica")
Private Sub BloccaNome(f As Form, ByVal blocca As Boolean)
    f!txtCognome.Locked = blocca
    f!txtNome.Locked = blocca
    f!txtCognome.BackColor = IIf(blocca, RGB(241, 245, 249), RGB(255, 255, 255))
    f!txtNome.BackColor = IIf(blocca, RGB(241, 245, 249), RGB(255, 255, 255))
End Sub

' Scadenza e prove della pratica, prima data utile
Private Sub AggiornaPratica(f As Form)
    Dim dp As Date, scad As Date, n As Long, d As Date
    dp = DataPratica(f)
    If dp = 0 Then
        f!lblScadenza.Caption = "Scrivi la data di registrazione della pratica."
        f!lblScadenza.ForeColor = RGB(185, 28, 28)
    Else
        scad = DateAdd("m", MesiValiditaPratica(), dp)
        n = ProveNellaPratica(mIDCandidato, dp)
        f!lblScadenza.Caption = IIf(scad < Date, "SCADUTA il ", "Scade il ") & Format$(scad, "dd/mm/yyyy") & vbCrLf & _
                                "Prove: " & n & " di " & ProveMassime()
        f!lblScadenza.ForeColor = IIf(scad < Date Or n >= ProveMassime(), RGB(185, 28, 28), RGB(91, 101, 115))
    End If
    d = PrimaDataUtile(mIDCandidato, dp, mPrimaSeduta, mPrimoTurno)
    On Error Resume Next
    If d > 0 Then
        f!lblPrimaData.Caption = Format$(d, "dddd dd/mm/yyyy") & " ore " & Format$(DLookup("Ora", "TURNI", "IDTurno = " & mPrimoTurno), "hh:nn")
        f!btnUsaData.Enabled = True
    Else
        f!lblPrimaData.Caption = "Nessuna seduta aperta utile"
        f!btnUsaData.Enabled = False
    End If
End Sub

' Pulsanti dei turni della seduta scelta: ora e posti liberi; i completi disattivati
Private Sub MostraTurni(f As Form)
    Dim rs As DAO.Recordset, k As Long, c As Control
    For k = 1 To MAX_TURNI
        mTurni(k) = 0
    Next k
    mIDTurno = 0
    f!lblPostazione.Caption = " "
    k = 0
    On Error Resume Next                          ' un pulsante con il focus non si puo' nascondere: si va avanti
    If mIDSeduta > 0 Then
        Set rs = CurrentDb.OpenRecordset("SELECT IDTurno, Ora, Liberi FROM qOccupazioneTurni WHERE IDSeduta = " & mIDSeduta & " ORDER BY Ora", dbOpenSnapshot)
        Do While Not rs.EOF And k < MAX_TURNI
            k = k + 1
            mTurni(k) = rs!idTurno
            Set c = f.Controls("btnTurno" & k)
            c.Caption = Format$(rs!Ora, "hh:nn") & vbCrLf & IIf(rs!Liberi <= 0, "completo", rs!Liberi & IIf(rs!Liberi = 1, " libero", " liberi"))
            c.Visible = True
            c.Enabled = (rs!Liberi > 0)
            ColoraPulsante c, False
            rs.MoveNext
        Loop
        rs.Close
    End If
    For k = k + 1 To MAX_TURNI
        f.Controls("btnTurno" & k).Visible = False
    Next k
    f!lblNessunTurno.Visible = (mIDSeduta = 0)
End Sub

Private Sub SelezionaTurno(ByVal idTurno As Long)
    Dim k As Long
    For k = 1 To MAX_TURNI
        If mTurni(k) = idTurno And idTurno > 0 Then PrenScegliTurno k: Exit Sub
    Next k
End Sub

Private Function DataPratica(f As Form) As Date
    If IsDate(f!txtDataPratica) Then DataPratica = Int(CDate(f!txtDataPratica))
End Function

' Che cosa cambia nei recapiti di un candidato gia' presente ("" = niente)
Private Function RecapitiCambiati(ByVal idCandidato As Long, ByVal tel As String, ByVal tel2 As String, ByVal email As String) As String
    Dim rs As DAO.Recordset, s As String
    Set rs = CurrentDb.OpenRecordset("SELECT Telefono, Telefono2, Email FROM CANDIDATI WHERE IDCandidato = " & idCandidato, dbOpenSnapshot)
    If Not rs.EOF Then
        If Nz(rs!Telefono, "") <> tel Then s = s & "telefono, "
        If Nz(rs!Telefono2, "") <> tel2 Then s = s & "telefono 2, "
        If LCase$(Nz(rs!Email, "")) <> email Then s = s & "email, "
    End If
    rs.Close
    If Len(s) > 0 Then RecapitiCambiati = Left$(s, Len(s) - 2)
End Function

' Serie accettate per il menu della marca (es. "01SI;02SI"), con la serie in uso sempre presente
Private Function PrefissiAccettati() As String
    Dim s As String
    s = UCase$(Replace(Replace(Impostazione(IMP_MARCA_ACCETTATI, "01SI;02SI"), ",", ";"), " ", ""))
    If InStr(";" & s & ";", ";" & MarcaPrefisso() & ";") = 0 Then s = MarcaPrefisso() & ";" & s
    Do While InStr(s, ";;") > 0
        s = Replace(s, ";;", ";")
    Loop
    If Left$(s, 1) = ";" Then s = Mid$(s, 2)
    If Right$(s, 1) = ";" Then s = Left$(s, Len(s) - 1)
    PrefissiAccettati = s
End Function

Private Function NullSeVuoto(ByVal s As String) As Variant
    If Len(Trim$(s)) = 0 Then NullSeVuoto = Null Else NullSeVuoto = Trim$(s)
End Function

Private Function EsisteMaschera(ByVal nome As String) As Boolean
    Dim o As AccessObject
    For Each o In CurrentProject.AllForms
        If o.Name = nome Then EsisteMaschera = True: Exit Function
    Next o
End Function
