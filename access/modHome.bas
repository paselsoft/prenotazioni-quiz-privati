Attribute VB_Name = "modHome"
Option Compare Database
Option Explicit

' ============================================================================
' HOME del programma (front-end QUIZ_APP.accdb)
'   CreaMascheraHome -> (una volta, o per ricrearla) costruisce la maschera frmHome
'                       e la imposta come maschera di avvio
'   HomeAggiorna     -> ricalcola riquadri, prossime sedute e avvisi
'
' La maschera non contiene codice: pulsanti ed eventi chiamano le funzioni
' pubbliche di questo modulo (=HomeNav("..."), =HomeAggiorna() ...), cosi'
' si puo' ricreare in qualsiasi momento senza perdere niente.
' Richiede modCollegaTabelle, modImpostazioni, modQueryBase (qSeduteFuture).
' ============================================================================

Public Const VERSIONE_PROGRAMMA As String = "29/11/2026 Access 2"
Public Const MASCHERA_HOME As String = "frmHome"

Public Const CM As Long = 567                     ' twip per centimetro

' ============================== Costruzione della maschera ==============================

Public Sub CreaMascheraHome()
    Dim f As Form, nomeTemp As String, i As Long, voci As Variant, c As Control
    Dim x As Double, y As Double

    If Not EsisteQuery("qSeduteFuture") Then
        MsgBox "Manca la query qSeduteFuture: lancia prima CreaQueryBase.", vbExclamation, "Home"
        Exit Sub
    End If
    CreaQueryHome
    EliminaMascheraSeEsiste MASCHERA_HOME

    Set f = CreateForm()
    nomeTemp = f.Name
    With f
        .Caption = "Prenotazione quiz privatisti"
        .RecordSelectors = False
        .NavigationButtons = False
        .DividingLines = False
        .ScrollBars = 3
        .AutoCenter = True
        .AllowDatasheetView = False
        .AllowLayoutView = False
        .Width = 25.8 * CM
        .Section(acDetail).Height = 17 * CM
        .Section(acDetail).BackColor = RGB(243, 245, 248)
        .OnLoad = "=HomeApertura()"
        .OnActivate = "=HomeAggiorna()"
    End With

    ' ---------- barra laterale ----------
    Riquadro nomeTemp, "boxBarra", 0, 0, 3.6, 17, RGB(31, 78, 121), RGB(31, 78, 121)
    voci = Array("Home", "Prenota", "Cerca", "Calendario", "Sedute aperte", "Scadenze", "Email", "Nuove sedute", "Impostazioni")
    For i = 0 To UBound(voci)
        Set c = Etichetta(nomeTemp, "nav" & i, CStr(voci(i)), 0.2, 0.5 + i * 1.15, 3.2, 0.85, 10, (i = 0), _
                          IIf(i = 0, RGB(31, 78, 121), RGB(255, 255, 255)), 2)
        c.BackStyle = 1
        c.BackColor = IIf(i = 0, RGB(255, 255, 255), RGB(31, 78, 121))
        c.TopMargin = 0.2 * CM
        c.OnClick = "=HomeNav(""" & voci(i) & """)"
    Next i

    ' ---------- intestazione ----------
    Etichetta nomeTemp, "lblTitolo", "Prenotazione quiz privatisti", 4.2, 0.35, 12, 0.9, 18, True, RGB(31, 78, 121)
    Etichetta nomeTemp, "lblSottotitolo", "", 4.2, 1.25, 15.4, 0.5, 9, False, RGB(91, 101, 115)
    Pulsante nomeTemp, "btnNuova", "+  Nuova prenotazione", "=HomeNav(""Prenota"")", 19.8, 0.45, 5.6, 1.05, True

    ' ---------- riquadri ----------
    For i = 1 To 4
        x = 4.2 + (i - 1) * 5.4
        Riquadro nomeTemp, "boxK" & i, x, 2.2, 5, 2.6, RGB(255, 255, 255), RGB(226, 232, 240)
        Etichetta nomeTemp, "lblK" & i & "Titolo", "", x + 0.4, 2.45, 4.4, 0.5, 9, False, RGB(91, 101, 115)
        Etichetta nomeTemp, "lblK" & i & "Valore", "", x + 0.4, 2.95, 4.4, 1, 20, True, RGB(31, 41, 55)
        Etichetta nomeTemp, "lblK" & i & "Nota", "", x + 0.4, 4.0, 4.4, 0.5, 9, False, RGB(91, 101, 115)
    Next i

    ' ---------- prossime sedute ----------
    Riquadro nomeTemp, "boxSedute", 4.2, 5.2, 13.8, 11.2, RGB(255, 255, 255), RGB(226, 232, 240)
    Etichetta nomeTemp, "lblSedute", "Prossime sedute", 4.5, 5.4, 8, 0.6, 12, True, RGB(31, 41, 55)
    Set c = CreateControl(nomeTemp, acListBox, acDetail, , , 4.5 * CM, 6.15 * CM, 13.2 * CM, 9.6 * CM)
    With c
        .Name = "lstSedute"
        .RowSourceType = "Table/Query"
        .RowSource = "qProssimeSedute"
        .ColumnCount = 7
        .ColumnHeads = True
        .ColumnWidths = "0;1871;624;964;794;1077;2098"     ' twip (1 cm = 567): vale con qualsiasi separatore decimale
        .BoundColumn = 1
        .FontName = "Segoe UI"
        .FontSize = 10
        .ForeColor = RGB(31, 41, 55)
        .BorderColor = RGB(255, 255, 255)
        .SpecialEffect = 0
        .OnDblClick = "=HomeApriSeduta()"
    End With
    Etichetta nomeTemp, "lblNotaSedute", "Doppio clic su una seduta per vederla nel Calendario.", 4.5, 15.85, 13, 0.45, 8, False, RGB(91, 101, 115)

    ' ---------- avvisi ----------
    Riquadro nomeTemp, "boxAvvisi", 18.4, 5.2, 7, 5.4, RGB(255, 255, 255), RGB(226, 232, 240)
    Etichetta nomeTemp, "lblAvvisi", "Avvisi", 18.7, 5.4, 6, 0.6, 12, True, RGB(31, 41, 55)
    Set c = CreateControl(nomeTemp, acTextBox, acDetail, , , 18.7 * CM, 6.1 * CM, 6.5 * CM, 4.3 * CM)
    With c
        .Name = "txtAvvisi"
        .TextFormat = 1                           ' testo RTF: colori e grassetto
        .Locked = True
        .TabStop = False
        .BorderStyle = 0
        .BackStyle = 0
        .ScrollBars = 2
        .FontName = "Segoe UI"
        .FontSize = 9
        .ForeColor = RGB(31, 41, 55)
    End With

    ' ---------- azioni rapide ----------
    Riquadro nomeTemp, "boxAzioni", 18.4, 11, 7, 5.4, RGB(255, 255, 255), RGB(226, 232, 240)
    Etichetta nomeTemp, "lblAzioni", "Azioni rapide", 18.7, 11.2, 6, 0.6, 12, True, RGB(31, 41, 55)
    Pulsante nomeTemp, "btnCerca", "Cerca prenotazione", "=HomeNav(""Cerca"")", 18.7, 12, 3.1, 0.95, False
    Pulsante nomeTemp, "btnEmail", "Email seduta", "=HomeNav(""Email"")", 22, 12, 3.1, 0.95, False
    Pulsante nomeTemp, "btnSedute", "Nuove sedute", "=HomeNav(""Nuove sedute"")", 18.7, 13.1, 3.1, 0.95, False
    Pulsante nomeTemp, "btnImpostazioni", "Impostazioni", "=HomeNav(""Impostazioni"")", 22, 13.1, 3.1, 0.95, False
    Pulsante nomeTemp, "btnScadenze", "Pratiche in scadenza", "=HomeNav(""Scadenze"")", 18.7, 14.2, 3.1, 0.95, False
    Pulsante nomeTemp, "btnAggiorna", "Aggiorna", "=HomeNav(""Home"")", 22, 14.2, 3.1, 0.95, False
    Etichetta nomeTemp, "lblNotaAzioni", "La Home si aggiorna da sola quando ci torni.", 18.7, 15.4, 6.5, 0.45, 8, False, RGB(91, 101, 115)

    DoCmd.Close acForm, nomeTemp, acSaveYes
    DoCmd.Rename MASCHERA_HOME, acForm, nomeTemp
    ImpostaAvvio
    Application.RefreshDatabaseWindow
    DoCmd.OpenForm MASCHERA_HOME
    MsgBox "Maschera Home creata e impostata come maschera di avvio." & vbLf & _
           "Da ora si apre da sola quando apri QUIZ_APP.accdb.", vbInformation, "Home"
End Sub

' Query della tabella "Prossime sedute": stato dell'email e promemoria calcolati qui
Private Sub CreaQueryHome()
    Dim db As DAO.Database, q As DAO.QueryDef
    Set db = CurrentDb
    For Each q In db.QueryDefs
        If q.Name = "qProssimeSedute" Then db.QueryDefs.Delete q.Name: Exit For
    Next q
    db.CreateQueryDef "qProssimeSedute", _
        "SELECT TOP 15 S.IDSeduta, Format(S.DataSeduta,""ddd dd/mm/yyyy"") AS Seduta, S.PostiTotali AS Posti, " & _
        "S.Prenotati, S.Liberi, Format(IIf(S.PostiTotali>0,S.Prenotati/S.PostiTotali,0),""0%"") AS Pieno, " & _
        "IIf(E.UltimoInvio Is Null, IIf(S.Prenotati=0,""-"",IIf(S.DataSeduta-Date()<=GiorniPromemoriaEmail(),""DA INVIARE!"",""Da inviare"")), " & _
        """Inviata il "" & Format(E.UltimoInvio,""dd/mm/yyyy"")) AS Email " & _
        "FROM qSeduteFuture AS S LEFT JOIN " & _
        "(SELECT IDSeduta, Max(InviataIl) AS UltimoInvio FROM INVII_EMAIL GROUP BY IDSeduta) AS E " & _
        "ON S.IDSeduta = E.IDSeduta " & _
        "ORDER BY S.DataSeduta;"
End Sub

' QUIZ_APP.accdb si apre sulla Home, con il titolo del programma nella barra di Access
Private Sub ImpostaAvvio()
    ProprietaDb "StartUpForm", MASCHERA_HOME
    ProprietaDb "AppTitle", "Prenotazione quiz privatisti"
    On Error Resume Next
    Application.RefreshTitleBar
End Sub

' ============================== Eventi della maschera ==============================

' All'apertura: controlla che i dati si raggiungano (cartella di rete, file spostato...)
Public Function HomeApertura()
    ControllaCollegamenti
End Function

Public Function HomeAggiorna()
    Dim f As Form, rs As DAO.Recordset, invii As Object
    Dim prima As Date, ultima As Date, liberiPrima As Long, totLiberi As Long, totPrenotati As Long
    Dim d As Date, mancano As Long, urgenti As String, avvisi As String, nScad As Long, ultimaPulizia As Variant

    If Not CurrentProject.AllForms(MASCHERA_HOME).IsLoaded Then Exit Function
    Set f = Forms(MASCHERA_HOME)
    On Error GoTo Errore
    RileggiImpostazioni

    ' ultimo invio email per seduta
    Set invii = CreateObject("Scripting.Dictionary")
    Set rs = CurrentDb.OpenRecordset("SELECT IDSeduta, Max(InviataIl) AS U FROM INVII_EMAIL GROUP BY IDSeduta", dbOpenSnapshot)
    Do While Not rs.EOF
        invii(CLng(rs!idSeduta)) = rs!U.Value
        rs.MoveNext
    Loop
    rs.Close

    ' sedute future
    Set rs = CurrentDb.OpenRecordset("SELECT IDSeduta, DataSeduta, Prenotati, Liberi FROM qSeduteFuture ORDER BY DataSeduta", dbOpenSnapshot)
    Do While Not rs.EOF
        d = rs!DataSeduta
        If prima = 0 Then prima = d: liberiPrima = rs!Liberi
        ultima = d
        totLiberi = totLiberi + rs!Liberi
        totPrenotati = totPrenotati + rs!Prenotati
        If rs!Prenotati > 0 And Not invii.Exists(CLng(rs!idSeduta)) Then
            mancano = d - Date
            If mancano <= GiorniPromemoriaEmail() Then
                urgenti = urgenti & Rosso(IIf(mancano <= 0, "Oggi", IIf(mancano = 1, "Domani", "Tra " & mancano & " giorni")) & _
                          " c'e' la seduta di " & Format$(d, "dddd dd/mm") & " e l'email ai candidati non e' ancora partita: premi ""Email"".")
            ElseIf mancano <= 7 Then
                avvisi = avvisi & Riga("Email da inviare ai candidati della seduta di " & Format$(d, "dddd dd/mm/yyyy") & ".")
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close

    ' altri avvisi
    If prima = 0 Then
        avvisi = Riga("Non ci sono sedute future: aprile con ""Nuove sedute"".") & avvisi
    ElseIf ultima < Date + 21 Then
        avvisi = Riga("Il calendario arriva solo fino al " & Format$(ultima, "dd/mm/yyyy") & ": apri le prossime sedute.") & avvisi
    End If
    ultimaPulizia = DMax("DataOra", "REGISTRO_PULIZIE")
    If IsNull(ultimaPulizia) Then
        avvisi = avvisi & Riga("Pulizia mensile dei dati mai eseguita.")
    ElseIf Date - Int(CDate(ultimaPulizia)) > 31 Then
        avvisi = avvisi & Riga("Pulizia mensile da fare (ultima il " & Format$(ultimaPulizia, "dd/mm/yyyy") & ").")
    End If
    nScad = NumeroScadenze()
    If nScad > 0 Then avvisi = avvisi & Riga(nScad & IIf(nScad = 1, " candidato ha", " candidati hanno") & _
                                             " la pratica in scadenza e nessuna prova prenotata: ""Pratiche in scadenza"".")
    avvisi = urgenti & avvisi
    If Len(avvisi) = 0 Then avvisi = "<font color=""#14532D"">&#10003; Nessun avviso.</font>"

    ' riquadri, tabella, avvisi
    f!lblSottotitolo.Caption = "Aggiornato il " & Format$(Now, "dd/mm/yyyy") & " alle " & Format$(Now, "hh:nn") & _
                               "   -   Versione " & VERSIONE_PROGRAMMA & "   -   Dati: " & NomeFile(PercorsoDati())
    Riquadro4 f, 1, "Prossima seduta", IIf(prima > 0, Format$(prima, "ddd dd/mm"), "-"), _
              IIf(prima > 0, liberiPrima & IIf(liberiPrima = 1, " posto libero", " posti liberi"), "nessuna seduta aperta")
    Riquadro4 f, 2, "Prenotazioni future", CStr(totPrenotati), "nelle sedute aperte"
    Riquadro4 f, 3, "Posti liberi", CStr(totLiberi), IIf(ultima > 0, "fino al " & Format$(ultima, "dd/mm/yyyy"), "-")
    Riquadro4 f, 4, "Pratiche in scadenza", CStr(nScad), "entro " & GiorniAvvisoScadenza() & " giorni, senza prove"
    f!lstSedute.Requery
    f!txtAvvisi = avvisi
    Exit Function
Errore:
    f!txtAvvisi = Rosso("Non riesco a leggere i dati: " & Err.Description & ". Controlla il collegamento (CollegaTabelle).")
End Function

' Barra laterale, pulsanti e azioni rapide
Public Function HomeNav(ByVal voce As String)
    Select Case voce
        Case "Home"
            HomeAggiorna
        Case "Prenota"
            ApriNuovaPrenotazione
        Case "Impostazioni"
            DoCmd.OpenTable "IMPOSTAZIONI", acViewNormal, acEdit
            MsgBox "Modifica solo la colonna Valore. Chiudi la tabella per tornare alla Home.", vbInformation, "Impostazioni"
        Case Else
            MsgBox """" & voce & """ arriva nei prossimi passi della fase 3." & vbLf & _
                   "Per ora si continua a lavorare nel file Excel.", vbInformation, "In arrivo"
    End Select
End Function

Public Function HomeApriSeduta()
    Dim v As Variant
    v = Forms(MASCHERA_HOME)!lstSedute.Value
    If IsNull(v) Then Exit Function
    MsgBox "Il calendario della settimana arriva nei prossimi passi della fase 3.", vbInformation, "In arrivo"
End Function

' ============================== Pratiche in scadenza ==============================

' Candidati con la pratica (la piu' recente con data) che scade entro i giorni di anticipo,
' prove ancora disponibili e nessuna prova futura prenotata (stessa regola del foglio Scadenze di Excel)
Public Function NumeroScadenze() As Long
    Dim rs As DAO.Recordset, r2 As DAO.Recordset, reg As Date, scad As Date, limite As Date, mesi As Long, maxProve As Long
    mesi = MesiValiditaPratica(): maxProve = ProveMassime(): limite = Date + GiorniAvvisoScadenza()
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT IDCandidato, Max(DataRegistrazione) AS Reg FROM PRATICHE WHERE DataRegistrazione Is Not Null GROUP BY IDCandidato", dbOpenSnapshot)
    Do While Not rs.EOF
        reg = rs!reg
        scad = DateAdd("m", mesi, reg)
        If scad >= Date And scad <= limite Then
            Set r2 = CurrentDb.OpenRecordset( _
                "SELECT Sum(IIf(S.DataSeduta>=Date(),1,0)) AS Future, " & _
                "Sum(IIf(S.DataSeduta>=" & SqlData(reg) & " And S.DataSeduta<=" & SqlData(scad) & ",1,0)) AS Prove " & _
                "FROM ((PRENOTAZIONI AS P INNER JOIN PRATICHE AS PR ON P.IDPratica = PR.IDPratica) " & _
                "INNER JOIN TURNI AS T ON P.IDTurno = T.IDTurno) INNER JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
                "WHERE PR.IDCandidato = " & rs!IDCandidato, dbOpenSnapshot)
            If Nz(r2!Future, 0) = 0 And Nz(r2!Prove, 0) < maxProve Then NumeroScadenze = NumeroScadenze + 1
            r2.Close
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

' ============================== Utilita' ==============================

Private Sub Riquadro4(f As Form, ByVal n As Long, ByVal titolo As String, ByVal valore As String, ByVal nota As String)
    f.Controls("lblK" & n & "Titolo").Caption = titolo
    f.Controls("lblK" & n & "Valore").Caption = valore
    f.Controls("lblK" & n & "Nota").Caption = nota
End Sub

Private Function Riga(ByVal testo As String) As String
    Riga = "<div>&#8226; " & testo & "</div>"
End Function

Private Function Rosso(ByVal testo As String) As String
    Rosso = "<div><font color=""#B91C1C""><strong>&#8226; " & testo & "</strong></font></div>"
End Function

' Data per le query SQL di Access: #mm/dd/yyyy#
Public Function SqlData(ByVal d As Date) As String
    SqlData = "#" & Format$(Month(d), "00") & "/" & Format$(Day(d), "00") & "/" & Year(d) & "#"
End Function

Private Function NomeFile(ByVal percorso As String) As String
    NomeFile = Mid$(percorso, InStrRev(percorso, "\") + 1)
    If Len(NomeFile) = 0 Then NomeFile = "non collegati"
End Function

Public Function Etichetta(ByVal nomeForm As String, ByVal nome As String, ByVal testo As String, _
                           ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                           ByVal dimensione As Integer, ByVal grassetto As Boolean, ByVal colore As Long, _
                           Optional ByVal allineamento As Integer = 1) As Control
    Dim c As Control
    Set c = CreateControl(nomeForm, acLabel, acDetail, , , x * CM, y * CM, w * CM, h * CM)
    c.Name = nome
    c.Caption = IIf(Len(testo) > 0, testo, " ")
    c.FontName = "Segoe UI"
    c.FontSize = dimensione
    c.FontBold = grassetto
    c.ForeColor = colore
    c.TextAlign = allineamento                    ' 1 sinistra, 2 centro, 3 destra
    c.BackStyle = 0
    c.BorderStyle = 0
    Set Etichetta = c
End Function

Public Sub Riquadro(ByVal nomeForm As String, ByVal nome As String, ByVal x As Double, ByVal y As Double, _
                     ByVal w As Double, ByVal h As Double, ByVal sfondo As Long, ByVal bordo As Long)
    Dim c As Control
    Set c = CreateControl(nomeForm, acRectangle, acDetail, , , x * CM, y * CM, w * CM, h * CM)
    c.Name = nome
    c.BackStyle = 1
    c.BackColor = sfondo
    c.BorderStyle = 1
    c.BorderColor = bordo
    c.SpecialEffect = 0
End Sub

Public Sub Pulsante(ByVal nomeForm As String, ByVal nome As String, ByVal testo As String, ByVal azione As String, _
                     ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal principale As Boolean)
    Dim c As Control
    Set c = CreateControl(nomeForm, acCommandButton, acDetail, , , x * CM, y * CM, w * CM, h * CM)
    c.Name = nome
    c.Caption = testo
    c.OnClick = azione
    c.FontName = "Segoe UI"
    c.FontSize = IIf(principale, 11, 9)
    c.FontBold = principale
    ColoraPulsante c, principale
End Sub

' Colori di un pulsante: blu pieno (principale o turno scelto) oppure bianco con bordo
Public Sub ColoraPulsante(c As Control, ByVal pieno As Boolean)
    On Error Resume Next                          ' colori dei pulsanti: Access 2010 e successivi
    c.UseTheme = True
    c.BackColor = IIf(pieno, RGB(31, 78, 121), RGB(255, 255, 255))
    c.ForeColor = IIf(pieno, RGB(255, 255, 255), RGB(31, 41, 55))
    c.BorderColor = IIf(pieno, RGB(31, 78, 121), RGB(203, 213, 225))
    c.HoverColor = IIf(pieno, RGB(37, 99, 155), RGB(239, 246, 255))
    c.HoverForeColor = IIf(pieno, RGB(255, 255, 255), RGB(31, 41, 55))
    c.PressedColor = IIf(pieno, RGB(23, 59, 92), RGB(219, 234, 254))
    c.PressedForeColor = IIf(pieno, RGB(255, 255, 255), RGB(31, 41, 55))
End Sub

Public Sub EliminaMascheraSeEsiste(ByVal nome As String)
    Dim o As AccessObject
    For Each o In CurrentProject.AllForms
        If o.Name = nome Then
            If o.IsLoaded Then DoCmd.Close acForm, nome, acSaveNo
            DoCmd.DeleteObject acForm, nome
            Exit For
        End If
    Next o
End Sub

Public Function EsisteQuery(ByVal nome As String) As Boolean
    Dim q As DAO.QueryDef
    For Each q In CurrentDb.QueryDefs
        If q.Name = nome Then EsisteQuery = True: Exit Function
    Next q
End Function

Private Sub ProprietaDb(ByVal nome As String, ByVal valore As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    db.Properties(nome).Value = valore
    If Err.Number <> 0 Then
        Err.Clear
        db.Properties.Append db.CreateProperty(nome, dbText, valore)
    End If
End Sub
