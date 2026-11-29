Attribute VB_Name = "modModifica"
Option Explicit

' ============================================================================
' MODIFICA DEI DATI DI UNA PRENOTAZIONE
' Dalla finestra "Cerca / Sposta / Annulla", pulsante "Modifica dati":
' cognome, nome, telefono, email, marca operativa, registrazione pratica.
' Data e ora dell'esame si cambiano con "Sposta".
' Se cambia il cognome, viene aggiornato anche il Calendario.
' Ogni modifica viene scritta nel "Registro operazioni".
' Richiede modGestionePrenotazioni e modImpostazioni.
' ============================================================================

' prenotazione da modificare (impostata da frmRicerca prima di aprire frmModifica)
Public gModRiga As Long
Public gModCognome As String
Public gModData As Date
Public gModOra As Double
Public gModSalvata As Boolean

Public Sub ApriModifica(ByVal riga As Long, ByVal cognome As String, ByVal d As Date, ByVal ora As Double)
    gModRiga = riga: gModCognome = cognome: gModData = d: gModOra = ora: gModSalvata = False
    If Not RigaUguale(riga, cognome, d, ora) Then
        MsgBox "L'elenco e' cambiato nel frattempo: ripeti la ricerca.", vbExclamation, "Modifica dati"
        Exit Sub
    End If
    frmModifica.Show
End Sub

' Dati attuali della riga: Array(cognome, nome, telefono, email, marca, data pratica "gg/mm/aaaa" o "")
Public Function DatiPrenotazione(ByVal riga As Long) As Variant
    Dim ws As Worksheet, dp As String
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    If VarType(ws.Cells(riga, GP_COL_EL_PRATICA).Value) = vbDate Then dp = Format$(ws.Cells(riga, GP_COL_EL_PRATICA).Value, "dd/mm/yyyy")
    DatiPrenotazione = Array(TestoPulito(ws.Cells(riga, 3).Value), TestoPulito(ws.Cells(riga, 4).Value), _
                             TestoGrezzo(ws.Cells(riga, 5).Value), LCase$(Replace(TestoGrezzo(ws.Cells(riga, 6).Value), ";", "")), _
                             TestoPulito(ws.Cells(riga, 1).Value), dp)
End Function

' Salva le modifiche. True = salvate (o nessuna modifica). I messaggi li mostra questa funzione.
Public Function SalvaModifica(ByVal cognome As String, ByVal nome As String, ByVal telefono As String, ByVal email As String, _
                              ByVal marca As String, ByVal dataPratica As Date) As Boolean
    Dim wsEl As Worksheet, prima As Variant, cambi As String, elenco As String, cella As Range
    Dim tel As String, bl As String, blP As String, av As String, dpTesto As String
    If SolaLettura("Modifica dati") Then Exit Function

    Set wsEl = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    If Not RigaUguale(gModRiga, gModCognome, gModData, gModOra) Then
        MsgBox "L'elenco e' cambiato nel frattempo: chiudi e ripeti la ricerca.", vbExclamation, "Modifica dati"
        Exit Function
    End If

    ' --- normalizzazione e controlli ---
    cognome = TestoPulito(cognome): nome = TestoPulito(nome)
    email = LCase$(Trim$(Replace(Replace(email, ";", ""), " ", "")))
    marca = UCase$(Replace(Trim$(marca), " ", ""))
    tel = TelefonoNormalizzato(telefono)
    If Len(cognome) = 0 Or Len(nome) = 0 Then MsgBox "Cognome e nome sono obbligatori.", vbExclamation, "Modifica dati": Exit Function
    If tel = "" Then MsgBox "Il telefono e' obbligatorio.", vbExclamation, "Modifica dati": Exit Function
    If tel = "?" Then MsgBox "Telefono non valido: 9-11 cifre (due numeri: separali con /).", vbExclamation, "Modifica dati": Exit Function
    If Len(email) > 0 And Not EmailCorretta(email) Then MsgBox "Email non valida.", vbExclamation, "Modifica dati": Exit Function
    If Not MarcaValida(marca) Then MsgBox "Marca operativa non valida: formato " & MarcaFormatoTesto() & ".", vbExclamation, "Modifica dati": Exit Function
    If dataPratica > Date Then MsgBox "La data di registrazione della pratica non puo' essere nel futuro.", vbExclamation, "Modifica dati": Exit Function

    ' --- cosa cambia ---
    prima = DatiPrenotazione(gModRiga)
    If dataPratica > 0 Then dpTesto = Format$(dataPratica, "dd/mm/yyyy")
    Confronta "Cognome", prima(0), cognome, cambi, elenco
    Confronta "Nome", prima(1), nome, cambi, elenco
    Confronta "Telefono", prima(2), tel, cambi, elenco
    Confronta "Email", prima(3), email, cambi, elenco
    Confronta "Marca", prima(4), marca, cambi, elenco
    Confronta "Registrazione pratica", prima(5), dpTesto, cambi, elenco
    If Len(elenco) = 0 Then
        MsgBox "Nessun dato modificato.", vbInformation, "Modifica dati"
        SalvaModifica = True
        Exit Function
    End If

    ' --- controlli che dipendono da piu' prenotazioni ---
    If cognome <> prima(0) Or nome <> prima(1) Then
        If AltraStessoGiorno(gModRiga, cognome, nome, gModData) Then
            MsgBox cognome & " " & nome & " ha gia' un'altra prenotazione il " & Format$(gModData, "dd/mm/yyyy") & ".", vbExclamation, "Modifica dati"
            Exit Function
        End If
    End If
    If dataPratica > 0 Then
        ControllaProve cognome, nome, gModData, gModRiga, dataPratica, bl, blP, av
        If Len(blP) > 0 Then
            MsgBox "Con questa data di registrazione della pratica la prenotazione non e' valida:" & vbLf & vbLf & blP, vbExclamation, "Modifica dati"
            Exit Function
        End If
    End If

    If MsgBox("Salvo queste modifiche per la prenotazione del " & Format$(gModData, "dddd dd/mm/yyyy") & " ore " & Format$(gModOra, "hh:mm") & "?" & _
              vbLf & vbLf & cambi, vbQuestion + vbYesNo, "Modifica dati") = vbNo Then Exit Function

    ' --- scrittura ---
    On Error GoTo Errore
    If cognome <> prima(0) Then
        Set cella = TrovaCellaCalendario(gModCognome, gModData, gModOra)
        If Not cella Is Nothing Then cella.Value = cognome
    End If
    With wsEl
        .Cells(gModRiga, 1).NumberFormat = "@": .Cells(gModRiga, 1).Value = marca
        .Cells(gModRiga, 3).Value = cognome
        .Cells(gModRiga, 4).Value = nome
        .Cells(gModRiga, 5).NumberFormat = "@": .Cells(gModRiga, 5).Value = tel
        .Cells(gModRiga, 6).Value = IIf(Len(email) > 0 And AggiungiPuntoVirgola(), email & ";", email)
        If dataPratica > 0 Then
            .Cells(gModRiga, GP_COL_EL_PRATICA).NumberFormat = "dd/mm/yyyy"
            .Cells(gModRiga, GP_COL_EL_PRATICA).Value = dataPratica
        Else
            .Cells(gModRiga, GP_COL_EL_PRATICA).ClearContents
        End If
        If .Range(.Cells(gModRiga, 1), .Cells(gModRiga, GP_COL_EL_PRATICA)).Hyperlinks.Count > 0 Then
            .Range(.Cells(gModRiga, 1), .Cells(gModRiga, GP_COL_EL_PRATICA)).Hyperlinks.Delete
        End If
    End With
    RegistraModifica "Modificata: " & elenco, marca
    SalvaModifica = True
    gModSalvata = True
    ThisWorkbook.Save
    If cognome <> prima(0) And cella Is Nothing Then
        MsgBox "Dati salvati." & vbLf & "Nel Calendario pero' non ho trovato " & gModCognome & ": correggi il cognome a mano.", vbExclamation, "Modifica dati"
    Else
        Application.StatusBar = "Modificata la prenotazione di " & cognome & " " & nome & " (" & elenco & ")"
    End If
    Exit Function
Errore:
    MsgBox "Errore durante il salvataggio: " & Err.Description, vbCritical, "Modifica dati"
End Function

Private Sub Confronta(ByVal campo As String, ByVal vecchio As String, ByVal nuovo As String, ByRef cambi As String, ByRef elenco As String)
    If vecchio <> nuovo Then
        cambi = cambi & campo & ":  " & IIf(Len(vecchio) > 0, vecchio, "(vuoto)") & "  >  " & IIf(Len(nuovo) > 0, nuovo, "(vuoto)") & vbLf
        elenco = elenco & IIf(Len(elenco) > 0, ", ", "") & LCase$(campo)
    End If
End Sub

Private Function RigaUguale(ByVal riga As Long, ByVal cognome As String, ByVal d As Date, ByVal ora As Double) As Boolean
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    If riga < 2 Then Exit Function
    If VarType(ws.Cells(riga, 7).Value) <> vbDate Then Exit Function
    RigaUguale = (TestoPulito(ws.Cells(riga, 3).Value) = cognome) And (Int(CDbl(ws.Cells(riga, 7).Value)) = CLng(d)) _
                 And (Abs(OraDi(ws.Cells(riga, 8).Value2) - ora) < 0.0003)
End Function

Private Function AltraStessoGiorno(ByVal rigaEsclusa As Long, ByVal cognome As String, ByVal nome As String, ByVal d As Date) As Boolean
    Dim ws As Worksheet, ult As Long, v As Variant, i As Long
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_EL)
    ult = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    v = ws.Range("A1:G" & ult).Value
    For i = 2 To ult
        If i <> rigaEsclusa And VarType(v(i, 7)) = vbDate Then
            If Int(CDbl(v(i, 7))) = CLng(d) And TestoPulito(v(i, 3)) = cognome And TestoPulito(v(i, 4)) = nome Then
                AltraStessoGiorno = True: Exit Function
            End If
        End If
    Next i
End Function

' Cifre del numero (o "num1 / num2"); "" se vuoto, "?" se non valido
Private Function TelefonoNormalizzato(ByVal s As String) As String
    Dim parti() As String, i As Long, j As Long, cifre As String, ch As String, ris As String
    s = Replace(Replace(s, ";", "/"), "|", "/")
    If Len(Trim$(s)) = 0 Then Exit Function
    parti = Split(s, "/")
    For i = LBound(parti) To UBound(parti)
        cifre = ""
        For j = 1 To Len(parti(i))
            ch = Mid$(parti(i), j, 1)
            If ch Like "#" Then cifre = cifre & ch
        Next j
        If Left$(cifre, 4) = "0039" Then cifre = Mid$(cifre, 5)
        If Left$(cifre, 2) = "39" And Len(cifre) >= 12 Then cifre = Mid$(cifre, 3)
        If Len(cifre) > 0 Then
            If Len(cifre) < 9 Or Len(cifre) > 11 Then TelefonoNormalizzato = "?": Exit Function
            ris = ris & IIf(Len(ris) > 0, " / ", "") & cifre
        End If
    Next i
    If Len(ris) = 0 Then ris = "?"
    TelefonoNormalizzato = ris
End Function

Private Function EmailCorretta(ByVal e As String) As Boolean
    Dim chiocciola As Long, dominio As String
    chiocciola = InStr(e, "@")
    If chiocciola < 2 Or InStr(chiocciola + 1, e, "@") > 0 Then Exit Function
    dominio = Mid$(e, chiocciola + 1)
    If InStr(dominio, ".") < 2 Or Right$(dominio, 1) = "." Or InStr(e, "..") > 0 Then Exit Function
    EmailCorretta = (Len(dominio) - InStrRev(dominio, ".") >= 2)
End Function

Private Sub RegistraModifica(ByVal operazione As String, ByVal marca As String)
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(GP_FOGLIO_REG)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = Now: ws.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Cells(r, 2).Value = Application.UserName
    ws.Cells(r, 3).Value = operazione
    ws.Cells(r, 4).NumberFormat = "@": ws.Cells(r, 4).Value = marca
    ws.Cells(r, 5).NumberFormat = "@": ws.Cells(r, 5).Value = Format$(gModData, "dd/mm/yyyy") & " " & Format$(gModOra, "hh:mm")
End Sub
