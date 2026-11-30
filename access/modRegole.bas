Attribute VB_Name = "modRegole"
Option Compare Database
Option Explicit

' ============================================================================
' REGOLE DELLE PRENOTAZIONI (versione Access)
' Usate da Nuova prenotazione e, piu' avanti, da Sposta e Modifica.
'   ControllaProve    -> intervallo minimo tra due prove, validita' della pratica, numero di prove
'   StessoGiorno      -> il candidato ha gia' una prova quel giorno?
'   PrimaDataUtile    -> prima seduta (da domani) con un posto libero che rispetta le regole
'   PostazioneLibera  -> prima postazione libera di un turno (0 = turno completo)
'   PulisciTelefono, EmailValida, TestoPulito -> controlli dei dati scritti
' In Access le prove si contano per CANDIDATO (non piu' per cognome e nome):
' gli omonimi sono candidati diversi.
' Richiede modImpostazioni e modHome (SqlData).
' ============================================================================

' Prove del candidato: Collection di Array(IDPrenotazione, data della seduta)
Public Function ProveCandidato(ByVal idCandidato As Long) As Collection
    Dim rs As DAO.Recordset, col As New Collection
    Set ProveCandidato = col
    If idCandidato = 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT P.IDPrenotazione, S.DataSeduta " & _
        "FROM ((PRENOTAZIONI AS P INNER JOIN PRATICHE AS PR ON P.IDPratica = PR.IDPratica) " & _
        "INNER JOIN TURNI AS T ON P.IDTurno = T.IDTurno) INNER JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
        "WHERE PR.IDCandidato = " & idCandidato & " ORDER BY S.DataSeduta", dbOpenSnapshot)
    Do While Not rs.EOF
        col.Add Array(CLng(rs!IDPrenotazione), CDate(rs!DataSeduta))
        rs.MoveNext
    Loop
    rs.Close
End Function

' Controlla la data d per il candidato (0 = nuovo candidato, nessuna prova).
'   bloccoIntervallo -> meno di 1 mese e 1 giorno da un'altra prova
'   bloccoPratica    -> seduta prima della registrazione o oltre la scadenza, oppure prove esaurite
' dataPratica = data di registrazione (0 = non ancora indicata: niente controlli sulla pratica)
' idEscluso   = prenotazione da non considerare (quella che si sposta), 0 = nessuna
Public Sub ControllaProve(ByVal idCandidato As Long, ByVal d As Date, ByVal dataPratica As Date, ByVal idEscluso As Long, _
                          ByRef bloccoIntervallo As String, ByRef bloccoPratica As String)
    ControllaProveSu ProveCandidato(idCandidato), d, dataPratica, idEscluso, bloccoIntervallo, bloccoPratica
End Sub

Public Sub ControllaProveSu(prove As Collection, ByVal d As Date, ByVal dataPratica As Date, ByVal idEscluso As Long, _
                            ByRef bloccoIntervallo As String, ByRef bloccoPratica As String)
    Dim p As Variant, d0 As Date, primaUtile As Date, scadenza As Date, altre As Long, elenco As String
    Dim mesiInt As Long, giorniInt As Long
    bloccoIntervallo = "": bloccoPratica = ""
    mesiInt = IntervalloMesi(): giorniInt = IntervalloGiorni()
    d = Int(d)
    If dataPratica > 0 Then scadenza = DateAdd("m", MesiValiditaPratica(), Int(dataPratica))

    For Each p In prove
        If p(0) <> idEscluso Then
            d0 = Int(p(1))
            If d0 <> d Then
                If d > d0 Then
                    primaUtile = DateAdd("d", giorniInt, DateAdd("m", mesiInt, d0))
                    If d < primaUtile Then bloccoIntervallo = bloccoIntervallo & "- prova del " & Format$(d0, "dd/mm/yyyy") & _
                        ": la successiva non prima del " & Format$(primaUtile, "dd/mm/yyyy") & vbLf
                Else
                    primaUtile = DateAdd("d", giorniInt, DateAdd("m", mesiInt, d))
                    If d0 < primaUtile Then bloccoIntervallo = bloccoIntervallo & "- prova gia' prenotata il " & Format$(d0, "dd/mm/yyyy") & _
                        ": troppo vicina (con questa data la prova del " & Format$(d0, "dd/mm/yyyy") & " dovrebbe essere dal " & _
                        Format$(primaUtile, "dd/mm/yyyy") & ")" & vbLf
                End If
                If dataPratica > 0 Then
                    If d0 >= Int(dataPratica) And d0 <= scadenza Then
                        altre = altre + 1
                        elenco = elenco & IIf(Len(elenco) > 0, ", ", "") & Format$(d0, "dd/mm/yyyy")
                    End If
                End If
            End If
        End If
    Next p

    If dataPratica > 0 Then
        If d < Int(dataPratica) Then
            bloccoPratica = bloccoPratica & "- la seduta del " & Format$(d, "dd/mm/yyyy") & " e' precedente alla registrazione della pratica (" & _
                            Format$(dataPratica, "dd/mm/yyyy") & ")" & vbLf
        ElseIf d > scadenza Then
            bloccoPratica = bloccoPratica & "- la pratica registrata il " & Format$(dataPratica, "dd/mm/yyyy") & " scade il " & _
                            Format$(scadenza, "dd/mm/yyyy") & ": la seduta del " & Format$(d, "dd/mm/yyyy") & " e' oltre la scadenza" & vbLf
        End If
        If altre >= ProveMassime() Then
            bloccoPratica = bloccoPratica & "- con questa pratica ci sono gia' " & altre & IIf(altre = 1, " prova", " prove") & _
                            " (" & elenco & "): il massimo e' " & ProveMassime() & vbLf
        End If
    End If
End Sub

' Prove del candidato nel periodo di validita' della pratica (per l'indicazione "prove: 1 di 2")
Public Function ProveNellaPratica(ByVal idCandidato As Long, ByVal dataPratica As Date) As Long
    Dim p As Variant, scadenza As Date
    If idCandidato = 0 Or dataPratica = 0 Then Exit Function
    scadenza = DateAdd("m", MesiValiditaPratica(), Int(dataPratica))
    For Each p In ProveCandidato(idCandidato)
        If p(1) >= Int(dataPratica) And p(1) <= scadenza Then ProveNellaPratica = ProveNellaPratica + 1
    Next p
End Function

Public Function StessoGiorno(ByVal idCandidato As Long, ByVal d As Date, ByVal idEscluso As Long) As Boolean
    Dim p As Variant
    For Each p In ProveCandidato(idCandidato)
        If p(0) <> idEscluso And Int(p(1)) = Int(d) Then StessoGiorno = True: Exit Function
    Next p
End Function

' Prima seduta da domani con un posto libero che rispetta le regole.
' Restituisce la data (0 = nessuna) e in idSeduta / idTurno la seduta e il primo turno con posti liberi.
Public Function PrimaDataUtile(ByVal idCandidato As Long, ByVal dataPratica As Date, _
                               ByRef idSeduta As Long, ByRef idTurno As Long) As Date
    Dim prove As Collection, rs As DAO.Recordset, d As Date, scadenza As Date, bl As String, blP As String, p As Variant, ok As Boolean
    idSeduta = 0: idTurno = 0
    Set prove = ProveCandidato(idCandidato)
    If dataPratica > 0 Then scadenza = DateAdd("m", MesiValiditaPratica(), Int(dataPratica))
    Set rs = CurrentDb.OpenRecordset("SELECT IDSeduta, DataSeduta FROM qSeduteFuture WHERE DataSeduta > Date() AND Liberi > 0 ORDER BY DataSeduta", dbOpenSnapshot)
    Do While Not rs.EOF
        d = rs!DataSeduta
        If scadenza > 0 And d > scadenza Then Exit Do
        ControllaProveSu prove, d, dataPratica, 0, bl, blP
        ok = (Len(bl) = 0 And Len(blP) = 0)
        If ok Then
            For Each p In prove
                If Int(p(1)) = Int(d) Then ok = False: Exit For
            Next p
        End If
        If ok Then
            idTurno = PrimoTurnoLibero(rs!idSeduta)
            If idTurno > 0 Then
                idSeduta = rs!idSeduta
                PrimaDataUtile = d
                Exit Do
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

Public Function PrimoTurnoLibero(ByVal idSeduta As Long) As Long
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT IDTurno FROM qOccupazioneTurni WHERE IDSeduta = " & idSeduta & " AND Liberi > 0 ORDER BY Ora", dbOpenSnapshot)
    If Not rs.EOF Then PrimoTurnoLibero = rs!idTurno
    rs.Close
End Function

' Prima postazione libera del turno, tra 1 e i posti della seduta (0 = turno completo)
Public Function PostazioneLibera(ByVal idTurno As Long) As Long
    Dim rs As DAO.Recordset, posti As Long, occupate As String, j As Long
    Set rs = CurrentDb.OpenRecordset("SELECT S.Posti FROM TURNI AS T INNER JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
                                     "WHERE T.IDTurno = " & idTurno, dbOpenSnapshot)
    If Not rs.EOF Then posti = rs!posti
    rs.Close
    Set rs = CurrentDb.OpenRecordset("SELECT Postazione FROM PRENOTAZIONI WHERE IDTurno = " & idTurno, dbOpenSnapshot)
    Do While Not rs.EOF
        occupate = occupate & "|" & rs!Postazione & "|"
        rs.MoveNext
    Loop
    rs.Close
    For j = 1 To posti
        If InStr(occupate, "|" & j & "|") = 0 Then PostazioneLibera = j: Exit Function
    Next j
End Function

' Altre prove future del candidato (testo con le date, "" se nessuna)
Public Function AltrePrenotazioniFuture(ByVal idCandidato As Long, ByVal idEscluso As Long) As String
    Dim p As Variant
    For Each p In ProveCandidato(idCandidato)
        If p(0) <> idEscluso And p(1) >= Date Then
            AltrePrenotazioniFuture = AltrePrenotazioniFuture & IIf(Len(AltrePrenotazioniFuture) > 0, ", ", "") & Format$(p(1), "dd/mm/yyyy")
        End If
    Next p
End Function

' La marca e' gia' usata in un'altra prenotazione? (testo con la data dell'esame, "" se no)
Public Function MarcaGiaUsata(ByVal marca As String, ByVal idEscluso As Long) As String
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT TOP 1 S.DataSeduta, C.Cognome, C.Nome FROM (((PRENOTAZIONI AS P INNER JOIN PRATICHE AS PR ON P.IDPratica = PR.IDPratica) " & _
        "INNER JOIN CANDIDATI AS C ON PR.IDCandidato = C.IDCandidato) INNER JOIN TURNI AS T ON P.IDTurno = T.IDTurno) " & _
        "INNER JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
        "WHERE P.MarcaOperativa = '" & Replace(marca, "'", "''") & "' AND P.IDPrenotazione <> " & idEscluso, dbOpenSnapshot)
    If Not rs.EOF Then MarcaGiaUsata = rs!Cognome & " " & rs!Nome & ", esame del " & Format$(rs!DataSeduta, "dd/mm/yyyy")
    rs.Close
End Function

' ============================== Controlli sui dati scritti ==============================

' Maiuscolo, senza spazi all'inizio, alla fine e doppi
Public Function TestoPulito(ByVal v As Variant) As String
    Dim s As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    s = UCase$(Trim$(CStr(v)))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    TestoPulito = s
End Function

' Cifre di UN numero di telefono: "" se vuoto, "?" se non valido (9-11 cifre; toglie +39 / 0039)
Public Function PulisciTelefono(ByVal v As Variant) As String
    Dim s As String, i As Long, cifre As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then cifre = cifre & Mid$(s, i, 1)
    Next i
    If Left$(cifre, 4) = "0039" Then cifre = Mid$(cifre, 5)
    If Left$(cifre, 2) = "39" And Len(cifre) >= 12 Then cifre = Mid$(cifre, 3)
    If Len(cifre) < 9 Or Len(cifre) > 11 Then PulisciTelefono = "?" Else PulisciTelefono = cifre
End Function

Public Function EmailValida(ByVal e As String) As Boolean
    Dim chiocciola As Long, dominio As String
    chiocciola = InStr(e, "@")
    If chiocciola < 2 Or InStr(chiocciola + 1, e, "@") > 0 Then Exit Function
    If InStr(e, " ") > 0 Or InStr(e, ";") > 0 Then Exit Function
    dominio = Mid$(e, chiocciola + 1)
    If InStr(dominio, ".") < 2 Or Right$(dominio, 1) = "." Or InStr(e, "..") > 0 Then Exit Function
    EmailValida = (Len(dominio) - InStrRev(dominio, ".") >= 2)
End Function
