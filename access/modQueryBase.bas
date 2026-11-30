Attribute VB_Name = "modQueryBase"
Option Compare Database
Option Explicit

' ============================================================================
' QUERY DI BASE del programma (front-end QUIZ_APP.accdb)
'   CreaQueryBase -> crea (o ricrea) le query qui sotto
'
'   qOccupazioneTurni     ogni turno: posti, prenotati, liberi
'   qSedute               ogni seduta: turni, posti totali, prenotati, liberi
'   qSeduteFuture         come qSedute, da oggi in poi
'   qPrenotatiNomi        (di appoggio) cognome per turno e postazione
'   qCalendario           griglia come il foglio Calendario: data, ora, postazioni P1-P4
'   qPrenotazioniDettaglio  una riga per prenotazione con candidato, pratica e scadenza
'   qControlloPostazioni  prenotazioni in una postazione oltre i posti della seduta
'   qControlloConteggi    una riga con i totali, da confrontare con il file Excel
' Richiede le tabelle collegate (modCollegaTabelle) e modImpostazioni.
' ============================================================================

Public Sub CreaQueryBase()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error GoTo Errore

    Query db, "qOccupazioneTurni", _
        "SELECT S.IDSeduta, S.DataSeduta, T.IDTurno, T.Ora, S.Posti, " & _
        "Count(P.IDPrenotazione) AS Prenotati, S.Posti - Count(P.IDPrenotazione) AS Liberi " & _
        "FROM (SEDUTE AS S INNER JOIN TURNI AS T ON S.IDSeduta = T.IDSeduta) " & _
        "LEFT JOIN PRENOTAZIONI AS P ON T.IDTurno = P.IDTurno " & _
        "GROUP BY S.IDSeduta, S.DataSeduta, T.IDTurno, T.Ora, S.Posti " & _
        "ORDER BY S.DataSeduta, T.Ora;"

    Query db, "qSedute", _
        "SELECT O.IDSeduta, O.DataSeduta, O.Posti, Count(O.IDTurno) AS Turni, Sum(O.Posti) AS PostiTotali, " & _
        "Sum(O.Prenotati) AS Prenotati, Sum(O.Liberi) AS Liberi " & _
        "FROM qOccupazioneTurni AS O " & _
        "GROUP BY O.IDSeduta, O.DataSeduta, O.Posti " & _
        "ORDER BY O.DataSeduta;"

    Query db, "qSeduteFuture", _
        "SELECT * FROM qSedute WHERE DataSeduta >= Date() ORDER BY DataSeduta;"

    Query db, "qPrenotatiNomi", _
        "SELECT P.IDTurno, P.Postazione, C.Cognome " & _
        "FROM (PRENOTAZIONI AS P INNER JOIN PRATICHE AS PR ON P.IDPratica = PR.IDPratica) " & _
        "INNER JOIN CANDIDATI AS C ON PR.IDCandidato = C.IDCandidato;"

    Query db, "qCalendario", _
        "TRANSFORM First(Q.Cognome) AS Nome " & _
        "SELECT S.DataSeduta, Format(S.DataSeduta,""ddd"") AS Giorno, T.Ora, S.Posti " & _
        "FROM (SEDUTE AS S INNER JOIN TURNI AS T ON S.IDSeduta = T.IDSeduta) " & _
        "LEFT JOIN qPrenotatiNomi AS Q ON T.IDTurno = Q.IDTurno " & _
        "GROUP BY S.DataSeduta, Format(S.DataSeduta,""ddd""), T.Ora, S.Posti " & _
        "ORDER BY S.DataSeduta, T.Ora " & _
        "PIVOT ""P"" & Q.Postazione IN (""P1"",""P2"",""P3"",""P4"");"

    Query db, "qPrenotazioniDettaglio", _
        "SELECT P.IDPrenotazione, S.DataSeduta, T.Ora, P.Postazione, C.Cognome, C.Nome, " & _
        "C.Telefono, C.Telefono2, C.Email, P.MarcaOperativa, PR.DataRegistrazione, " & _
        "ScadenzaPratica(PR.DataRegistrazione) AS Scadenza, P.DataPrenotazione, P.Operatore, P.InseritoIl, " & _
        "C.IDCandidato, PR.IDPratica, T.IDTurno, S.IDSeduta " & _
        "FROM (((PRENOTAZIONI AS P INNER JOIN PRATICHE AS PR ON P.IDPratica = PR.IDPratica) " & _
        "INNER JOIN CANDIDATI AS C ON PR.IDCandidato = C.IDCandidato) " & _
        "INNER JOIN TURNI AS T ON P.IDTurno = T.IDTurno) " & _
        "INNER JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
        "ORDER BY S.DataSeduta DESC, T.Ora, P.Postazione;"

    Query db, "qControlloPostazioni", _
        "SELECT S.DataSeduta, T.Ora, P.Postazione, S.Posti, P.IDPrenotazione " & _
        "FROM (PRENOTAZIONI AS P INNER JOIN TURNI AS T ON P.IDTurno = T.IDTurno) " & _
        "INNER JOIN SEDUTE AS S ON T.IDSeduta = S.IDSeduta " & _
        "WHERE P.Postazione > S.Posti " & _
        "ORDER BY S.DataSeduta, T.Ora;"

    Query db, "qControlloConteggi", _
        "SELECT TOP 1 " & _
        "(SELECT Count(*) FROM SEDUTE) AS Sedute, " & _
        "(SELECT Count(*) FROM SEDUTE WHERE DataSeduta >= Date()) AS SeduteFuture, " & _
        "(SELECT Count(*) FROM TURNI) AS Turni, " & _
        "(SELECT Count(*) FROM CANDIDATI) AS Candidati, " & _
        "(SELECT Count(*) FROM PRATICHE) AS Pratiche, " & _
        "(SELECT Count(*) FROM PRATICHE WHERE DataRegistrazione Is Null) AS PraticheSenzaData, " & _
        "(SELECT Count(*) FROM PRENOTAZIONI) AS Prenotazioni, " & _
        "(SELECT Count(*) FROM PRENOTAZIONI AS P1 INNER JOIN (TURNI AS T1 INNER JOIN SEDUTE AS S1 ON T1.IDSeduta = S1.IDSeduta) " & _
        "ON P1.IDTurno = T1.IDTurno WHERE S1.DataSeduta >= Date()) AS PrenotazioniFuture, " & _
        "(SELECT Count(*) FROM REGISTRO) AS RigheRegistro, " & _
        "(SELECT Count(*) FROM INVII_EMAIL) AS InviiEmail, " & _
        "(SELECT Count(*) FROM IMPORT_ANOMALIE) AS Anomalie " & _
        "FROM IMPOSTAZIONI;"

    Application.RefreshDatabaseWindow
    MsgBox "Query create: qOccupazioneTurni, qSedute, qSeduteFuture, qPrenotatiNomi, qCalendario, " & _
           "qPrenotazioniDettaglio, qControlloPostazioni, qControlloConteggi.", vbInformation, "Query di base"
    Exit Sub
Errore:
    MsgBox "Errore nella creazione delle query: " & Err.Description & vbLf & vbLf & _
           "Controlla che le tabelle siano collegate (CollegaTabelle) e che ci sia il modulo modImpostazioni.", _
           vbCritical, "Query di base"
End Sub

Private Sub Query(db As DAO.Database, ByVal nome As String, ByVal sql As String)
    Dim q As DAO.QueryDef
    For Each q In db.QueryDefs
        If StrComp(q.Name, nome, vbTextCompare) = 0 Then db.QueryDefs.Delete nome: Exit For
    Next q
    db.CreateQueryDef nome, sql
End Sub
