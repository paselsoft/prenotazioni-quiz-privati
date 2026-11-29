Attribute VB_Name = "modImportaExcel"
Option Compare Database
Option Explicit

' ============================================================================
' IMPORT DAL FILE EXCEL (PRENOTAZIONE_QUIZ_PRIVATI.xlsm) NEL DATABASE DEI DATI
'   ImportaDaExcel   -> legge una COPIA del file Excel e riempie le tabelle
'   SvuotaAnomalie   -> svuota la tabella IMPORT_ANOMALIE dopo i controlli
'
' Da importare nel file QUIZ_DATI.accdb, dopo CreaDatabase (modCreaDatabase).
' Il file Excel si apre in sola lettura e con le macro disattivate: non viene
' modificato e non parte il backup automatico.
'
' Cosa diventa cosa:
'   Calendario (date, orari, colonna Posti)  -> SEDUTE e TURNI
'   Elenco Candidati                          -> CANDIDATI, PRATICHE, PRENOTAZIONI
'       candidato  = stesso cognome e nome (come nelle macro di Excel)
'       pratica    = data di "Registrazione pratica" (colonna K); le prenotazioni
'                    senza data vanno nella pratica del candidato che copre la data
'                    dell'esame, altrimenti in una pratica "senza data"
'       postazione = la colonna del Calendario dove c'e' il cognome; se manca,
'                    la prima postazione libera del turno
'   Registro operazioni                       -> REGISTRO (email seduta -> INVII_EMAIL)
'   Registro pulizie                          -> REGISTRO_PULIZIE
'   Impostazioni (colonna B)                  -> IMPOSTAZIONI (Valore)
' Tutto avviene in una transazione: se qualcosa va storto non resta niente a meta'.
' Cio' che non torna (cognomi nel Calendario senza prenotazione, righe senza data,
' marche fuori formato...) finisce nella tabella IMPORT_ANOMALIE.
' ATTENZIONE: IMPORT_ANOMALIE contiene nomi e recapiti. Dopo i controlli: SvuotaAnomalie.
' ============================================================================

Private Const XL_UP As Long = -4162
Private Const ASSEGNATO As String = "#ASSEGNATO#"
Private Const TITOLO As String = "Import da Excel"

Private db As DAO.Database
Private rsAnom As DAO.Recordset
Private nAnomalie As Long
Private mesiValidita As Long
Private postiPredef As Long

' --------------------------------------------------------------- avvio
Public Sub ImportaDaExcel()
    Dim percorso As String, ws As DAO.Workspace, inTransazione As Boolean, passo As String
    Dim xl As Object, wb As Object, sh As Object, ult As Long
    Dim vCalD As Variant, vCalF As Variant, vCalP As Variant, vCalK As Variant, ultCal As Long
    Dim vEl As Variant, vElOra As Variant, ultEl As Long
    Dim vReg As Variant, vPul As Variant, vImp As Variant
    Dim sedute As Object, postiSed As Object, turni As Object, slot As Object
    Dim nImp As Long, nNomiCal As Long, nRigheCal As Long, riepilogo As String
    Dim nCand As Long, nPrat As Long, nPratSenza As Long, nPrenValide As Long, nPrenImp As Long
    Dim nSedCreate As Long, nTurniCreati As Long, nReg As Long, nEmail As Long, nPul As Long, nNomiAbbinati As Long

    ' ---------- controlli iniziali ----------
    Set db = DBEngine(0)(0)
    If Not TabellePronte() Then Exit Sub
    If DCount("*", "SEDUTE") + DCount("*", "PRENOTAZIONI") + DCount("*", "CANDIDATI") > 0 Then
        MsgBox "Le tabelle contengono gia' dei dati: l'import si fa su un database vuoto." & vbLf & vbLf & _
               "Per ripeterlo (fase di prova): EliminaTabelleQuiz, CreaDatabase, ImportaDaExcel.", vbExclamation, TITOLO
        Exit Sub
    End If
    percorso = ScegliFileExcel()
    If Len(percorso) = 0 Then Exit Sub

    On Error GoTo Errore
    ' ---------- 1. lettura del file Excel (sola lettura, macro disattivate) ----------
    passo = "apertura del file Excel"
    SysCmd acSysCmdSetStatus, "Lettura del file Excel..."
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.EnableEvents = False
    xl.AutomationSecurity = 3                         ' msoAutomationSecurityForceDisable
    Set wb = xl.Workbooks.Open(FileName:=percorso, UpdateLinks:=0, ReadOnly:=True)

    passo = "lettura del foglio Calendario"
    Set sh = Foglio(wb, "Calendario")
    If sh Is Nothing Then Err.Raise vbObjectError + 1, , "Nel file manca il foglio ""Calendario""."
    ultCal = sh.Cells(sh.Rows.Count, 6).End(XL_UP).Row
    If ultCal < 8 Then ultCal = 8
    vCalD = sh.Range(sh.Cells(1, 4), sh.Cells(ultCal, 4)).Value
    vCalF = sh.Range(sh.Cells(1, 6), sh.Cells(ultCal, 6)).Value2
    vCalP = sh.Range(sh.Cells(1, 7), sh.Cells(ultCal, 10)).Value
    vCalK = sh.Range(sh.Cells(1, 11), sh.Cells(ultCal, 11)).Value

    passo = "lettura del foglio Elenco Candidati"
    Set sh = Foglio(wb, "Elenco Candidati")
    If sh Is Nothing Then Err.Raise vbObjectError + 2, , "Nel file manca il foglio ""Elenco Candidati""."
    ultEl = sh.Cells(sh.Rows.Count, 3).End(XL_UP).Row
    If ultEl < 3 Then ultEl = 3
    vEl = sh.Range("A1:K" & ultEl).Value
    vElOra = sh.Range("H1:H" & ultEl).Value2

    passo = "lettura dei registri e delle impostazioni"
    vReg = LeggiTabella(wb, "Registro operazioni", 6)
    vPul = LeggiTabella(wb, "Registro pulizie", 6)
    vImp = LeggiTabella(wb, "Impostazioni", 2)

    wb.Close False
    Set wb = Nothing
    xl.Quit
    Set xl = Nothing

    ' ---------- 2. scrittura nel database, in una transazione ----------
    Set ws = DBEngine(0)
    ws.BeginTrans
    inTransazione = True
    Set rsAnom = db.OpenRecordset("IMPORT_ANOMALIE", dbOpenDynaset, dbAppendOnly)
    nAnomalie = 0

    passo = "impostazioni"
    SysCmd acSysCmdSetStatus, "Import: impostazioni..."
    nImp = ImportaImpostazioni(vImp)
    mesiValidita = Val(Nz(DLookupDb("IMPOSTAZIONI", "Valore", "Parametro = 'Mesi di validita'' della pratica'"), "6"))
    If mesiValidita < 1 Then mesiValidita = 6
    postiPredef = Val(Nz(DLookupDb("IMPOSTAZIONI", "Valore", "Parametro = 'Posti privatisti per turno (nuove sedute)'"), "3"))
    If postiPredef < 1 Or postiPredef > 4 Then postiPredef = 3

    passo = "sedute e turni dal Calendario"
    SysCmd acSysCmdSetStatus, "Import: sedute e turni..."
    Set sedute = CreateObject("Scripting.Dictionary")     ' CLng(data) -> IDSeduta
    Set postiSed = CreateObject("Scripting.Dictionary")   ' CLng(data) -> posti
    Set turni = CreateObject("Scripting.Dictionary")      ' "data|minuti" -> IDTurno
    Set slot = CreateObject("Scripting.Dictionary")       ' "data|minuti" -> Array(1..4) dei cognomi nel Calendario
    ImportaCalendario vCalD, vCalF, vCalP, vCalK, ultCal, sedute, postiSed, turni, slot, nNomiCal, nRigheCal

    passo = "candidati, pratiche e prenotazioni"
    SysCmd acSysCmdSetStatus, "Import: candidati e prenotazioni..."
    ImportaElenco vEl, vElOra, ultEl, sedute, postiSed, turni, slot, _
                  nCand, nPrat, nPratSenza, nPrenValide, nPrenImp, nSedCreate, nTurniCreati, nNomiAbbinati

    passo = "registro operazioni"
    SysCmd acSysCmdSetStatus, "Import: registri..."
    ImportaRegistro vReg, sedute, nReg, nEmail
    passo = "registro pulizie"
    nPul = ImportaPulizie(vPul)

    passo = "riepilogo"
    riepilogo = "File: " & percorso & vbCrLf & vbCrLf & _
        "Impostazioni aggiornate: " & nImp & vbCrLf & _
        "Sedute: " & sedute.Count & " (di cui " & nSedCreate & " create perche' mancavano nel Calendario)" & vbCrLf & _
        "Turni: " & turni.Count & " (di cui " & nTurniCreati & " creati)" & vbCrLf & _
        "Candidati: " & nCand & vbCrLf & _
        "Pratiche: " & nPrat & " (di cui " & nPratSenza & " senza data di registrazione)" & vbCrLf & _
        "Prenotazioni in Elenco Candidati con data e ora: " & nPrenValide & vbCrLf & _
        "Prenotazioni importate: " & nPrenImp & IIf(nPrenImp < nPrenValide, "   <-- " & (nPrenValide - nPrenImp) & " NON importate, vedi anomalie", "") & vbCrLf & _
        "Cognomi nel Calendario: " & nNomiCal & ", abbinati a una prenotazione: " & nNomiAbbinati & vbCrLf & _
        "Registro operazioni: " & nReg & " righe, invii email: " & nEmail & vbCrLf & _
        "Registro pulizie: " & nPul & " righe" & vbCrLf & _
        "Anomalie da controllare: " & nAnomalie
    Anomalia "Riepilogo dell'import", Format$(Now, "dd/mm/yyyy hh:nn"), riepilogo
    ScriviRegistro "Import da Excel: " & nPrenImp & " prenotazioni"

    rsAnom.Close
    Set rsAnom = Nothing
    ws.CommitTrans
    inTransazione = False
    SysCmd acSysCmdClearStatus

    MsgBox "Import completato." & vbLf & vbLf & Replace(riepilogo, vbCrLf, vbLf) & vbLf & vbLf & _
           IIf(nAnomalie > 0, "Apri la tabella IMPORT_ANOMALIE e controlla le righe una per una." & vbLf & _
           "Contiene nomi e recapiti: alla fine dei controlli lancia SvuotaAnomalie.", "Nessuna anomalia."), _
           IIf(nAnomalie > 0, vbExclamation, vbInformation), TITOLO
    Application.RefreshDatabaseWindow
    Exit Sub

Errore:
    Dim descrizione As String
    descrizione = Err.Description
    On Error Resume Next
    If inTransazione Then ws.Rollback
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
    Set rsAnom = Nothing
    SysCmd acSysCmdClearStatus
    MsgBox "Import NON eseguito: errore durante " & passo & "." & vbLf & descrizione & vbLf & vbLf & _
           "Il database e' rimasto com'era (nessun dato scritto).", vbCritical, TITOLO
End Sub

' Svuota la tabella delle anomalie (contiene nomi e recapiti): da lanciare dopo i controlli
Public Sub SvuotaAnomalie()
    If MsgBox("Svuoto la tabella IMPORT_ANOMALIE?", vbQuestion + vbYesNo, TITOLO) = vbNo Then Exit Sub
    CurrentDb.Execute "DELETE FROM IMPORT_ANOMALIE", dbFailOnError
    MsgBox "Tabella IMPORT_ANOMALIE svuotata.", vbInformation, TITOLO
End Sub

' --------------------------------------------------------------- impostazioni
Private Function ImportaImpostazioni(v As Variant) As Long
    Dim rs As DAO.Recordset, i As Long, nome As String, valore As String
    If Not IsArray(v) Then Exit Function
    Set rs = db.OpenRecordset("IMPOSTAZIONI", dbOpenDynaset)
    For i = 1 To UBound(v, 1)
        nome = Testo(v(i, 1))
        If Len(nome) > 0 And Not IsError(v(i, 2)) Then
            rs.FindFirst "Parametro = '" & Replace(nome, "'", "''") & "'"
            If Not rs.NoMatch And nome <> "Versione database" Then
                valore = Testo(v(i, 2))
                valore = Replace(Replace(valore, vbCrLf, vbLf), vbLf, vbCrLf)
                rs.Edit
                rs!valore = NullSe(valore)
                rs.Update
                ImportaImpostazioni = ImportaImpostazioni + 1
            End If
        End If
    Next i
    rs.Close
End Function

' --------------------------------------------------------------- Calendario
Private Sub ImportaCalendario(vD As Variant, vF As Variant, vP As Variant, vK As Variant, ByVal ult As Long, _
                              sedute As Object, postiSed As Object, turni As Object, slot As Object, _
                              ByRef nNomi As Long, ByRef nRighe As Long)
    Dim rsS As DAO.Recordset, rsT As DAO.Recordset, i As Long, j As Long, d As Date, minuti As Long
    Dim p As Long, chiave As String, nomi(1 To 4) As String, elencoNomi As String, kD As Long

    Set rsS = db.OpenRecordset("SEDUTE", dbOpenDynaset, dbAppendOnly)
    Set rsT = db.OpenRecordset("TURNI", dbOpenDynaset, dbAppendOnly)
    For i = 7 To ult
        elencoNomi = ""
        For j = 1 To 4
            nomi(j) = Pulito(vP(i, j))
            If Len(nomi(j)) > 0 Then elencoNomi = elencoNomi & IIf(Len(elencoNomi) > 0, ", ", "") & nomi(j)
        Next j
        If TurnoValido(vD(i, 1), vF(i, 1)) Then
            nRighe = nRighe + 1
            d = Int(CDbl(vD(i, 1)))
            kD = CLng(d)
            minuti = MinutiDi(vF(i, 1))
            p = PostiDa(vK(i, 1))
            If Not sedute.Exists(kD) Then
                sedute.Add kD, NuovaSeduta(rsS, d, p)
                postiSed.Add kD, p
            ElseIf p <> postiSed(kD) Then
                Anomalia "Posti diversi tra i turni della stessa seduta", Format$(d, "dd/mm/yyyy"), _
                         "Riga " & i & " del Calendario: " & p & " posti, altri turni: " & postiSed(kD) & _
                         ". Nella seduta importata valgono " & IIf(p > postiSed(kD), p, postiSed(kD)) & " posti."
                If p > postiSed(kD) Then
                    db.Execute "UPDATE SEDUTE SET Posti = " & p & " WHERE IDSeduta = " & sedute(kD), dbFailOnError
                    postiSed(kD) = p
                End If
            End If
            chiave = CStr(kD) & "|" & minuti
            If turni.Exists(chiave) Then
                Anomalia "Turno ripetuto nel Calendario (riga ignorata)", Format$(d, "dd/mm/yyyy") & " " & OraTesto(minuti), _
                         "Riga " & i & IIf(Len(elencoNomi) > 0, ". Cognomi in questa riga (non importati): " & elencoNomi, "")
            Else
                turni.Add chiave, NuovoTurno(rsT, sedute(kD), minuti)
                slot.Add chiave, nomi
                For j = 1 To 4
                    If Len(nomi(j)) > 0 Then nNomi = nNomi + 1
                Next j
            End If
        ElseIf Len(elencoNomi) > 0 And Not RigaIntestazione(nomi) Then
            Anomalia "Cognomi in una riga del Calendario senza data o ora valida (non importati)", "Calendario riga " & i, elencoNomi
        End If
    Next i
    rsS.Close
    rsT.Close
End Sub

' --------------------------------------------------------------- Elenco Candidati
Private Sub ImportaElenco(v As Variant, vOra As Variant, ByVal ult As Long, _
                          sedute As Object, postiSed As Object, turni As Object, slot As Object, _
                          ByRef nCand As Long, ByRef nPrat As Long, ByRef nPratSenza As Long, _
                          ByRef nValide As Long, ByRef nImportate As Long, ByRef nSedCreate As Long, _
                          ByRef nTurniCreati As Long, ByRef nAbbinati As Long)
    Dim i As Long, j As Long, k As Long, n As Long, cognome As String, nome As String, chiave As String
    Dim marca As String, d As Date, minuti As Long, dp As Date, riga As String, tel As String, email As String
    Dim pren() As Variant, candidati As Object, info As Variant, idCand As Object, perCand As Object
    Dim rs As DAO.Recordset, rsS As DAO.Recordset, rsT As DAO.Recordset, ck As Variant, idx As Variant
    Dim pratiche As Object, senzaData As Long, migliore As Date, idPrat As Long, reg As Variant
    Dim chiaveTurno As String, nomi As Variant, posto As Long, maxPosti As Long, kD As Long
    Dim telefoni() As String

    ' ---------- passo 1: righe valide in memoria ----------
    ' pren(n) = Array(0 riga, 1 chiave candidato, 2 marca, 3 data prenotazione, 4 data esame, 5 minuti,
    '                 6 operatore, 7 inserito il, 8 data pratica, 9 IDTurno, 10 postazione, 11 IDPratica)
    ReDim pren(1 To ult)
    Set candidati = CreateObject("Scripting.Dictionary")  ' chiave -> Array(cognome, nome, tel1, tel2, email, telefoni visti)
    For i = 2 To ult
        cognome = Pulito(v(i, 3))
        nome = Pulito(v(i, 4))
        marca = UCase$(Replace(Testo(v(i, 1)), " ", ""))
        riga = "Elenco riga " & i
        If Len(cognome) = 0 Then
            If RigaNonVuota(v, i) Then Anomalia "Riga dell'elenco senza cognome (non importata)", riga, _
                "Marca " & marca & ", nome " & nome & ", telefono " & Testo(v(i, 5))
        ElseIf VarType(v(i, 7)) <> vbDate Or MinutiDi(vOra(i, 1)) <= 0 Then
            Anomalia "Prenotazione senza data o ora dell'esame (non importata)", riga, cognome & " " & nome & ", marca " & marca
        Else
            If Len(nome) = 0 Then
                nome = "-"
                Anomalia "Nome mancante (importato come ""-"")", riga, cognome & ", marca " & marca
            End If
            nValide = nValide + 1
            n = n + 1
            chiave = cognome & "|" & nome
            d = Int(CDbl(v(i, 7)))
            dp = 0
            If VarType(v(i, 11)) = vbDate Then dp = Int(CDbl(v(i, 11)))
            If dp > Date Then
                Anomalia "Data di registrazione della pratica nel futuro (ignorata)", riga, cognome & " " & nome & ": " & Format$(dp, "dd/mm/yyyy")
                dp = 0
            End If
            If Len(marca) = 0 Then
                Anomalia "Marca operativa mancante", riga, cognome & " " & nome & ", esame del " & Format$(d, "dd/mm/yyyy")
            ElseIf Not (marca Like "##[A-Z][A-Z]######") Then
                Anomalia "Marca operativa fuori formato (importata cosi' com'e')", riga, cognome & " " & nome & ": " & marca
            End If
            pren(n) = Array(i, chiave, marca, IIf(VarType(v(i, 2)) = vbDate, v(i, 2), Null), d, MinutiDi(vOra(i, 1)), _
                            Testo(v(i, 9)), IIf(VarType(v(i, 10)) = vbDate, v(i, 10), Null), dp, 0&, 0&, 0&)

            ' recapiti: le righe in alto sono le piu' recenti
            tel = Testo(v(i, 5))
            email = EmailPulite(Testo(v(i, 6)))
            If Not candidati.Exists(chiave) Then
                telefoni = DividiTelefono(tel)
                candidati.Add chiave, Array(cognome, nome, telefoni(0), telefoni(1), email, _
                                            IIf(Len(SoloCifre(tel)) > 0, "|" & SoloCifre(tel) & "|", "|"))
            Else
                info = candidati(chiave)
                If Len(info(4)) = 0 And Len(email) > 0 Then info(4) = email
                If Len(info(2)) = 0 And Len(tel) > 0 Then
                    telefoni = DividiTelefono(tel)
                    info(2) = telefoni(0): info(3) = telefoni(1)
                End If
                If Len(SoloCifre(tel)) > 0 And InStr(info(5), "|" & SoloCifre(tel) & "|") = 0 Then info(5) = info(5) & SoloCifre(tel) & "|"
                candidati(chiave) = info
            End If
        End If
    Next i
    If n = 0 Then Exit Sub

    ' ---------- passo 2: candidati ----------
    Set idCand = CreateObject("Scripting.Dictionary")
    Set rs = db.OpenRecordset("CANDIDATI", dbOpenDynaset, dbAppendOnly)
    For Each ck In candidati.Keys
        info = candidati(ck)
        rs.AddNew
        rs!cognome = Left$(info(0), 60)
        rs!nome = Left$(info(1), 60)
        rs!Telefono = NullSe(Left$(info(2), 40))
        rs!Telefono2 = NullSe(Left$(info(3), 40))
        rs!email = NullSe(Left$(info(4), 150))
        idCand.Add ck, rs!IDCandidato.Value
        rs.Update
        nCand = nCand + 1
        If UBound(Split(Mid$(info(5), 2), "|")) > 1 Then        ' piu' di un numero diverso
            Anomalia "Stesso cognome e nome con telefoni diversi: controllare se sono due persone", info(0) & " " & info(1), _
                     "Numeri trovati: " & Replace(Mid$(Left$(info(5), Len(info(5)) - 1), 2), "|", ", ") & _
                     ". Importato come un solo candidato con le prove di tutti."
        End If
    Next ck
    rs.Close

    ' ---------- passo 3: pratiche ----------
    Set perCand = CreateObject("Scripting.Dictionary")     ' chiave candidato -> elenco di indici in pren()
    For k = 1 To n
        If Not perCand.Exists(pren(k)(1)) Then perCand.Add pren(k)(1), CStr(k) Else perCand(pren(k)(1)) = perCand(pren(k)(1)) & ";" & k
    Next k
    Set rs = db.OpenRecordset("PRATICHE", dbOpenDynaset, dbAppendOnly)
    For Each ck In perCand.Keys
        Set pratiche = CreateObject("Scripting.Dictionary")  ' CLng(data registrazione) -> IDPratica
        senzaData = 0
        For Each idx In Split(perCand(ck), ";")              ' pratiche con data
            dp = pren(CLng(idx))(8)
            If dp > 0 And Not pratiche.Exists(CLng(dp)) Then
                rs.AddNew
                rs!IDCandidato = idCand(ck)
                rs!DataRegistrazione = dp
                pratiche.Add CLng(dp), rs!IDPratica.Value
                rs.Update
                nPrat = nPrat + 1
            End If
        Next idx
        For Each idx In Split(perCand(ck), ";")              ' a ogni prenotazione la sua pratica
            dp = pren(CLng(idx))(8)
            d = pren(CLng(idx))(4)
            idPrat = 0
            If dp > 0 Then
                idPrat = pratiche(CLng(dp))
            Else
                migliore = 0
                For Each reg In pratiche.Keys                 ' pratica piu' recente che copre la data dell'esame
                    If CDate(reg) <= d And d <= DateAdd("m", mesiValidita, CDate(reg)) And CDate(reg) > migliore Then
                        migliore = CDate(reg): idPrat = pratiche(reg)
                    End If
                Next reg
                If idPrat = 0 Then
                    If senzaData = 0 Then
                        rs.AddNew
                        rs!IDCandidato = idCand(ck)
                        senzaData = rs!IDPratica.Value
                        rs.Update
                        nPrat = nPrat + 1: nPratSenza = nPratSenza + 1
                    End If
                    idPrat = senzaData
                End If
            End If
            info = pren(CLng(idx)): info(11) = idPrat: pren(CLng(idx)) = info
        Next idx
    Next ck
    rs.Close

    ' ---------- passo 4: turno e postazione ----------
    Set rsS = db.OpenRecordset("SEDUTE", dbOpenDynaset, dbAppendOnly)
    Set rsT = db.OpenRecordset("TURNI", dbOpenDynaset, dbAppendOnly)
    For k = 1 To n                                   ' turni mancanti nel Calendario
        info = pren(k)
        kD = CLng(info(4))
        chiaveTurno = CStr(kD) & "|" & info(5)
        If Not turni.Exists(chiaveTurno) Then
            If Not sedute.Exists(kD) Then
                sedute.Add kD, NuovaSeduta(rsS, CDate(info(4)), postiPredef)
                postiSed.Add kD, postiPredef
                nSedCreate = nSedCreate + 1
                Anomalia "Seduta non presente nel Calendario: creata", Format$(info(4), "dd/mm/yyyy"), _
                         "Creata con " & postiPredef & " posti per la prenotazione della riga " & info(0) & " dell'elenco."
            End If
            turni.Add chiaveTurno, NuovoTurno(rsT, sedute(kD), CLng(info(5)))
            slot.Add chiaveTurno, Array("", "", "", "", "")
            nTurniCreati = nTurniCreati + 1
            Anomalia "Turno non presente nel Calendario: creato", Format$(info(4), "dd/mm/yyyy") & " " & OraTesto(CLng(info(5))), _
                     "Per la prenotazione della riga " & info(0) & " dell'elenco."
        End If
        info(9) = turni(chiaveTurno)
        pren(k) = info
    Next k
    rsS.Close
    rsT.Close

    For k = 1 To n                                   ' a) postazione in cui il cognome e' scritto nel Calendario
        info = pren(k)
        chiaveTurno = CStr(CLng(info(4))) & "|" & info(5)
        nomi = slot(chiaveTurno)
        cognome = Split(info(1), "|")(0)
        For j = 1 To 4
            If nomi(j) = cognome Then
                nomi(j) = ASSEGNATO
                slot(chiaveTurno) = nomi
                info(10) = j
                pren(k) = info
                nAbbinati = nAbbinati + 1
                Exit For
            End If
        Next j
    Next k

    For k = 1 To n                                   ' b) cognome scritto in modo diverso nello stesso turno
        info = pren(k)
        If info(10) = 0 Then
            chiaveTurno = CStr(CLng(info(4))) & "|" & info(5)
            nomi = slot(chiaveTurno)
            For j = 1 To 4
                If Len(nomi(j)) > 0 And nomi(j) <> ASSEGNATO Then
                    If NomeSimile(nomi(j), Split(info(1), "|")(0), Split(info(1), "|")(1)) Then
                        Anomalia "Cognome scritto in modo diverso nel Calendario: abbinato", _
                                 Format$(info(4), "dd/mm/yyyy") & " " & OraTesto(CLng(info(5))), _
                                 "Calendario: " & nomi(j) & " - elenco: " & Replace(info(1), "|", " ") & ", postazione " & j
                        nomi(j) = ASSEGNATO
                        slot(chiaveTurno) = nomi
                        info(10) = j
                        pren(k) = info
                        nAbbinati = nAbbinati + 1
                        Exit For
                    End If
                End If
            Next j
        End If
    Next k

    For k = 1 To n                                   ' c) le altre: prima postazione libera
        info = pren(k)
        If info(10) = 0 Then
            chiaveTurno = CStr(CLng(info(4))) & "|" & info(5)
            nomi = slot(chiaveTurno)
            maxPosti = postiSed(CLng(info(4)))
            posto = 0
            For j = 1 To 4
                If Len(nomi(j)) = 0 Then
                    If j <= maxPosti Or posto = 0 Then posto = j
                    If j <= maxPosti Then Exit For
                End If
            Next j
            cognome = Split(info(1), "|")(0) & " " & Split(info(1), "|")(1)
            If posto = 0 Then
                Anomalia "Turno completo nel Calendario: prenotazione NON importata", _
                         Format$(info(4), "dd/mm/yyyy") & " " & OraTesto(CLng(info(5))), _
                         cognome & ", marca " & info(2) & " (riga " & info(0) & " dell'elenco)"
            Else
                nomi(posto) = ASSEGNATO
                slot(chiaveTurno) = nomi
                info(10) = posto
                pren(k) = info
                Anomalia IIf(posto > maxPosti, "Prenotazione non scritta nel Calendario: messa in una postazione oltre i posti della seduta", _
                                               "Prenotazione non scritta nel Calendario: messa nella prima postazione libera"), _
                         Format$(info(4), "dd/mm/yyyy") & " " & OraTesto(CLng(info(5))), _
                         cognome & ", postazione " & posto & " (riga " & info(0) & " dell'elenco)"
            End If
        End If
    Next k

    For Each ck In slot.Keys                         ' cognomi del Calendario rimasti senza prenotazione
        nomi = slot(ck)
        For j = 1 To 4
            If Len(nomi(j)) > 0 And nomi(j) <> ASSEGNATO Then
                Anomalia "Cognome nel Calendario senza prenotazione in elenco (non importato)", _
                         Format$(CDate(CLng(Split(ck, "|")(0))), "dd/mm/yyyy") & " " & OraTesto(CLng(Split(ck, "|")(1))), _
                         nomi(j) & ", postazione " & j
            End If
        Next j
    Next ck

    ' ---------- passo 5: prenotazioni ----------
    Set rs = db.OpenRecordset("PRENOTAZIONI", dbOpenDynaset, dbAppendOnly)
    For k = 1 To n
        info = pren(k)
        If info(10) > 0 Then
            rs.AddNew
            rs!IDPratica = info(11)
            rs!IDTurno = info(9)
            rs!Postazione = info(10)
            rs!MarcaOperativa = NullSe(Left$(info(2), 20))
            rs!DataPrenotazione = IIf(IsNull(info(3)), Null, Int(CDbl(Nz(info(3), 0))))
            rs!Operatore = NullSe(Left$(info(6), 60))
            rs!InseritoIl = info(7)
            rs.Update
            nImportate = nImportate + 1
        End If
    Next k
    rs.Close
End Sub

' --------------------------------------------------------------- registri
Private Sub ImportaRegistro(v As Variant, sedute As Object, ByRef nReg As Long, ByRef nEmail As Long)
    Dim rsR As DAO.Recordset, rsE As DAO.Recordset, i As Long, op As String, quando As Date, dSed As Date
    If Not IsArray(v) Then Exit Sub
    Set rsR = db.OpenRecordset("REGISTRO", dbOpenDynaset, dbAppendOnly)
    Set rsE = db.OpenRecordset("INVII_EMAIL", dbOpenDynaset, dbAppendOnly)
    For i = 2 To UBound(v, 1)
        op = Testo(v(i, 3))
        If Len(op) > 0 Then
            quando = DataDa(v(i, 1))
            If quando = 0 Then
                Anomalia "Riga del Registro operazioni senza data (non importata)", "Registro riga " & i, op
            Else
                dSed = 0
                If Left$(op, 12) = "Email seduta" Then dSed = Int(DataDa(v(i, 5)))
                If dSed > 0 And sedute.Exists(CLng(dSed)) Then
                    rsE.AddNew
                    rsE!IDSeduta = sedute(CLng(dSed))
                    rsE!InviataIl = quando
                    rsE!Operatore = NullSe(Left$(Testo(v(i, 2)), 60))
                    rsE!Destinatari = NumeroTraParentesi(op)
                    rsE.Update
                    nEmail = nEmail + 1
                Else
                    If Left$(op, 12) = "Email seduta" Then Anomalia "Invio email di una seduta non presente: messo nel Registro", _
                        "Registro riga " & i, op & " - seduta " & TestoCella(v(i, 5))
                    rsR.AddNew
                    rsR!DataOra = quando
                    rsR!Operatore = NullSe(Left$(Testo(v(i, 2)), 60))
                    rsR!Operazione = Left$(op, 100)
                    rsR!MarcaOperativa = NullSe(Left$(Testo(v(i, 4)), 20))
                    rsR!Prima = NullSe(Left$(TestoCella(v(i, 5)), 30))
                    rsR!Dopo = NullSe(Left$(TestoCella(v(i, 6)), 30))
                    rsR.Update
                    nReg = nReg + 1
                End If
            End If
        End If
    Next i
    rsR.Close
    rsE.Close
End Sub

Private Function ImportaPulizie(v As Variant) As Long
    Dim rs As DAO.Recordset, i As Long, quando As Date
    If Not IsArray(v) Then Exit Function
    Set rs = db.OpenRecordset("REGISTRO_PULIZIE", dbOpenDynaset, dbAppendOnly)
    For i = 2 To UBound(v, 1)
        quando = DataDa(v(i, 1))
        If quando > 0 Then
            rs.AddNew
            rs!DataOra = quando
            rs!Operatore = NullSe(Left$(Testo(v(i, 2)), 60))
            If DataDa(v(i, 3)) > 0 Then rs!Soglia = Int(DataDa(v(i, 3)))
            rs!PrenotazioniEliminate = Val(Testo(v(i, 4)))
            rs!CognomiCancellati = Val(Testo(v(i, 5)))
            rs!RigheDaVerificare = Val(Testo(v(i, 6)))
            rs.Update
            ImportaPulizie = ImportaPulizie + 1
        End If
    Next i
    rs.Close
End Function

Private Sub ScriviRegistro(ByVal operazione As String)
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset("REGISTRO", dbOpenDynaset, dbAppendOnly)
    rs.AddNew
    rs!DataOra = Now
    rs!Operatore = NullSe(Left$(Environ$("USERNAME"), 60))
    rs!operazione = Left$(operazione, 100)
    rs.Update
    rs.Close
End Sub

' --------------------------------------------------------------- scrittura
Private Function NuovaSeduta(rs As DAO.Recordset, ByVal d As Date, ByVal posti As Long) As Long
    rs.AddNew
    rs!DataSeduta = d
    rs!posti = posti
    NuovaSeduta = rs!IDSeduta.Value
    rs.Update
End Function

Private Function NuovoTurno(rs As DAO.Recordset, ByVal idSeduta As Long, ByVal minuti As Long) As Long
    rs.AddNew
    rs!idSeduta = idSeduta
    rs!Ora = TimeSerial(minuti \ 60, minuti Mod 60, 0)
    NuovoTurno = rs!IDTurno.Value
    rs.Update
End Function

Private Sub Anomalia(ByVal tipo As String, ByVal riferimento As String, ByVal dettaglio As String)
    rsAnom.AddNew
    rsAnom!tipo = Left$(tipo, 100)
    rsAnom!riferimento = NullSe(Left$(riferimento, 120))
    rsAnom!dettaglio = NullSe(dettaglio)
    rsAnom.Update
    nAnomalie = nAnomalie + 1
End Sub

' --------------------------------------------------------------- lettura Excel
Private Function ScegliFileExcel() As String
    Dim fd As Object
    Set fd = Application.FileDialog(3)               ' msoFileDialogFilePicker
    fd.Title = "Scegli una COPIA del file Excel delle prenotazioni"
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add "File Excel", "*.xlsm;*.xlsx;*.xls"
    If fd.Show Then ScegliFileExcel = fd.SelectedItems(1)
End Function

Private Function Foglio(wb As Object, ByVal nome As String) As Object
    Dim s As Object
    For Each s In wb.Worksheets
        If StrComp(s.Name, nome, vbTextCompare) = 0 Then Set Foglio = s: Exit Function
    Next s
End Function

' Legge le colonne 1..colonne di un foglio fino all'ultima riga con la colonna A piena (Empty se manca)
Private Function LeggiTabella(wb As Object, ByVal nome As String, ByVal colonne As Long) As Variant
    Dim sh As Object, ult As Long
    Set sh = Foglio(wb, nome)
    If sh Is Nothing Then Exit Function
    ult = sh.Cells(sh.Rows.Count, 1).End(XL_UP).Row
    If ult < 2 Then Exit Function
    LeggiTabella = sh.Range(sh.Cells(1, 1), sh.Cells(ult, colonne)).Value
End Function

Private Function TabellePronte() As Boolean
    Dim n As Variant, td As DAO.TableDef, trovata As Boolean, mancanti As String
    For Each n In Array("CANDIDATI", "PRATICHE", "SEDUTE", "TURNI", "PRENOTAZIONI", "INVII_EMAIL", _
                        "REGISTRO", "REGISTRO_PULIZIE", "IMPOSTAZIONI", "IMPORT_ANOMALIE")
        trovata = False
        For Each td In db.TableDefs
            If StrComp(td.Name, CStr(n), vbTextCompare) = 0 Then trovata = True: Exit For
        Next td
        If Not trovata Then mancanti = mancanti & "- " & n & vbLf
    Next n
    If Len(mancanti) > 0 Then
        MsgBox "Mancano queste tabelle:" & vbLf & vbLf & mancanti & vbLf & "Lancia prima CreaDatabase (modulo modCreaDatabase).", vbExclamation, TITOLO
    Else
        TabellePronte = True
    End If
End Function

' DLookup che legge dentro la transazione in corso (DLookup normale non vede i dati non ancora confermati)
Private Function DLookupDb(ByVal tabella As String, ByVal campo As String, ByVal condizione As String) As Variant
    Dim rs As DAO.Recordset
    DLookupDb = Null
    Set rs = db.OpenRecordset("SELECT [" & campo & "] FROM [" & tabella & "] WHERE " & condizione, dbOpenSnapshot)
    If Not rs.EOF Then DLookupDb = rs.Fields(0).Value
    rs.Close
End Function

' --------------------------------------------------------------- conversioni
Private Function TurnoValido(ByVal dataCella As Variant, ByVal oraCella As Variant) As Boolean
    If IsError(dataCella) Or IsError(oraCella) Then Exit Function
    If VarType(dataCella) <> vbDate Then Exit Function
    If IsNumeric(oraCella) And Len(Trim$(CStr(oraCella))) > 0 Then TurnoValido = (MinutiDi(oraCella) > 0)
End Function

' Minuti dalla mezzanotte (arrotondati), -1 se non e' un orario
Private Function MinutiDi(ByVal v As Variant) As Long
    Dim x As Double
    MinutiDi = -1
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    If Len(Trim$(CStr(v))) = 0 Then Exit Function
    x = CDbl(v) - Int(CDbl(v))
    MinutiDi = Int(x * 1440 + 0.5)
    If MinutiDi >= 1440 Then MinutiDi = MinutiDi - 1440
End Function

Private Function OraTesto(ByVal minuti As Long) As String
    OraTesto = Format$(minuti \ 60, "00") & ":" & Format$(minuti Mod 60, "00")
End Function

Private Function PostiDa(ByVal v As Variant) As Long
    PostiDa = postiPredef
    If IsError(v) Then Exit Function
    If IsNumeric(v) And Len(Trim$(CStr(v))) > 0 Then
        If CLng(v) >= 1 And CLng(v) <= 4 Then PostiDa = CLng(v)
    End If
End Function

' Data (con ora) da una cella: valore data oppure testo "gg/mm/aaaa [hh:mm]"; 0 se non e' una data
Private Function DataDa(ByVal v As Variant) As Date
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then DataDa = CDate(v): Exit Function
    If IsNumeric(v) Then Exit Function
    s = Trim$(CStr(v))
    If s Like "##/##/####*" Then
        On Error Resume Next
        DataDa = DateSerial(CInt(Mid$(s, 7, 4)), CInt(Mid$(s, 4, 2)), CInt(Left$(s, 2)))
        If Mid$(s, 12, 5) Like "##:##" Then DataDa = DataDa + TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), 0)
        On Error GoTo 0
    End If
End Function

' Testo di una cella per i campi Prima/Dopo del registro
Private Function TestoCella(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then
        If CDbl(v) = Int(CDbl(v)) Then TestoCella = Format$(v, "dd/mm/yyyy") Else TestoCella = Format$(v, "dd/mm/yyyy hh:nn")
    Else
        TestoCella = Trim$(CStr(v))
    End If
End Function

Private Function Testo(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    Testo = Trim$(CStr(v))
End Function

' Maiuscolo, senza spazi all'inizio, alla fine e doppi (come TestoPulito in Excel)
Private Function Pulito(ByVal v As Variant) As String
    Dim s As String
    s = UCase$(Testo(v))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Pulito = s
End Function

Private Function NullSe(ByVal s As String) As Variant
    If Len(Trim$(s)) = 0 Then NullSe = Null Else NullSe = Trim$(s)
End Function

Private Function SoloCifre(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then SoloCifre = SoloCifre & ch
    Next i
End Function

' "3331234567 / 0577123456" -> Array("3331234567", "0577123456")
Private Function DividiTelefono(ByVal s As String) As String()
    Dim parti() As String, ris(0 To 1) As String, i As Long
    s = Replace(Replace(s, ";", "/"), "|", "/")
    parti = Split(s, "/")
    For i = 0 To UBound(parti)
        If Len(Trim$(parti(i))) > 0 Then
            If Len(ris(0)) = 0 Then
                ris(0) = Trim$(parti(i))
            Else
                ris(1) = ris(1) & IIf(Len(ris(1)) > 0, " / ", "") & Trim$(parti(i))
            End If
        End If
    Next i
    DividiTelefono = ris
End Function

' Toglie ";" e spazi, tiene solo gli indirizzi validi, in minuscolo, separati da "; "
Private Function EmailPulite(ByVal s As String) As String
    Dim p As Variant, e As String, ris As String, chiocciola As Long
    s = Replace(Replace(Replace(s, ",", ";"), " ", ";"), vbLf, ";")
    For Each p In Split(s, ";")
        e = LCase$(Trim$(p))
        chiocciola = InStr(e, "@")
        If chiocciola > 1 Then
            If InStr(chiocciola + 2, e, ".") > 0 And Right$(e, 1) <> "." Then ris = ris & IIf(Len(ris) > 0, "; ", "") & e
        End If
    Next p
    EmailPulite = ris
End Function

' "Email seduta (5 destinatari)" -> 5
Private Function NumeroTraParentesi(ByVal s As String) As Variant
    Dim a As Long, b As Long
    NumeroTraParentesi = Null
    a = InStr(s, "(")
    If a = 0 Then Exit Function
    b = InStr(a, s, " ")
    If b = 0 Then b = InStr(a, s, ")")
    If b > a + 1 Then
        If IsNumeric(Mid$(s, a + 1, b - a - 1)) Then NumeroTraParentesi = CInt(Mid$(s, a + 1, b - a - 1))
    End If
End Function

' Riga di intestazione di una seduta nel Calendario: "Elenco postazioni", numeri delle postazioni, ecc.
Private Function RigaIntestazione(nomi As Variant) As Boolean
    Dim j As Long, numeri As Boolean, altro As Boolean
    For j = 1 To 4
        If Len(nomi(j)) > 0 Then
            If nomi(j) Like "*POSTAZION*" Or nomi(j) Like "*TURN*" Or nomi(j) Like "*PRIVATIST*" Then RigaIntestazione = True: Exit Function
            If IsNumeric(nomi(j)) Then numeri = True Else altro = True
        End If
    Next j
    RigaIntestazione = (numeri And Not altro)
End Function

' Il testo scritto nel Calendario e' lo stesso candidato scritto in modo diverso?
' (spazi, apostrofi o punti diversi, cognome troncato o con il nome, prime 4 lettere uguali)
Private Function NomeSimile(ByVal nelCalendario As String, ByVal cognome As String, ByVal nome As String) As Boolean
    Dim a As String, c As String, n As String
    a = Compatto(nelCalendario): c = Compatto(cognome): n = Compatto(nome)
    If Len(a) < 3 Or Len(c) < 3 Then Exit Function
    If InStr(a, c) > 0 Or InStr(c, a) > 0 Then NomeSimile = True: Exit Function
    If Len(a) >= 4 And Len(c) >= 4 Then
        If Left$(a, 4) = Left$(c, 4) Then NomeSimile = True: Exit Function
    End If
    If Len(n) >= 3 Then
        If InStr(a, n) > 0 And Left$(a, 2) = Left$(c, 2) Then NomeSimile = True
    End If
End Function

Private Function Compatto(ByVal s As String) As String
    Compatto = UCase$(Replace(Replace(Replace(Replace(s, " ", ""), "'", ""), ".", ""), "`", ""))
End Function

Private Function RigaNonVuota(v As Variant, ByVal i As Long) As Boolean
    Dim j As Long
    For j = 1 To 11
        If Len(Testo(v(i, j))) > 0 Then RigaNonVuota = True: Exit Function
    Next j
End Function
