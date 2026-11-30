Attribute VB_Name = "modCreaDatabase"
Option Compare Database
Option Explicit

' ============================================================================
' CREAZIONE DEL DATABASE DEI DATI (back-end QUIZ_DATI.accdb)
'   CreaDatabase       -> crea tabelle, indici, regole, relazioni e impostazioni
'   EliminaTabelleQuiz -> (solo nella fase di prova) elimina tutte le tabelle
'                         per ripetere creazione e import da capo
'
' Da importare nel file QUIZ_DATI.accdb (Alt+F11 > File > Importa file...)
' e lanciare con F5 o dalla finestra Immediata (Ctrl+G): CreaDatabase
' Usa solo DAO (riferimento presente di serie in Access).
'
' Regole garantite dal database:
'   - una seduta per data, un turno per ora nella stessa seduta
'   - una postazione occupata da una sola prenotazione per turno
'   - posti per seduta e postazione da 1 a 4
'   - campi obbligatori (cognome, nome, seduta, turno, pratica...)
'   - nessuna prenotazione senza pratica o senza turno (integrita' referenziale)
' Le regole sulle prove (intervallo, scadenza, 2 prove) restano nel codice VBA.
' ============================================================================

Public Const VERSIONE_DB As String = "1"

Private passo As String

Public Sub CreaDatabase()
    Dim db As DAO.Database, n As Variant, presenti As String
    Set db = CurrentDb
    For Each n In TabelleQuiz()
        If EsisteTabella(db, CStr(n)) Then presenti = presenti & "- " & n & vbLf
    Next n
    If Len(presenti) > 0 Then
        MsgBox "Nel database ci sono gia' queste tabelle:" & vbLf & vbLf & presenti & vbLf & _
               "Non creo niente. Per ricominciare da capo (solo nella fase di prova): EliminaTabelleQuiz.", _
               vbExclamation, "Crea database"
        Exit Sub
    End If
    If MsgBox("Creo le tabelle della prenotazione quiz in questo file:" & vbLf & vbLf & CurrentProject.FullName & vbLf & vbLf & _
              "Confermi?", vbQuestion + vbYesNo, "Crea database") = vbNo Then Exit Sub

    On Error GoTo Errore
    CreaTabelle db
    passo = "relazioni tra le tabelle"
    CreaRelazioni db
    passo = "impostazioni"
    InserisciImpostazioni db
    passo = "formati di visualizzazione"
    ImpostaFormati db
    Application.RefreshDatabaseWindow
    MsgBox "Database creato: " & (UBound(TabelleQuiz()) + 1) & " tabelle, relazioni e impostazioni predefinite." & vbLf & vbLf & _
           "Passo successivo: ImportaDaExcel (modulo modImportaExcel).", vbInformation, "Crea database"
    Exit Sub
Errore:
    MsgBox "Errore durante la creazione (" & passo & "):" & vbLf & Err.Description & vbLf & vbLf & _
           "Lancia EliminaTabelleQuiz e poi di nuovo CreaDatabase.", vbCritical, "Crea database"
End Sub

' Elimina relazioni e tabelle della prenotazione quiz. Serve solo nella fase di prova,
' per ripetere creazione e import. Chiede di scrivere ELIMINA per conferma.
Public Sub EliminaTabelleQuiz()
    Dim db As DAO.Database, i As Long, n As Variant, elenco As Variant, k As Long, eliminate As Long
    Set db = CurrentDb
    If InputBox("Elimino TUTTE le tabelle della prenotazione quiz e i dati che contengono:" & vbLf & vbLf & _
                CurrentProject.FullName & vbLf & vbLf & _
                "L'operazione non si puo' annullare. Per confermare scrivi ELIMINA:", "Elimina tabelle") <> "ELIMINA" Then
        MsgBox "Nessuna tabella eliminata.", vbInformation, "Elimina tabelle"
        Exit Sub
    End If
    ChiudiOggettiAperti
    elenco = TabelleQuiz()
    On Error GoTo Errore
    For i = db.Relations.Count - 1 To 0 Step -1
        For Each n In elenco
            If StrComp(db.Relations(i).Table, CStr(n), vbTextCompare) = 0 Or _
               StrComp(db.Relations(i).ForeignTable, CStr(n), vbTextCompare) = 0 Then
                db.Relations.Delete db.Relations(i).Name
                Exit For
            End If
        Next n
    Next i
    For k = UBound(elenco) To 0 Step -1
        If EsisteTabella(db, CStr(elenco(k))) Then db.TableDefs.Delete CStr(elenco(k)): eliminate = eliminate + 1
    Next k
    Application.RefreshDatabaseWindow
    MsgBox "Eliminate " & eliminate & " tabelle. Per ricrearle: CreaDatabase." & vbLf & _
           "Consiglio: File > Informazioni > Compatta e ripristina database.", vbInformation, "Elimina tabelle"
    Exit Sub
Errore:
    MsgBox "Non riesco a eliminare tutte le tabelle (eliminate finora: " & eliminate & ")." & vbLf & Err.Description & vbLf & vbLf & _
           "Chiudi la finestra Relazioni e ogni tabella, query o maschera aperta, poi rilancia EliminaTabelleQuiz." & vbLf & _
           "Se non basta, chiudi e riapri Access.", vbExclamation, "Elimina tabelle"
End Sub

' Chiude tabelle e query aperte (bloccano l'eliminazione delle tabelle)
Private Sub ChiudiOggettiAperti()
    Dim o As AccessObject
    On Error Resume Next
    For Each o In CurrentData.AllQueries
        If o.IsLoaded Then DoCmd.Close acQuery, o.Name, acSaveYes
    Next o
    For Each o In CurrentData.AllTables
        If o.IsLoaded Then DoCmd.Close acTable, o.Name, acSaveNo
    Next o
    For Each o In CurrentProject.AllForms
        If o.IsLoaded Then DoCmd.Close acForm, o.Name, acSaveNo
    Next o
End Sub

Public Function TabelleQuiz() As Variant
    TabelleQuiz = Array("CANDIDATI", "PRATICHE", "SEDUTE", "TURNI", "PRENOTAZIONI", "INVII_EMAIL", _
                        "REGISTRO", "REGISTRO_PULIZIE", "IMPOSTAZIONI", "IMPORT_ANOMALIE")
End Function

' ============================== Tabelle ==============================

Private Sub CreaTabelle(db As DAO.Database)
    Dim td As DAO.TableDef

    passo = "tabella CANDIDATI"
    Set td = db.CreateTableDef("CANDIDATI")
    CampoID td, "IDCandidato"
    CampoTesto td, "Cognome", 60, True
    CampoTesto td, "Nome", 60, True
    CampoTesto td, "Telefono", 40
    CampoTesto td, "Telefono2", 40
    CampoTesto td, "Email", 150
    CampoData td, "CreatoIl", False, "Now()"
    Indice td, "PrimaryKey", "IDCandidato", True, True
    Indice td, "ixCognomeNome", "Cognome;Nome"
    db.TableDefs.Append td

    passo = "tabella PRATICHE"
    Set td = db.CreateTableDef("PRATICHE")
    CampoID td, "IDPratica"
    CampoNumero td, "IDCandidato", dbLong, True
    CampoData td, "DataRegistrazione", False, "", "Is Null Or <=Date()", _
              "La data di registrazione della pratica non puo' essere nel futuro."
    CampoData td, "CreataIl", False, "Now()"
    Indice td, "PrimaryKey", "IDPratica", True, True
    Indice td, "ixCandidato", "IDCandidato"
    db.TableDefs.Append td

    passo = "tabella SEDUTE"
    Set td = db.CreateTableDef("SEDUTE")
    CampoID td, "IDSeduta"
    CampoData td, "DataSeduta", True
    CampoNumero td, "Posti", dbInteger, True, "3", "Between 1 And 4", "I posti per turno vanno da 1 a 4."
    CampoData td, "CreataIl", False, "Now()"
    Indice td, "PrimaryKey", "IDSeduta", True, True
    Indice td, "ixDataSeduta", "DataSeduta", True
    db.TableDefs.Append td

    passo = "tabella TURNI"
    Set td = db.CreateTableDef("TURNI")
    CampoID td, "IDTurno"
    CampoNumero td, "IDSeduta", dbLong, True
    CampoData td, "Ora", True
    Indice td, "PrimaryKey", "IDTurno", True, True
    Indice td, "ixSedutaOra", "IDSeduta;Ora", True
    db.TableDefs.Append td

    passo = "tabella PRENOTAZIONI"
    Set td = db.CreateTableDef("PRENOTAZIONI")
    CampoID td, "IDPrenotazione"
    CampoNumero td, "IDPratica", dbLong, True
    CampoNumero td, "IDTurno", dbLong, True
    CampoNumero td, "Postazione", dbInteger, True, "", "Between 1 And 4", "La postazione va da 1 a 4."
    CampoTesto td, "MarcaOperativa", 20
    CampoData td, "DataPrenotazione", False, "Date()"
    CampoTesto td, "Operatore", 60
    CampoData td, "InseritoIl", False, "Now()"
    Indice td, "PrimaryKey", "IDPrenotazione", True, True
    Indice td, "ixPosto", "IDTurno;Postazione", True          ' una postazione = una prenotazione
    Indice td, "ixPratica", "IDPratica"
    Indice td, "ixMarca", "MarcaOperativa"
    db.TableDefs.Append td

    passo = "tabella INVII_EMAIL"
    Set td = db.CreateTableDef("INVII_EMAIL")
    CampoID td, "IDInvio"
    CampoNumero td, "IDSeduta", dbLong, True
    CampoData td, "InviataIl", True, "Now()"
    CampoTesto td, "Operatore", 60
    CampoNumero td, "Destinatari", dbInteger, False
    Indice td, "PrimaryKey", "IDInvio", True, True
    Indice td, "ixSeduta", "IDSeduta"
    db.TableDefs.Append td

    passo = "tabella REGISTRO"
    Set td = db.CreateTableDef("REGISTRO")
    CampoID td, "IDRegistro"
    CampoData td, "DataOra", True, "Now()"
    CampoTesto td, "Operatore", 60
    CampoTesto td, "Operazione", 100, True
    CampoTesto td, "MarcaOperativa", 20
    CampoTesto td, "Prima", 30
    CampoTesto td, "Dopo", 30
    Indice td, "PrimaryKey", "IDRegistro", True, True
    Indice td, "ixDataOra", "DataOra"
    db.TableDefs.Append td

    passo = "tabella REGISTRO_PULIZIE"
    Set td = db.CreateTableDef("REGISTRO_PULIZIE")
    CampoID td, "IDPulizia"
    CampoData td, "DataOra", True, "Now()"
    CampoTesto td, "Operatore", 60
    CampoData td, "Soglia", False
    CampoNumero td, "PrenotazioniEliminate", dbLong, False
    CampoNumero td, "CandidatiEliminati", dbLong, False
    CampoNumero td, "CognomiCancellati", dbLong, False
    CampoNumero td, "RigheDaVerificare", dbLong, False
    Indice td, "PrimaryKey", "IDPulizia", True, True
    db.TableDefs.Append td

    passo = "tabella IMPOSTAZIONI"
    Set td = db.CreateTableDef("IMPOSTAZIONI")
    CampoTesto td, "Parametro", 100, True
    CampoMemo td, "Valore"
    CampoMemo td, "Descrizione"
    Indice td, "PrimaryKey", "Parametro", True, True
    db.TableDefs.Append td

    passo = "tabella IMPORT_ANOMALIE"
    Set td = db.CreateTableDef("IMPORT_ANOMALIE")
    CampoID td, "IDAnomalia"
    CampoTesto td, "Tipo", 100, True
    CampoTesto td, "Riferimento", 120
    CampoMemo td, "Dettaglio"
    Indice td, "PrimaryKey", "IDAnomalia", True, True
    db.TableDefs.Append td
End Sub

Private Sub CreaRelazioni(db As DAO.Database)
    ' cancellando un candidato si cancellano pratiche e prenotazioni (serve alla pulizia a 18 mesi)
    Relazione db, "relCandidatiPratiche", "CANDIDATI", "PRATICHE", "IDCandidato", True
    Relazione db, "relPratichePrenotazioni", "PRATICHE", "PRENOTAZIONI", "IDPratica", True
    ' un turno con prenotazioni non si puo' cancellare (e quindi nemmeno la sua seduta)
    Relazione db, "relTurniPrenotazioni", "TURNI", "PRENOTAZIONI", "IDTurno", False
    Relazione db, "relSeduteTurni", "SEDUTE", "TURNI", "IDSeduta", True
    Relazione db, "relSeduteInvii", "SEDUTE", "INVII_EMAIL", "IDSeduta", True
End Sub

' ============================== Impostazioni ==============================

Private Sub InserisciImpostazioni(db As DAO.Database)
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset("IMPOSTAZIONI", dbOpenDynaset)
    NuovaImpostazione rs, "Prefisso marca operativa in uso", "01SI", _
        "Prefisso proposto nella prenotazione: basta scrivere le cifre."
    NuovaImpostazione rs, "Prefissi marca operativa accettati", "01SI;02SI", _
        "Prefissi considerati validi, separati da ; (per le marche delle serie precedenti)."
    NuovaImpostazione rs, "Cifre dopo il prefisso", "6", "Numero di cifre che seguono il prefisso."
    NuovaImpostazione rs, "Mesi di conservazione dei dati", "18", _
        "Usato dalla pulizia mensile: si eliminano le prenotazioni con esame piu' vecchio."
    NuovaImpostazione rs, "Intervallo minimo tra due prove: mesi", "1", _
        "Tra due prove della stessa persona devono passare almeno questi mesi..."
    NuovaImpostazione rs, "Intervallo minimo tra due prove: giorni in piu'", "1", _
        "...piu' questi giorni (1 mese e 1 giorno: dopo una prova del 10/01 la successiva non prima dell'11/02)."
    NuovaImpostazione rs, "Prove di teoria per pratica", "2", _
        "Numero massimo di prove di teoria per la stessa pratica: raggiunto il massimo, la prenotazione si blocca."
    NuovaImpostazione rs, "Mesi di validita' della pratica", "6", _
        "Validita' della pratica dalla data di registrazione: le prove devono cadere entro la scadenza."
    NuovaImpostazione rs, "Posti privatisti per turno (nuove sedute)", "3", _
        "Valore proposto quando si apre una nuova seduta (3 o 4)."
    NuovaImpostazione rs, "Email seduta: oggetto", "Convocazione esame di teoria - [DATA]", _
        "Oggetto dell'email ai candidati di una seduta. [DATA] diventa la data della seduta."
    NuovaImpostazione rs, "Email seduta: testo", _
        "Gentile candidata/o," & vbCrLf & vbCrLf & _
        "ricordiamo che [DATA] e' in programma il suo esame di teoria per la patente di guida, nella fascia oraria indicata al momento della prenotazione." & vbCrLf & vbCrLf & _
        "[ISTRUZIONI: documenti da portare, sede, orario di arrivo]" & vbCrLf & vbCrLf & _
        "Cordiali saluti" & vbCrLf & vbCrLf & "[UFFICIO]", _
        "Testo dell'email. [DATA] diventa la data della seduta. Completa le parti tra parentesi quadre."
    NuovaImpostazione rs, "Altri giorni di chiusura (niente sedute)", "", _
        "Giorni senza sedute oltre alle festivita' nazionali. Separati da ; . gg/mm = ogni anno, gg/mm/aaaa = solo quella data."
    NuovaImpostazione rs, "Promemoria email: giorni prima della seduta", "3", _
        "Quanti giorni prima della seduta la Home segnala in rosso l'email ai candidati non ancora inviata."
    NuovaImpostazione rs, "Pratiche in scadenza: giorni di anticipo", "45", _
        "Elenco dei candidati con la pratica che scade entro questi giorni, prove disponibili e nessuna prova prenotata."
    NuovaImpostazione rs, "Proponi la pulizia mensile all'apertura", "SI", _
        "SI = all'apertura, se la pulizia mensile e' da fare, il programma la propone. NO = solo l'avviso sulla Home."
    NuovaImpostazione rs, "Cartella dei backup", "", _
        "Cartella delle copie del database dei dati. Vuota = sottocartella Backup accanto al file dei dati."
    NuovaImpostazione rs, "Copie di backup da conservare", "15", "Numero di copie giornaliere da tenere."
    NuovaImpostazione rs, "Versione database", VERSIONE_DB, "Versione della struttura delle tabelle (non modificare)."
    rs.Close
End Sub

Private Sub NuovaImpostazione(rs As DAO.Recordset, ByVal parametro As String, ByVal valore As String, ByVal descrizione As String)
    rs.AddNew
    rs!parametro = parametro
    If Len(valore) > 0 Then rs!valore = valore
    rs!descrizione = descrizione
    rs.Update
End Sub

' ============================== Formati e descrizioni ==============================

Private Sub ImpostaFormati(db As DAO.Database)
    Proprieta db, "SEDUTE", "DataSeduta", "Format", "dd/mm/yyyy"
    Proprieta db, "TURNI", "Ora", "Format", "hh:nn"
    Proprieta db, "PRATICHE", "DataRegistrazione", "Format", "dd/mm/yyyy"
    Proprieta db, "PRENOTAZIONI", "DataPrenotazione", "Format", "dd/mm/yyyy"
    Proprieta db, "PRENOTAZIONI", "InseritoIl", "Format", "dd/mm/yyyy hh:nn"
    Proprieta db, "INVII_EMAIL", "InviataIl", "Format", "dd/mm/yyyy hh:nn"
    Proprieta db, "REGISTRO", "DataOra", "Format", "dd/mm/yyyy hh:nn"
    Proprieta db, "REGISTRO_PULIZIE", "DataOra", "Format", "dd/mm/yyyy hh:nn"
    Proprieta db, "REGISTRO_PULIZIE", "Soglia", "Format", "dd/mm/yyyy"
    Proprieta db, "CANDIDATI", "CreatoIl", "Format", "dd/mm/yyyy hh:nn"

    Proprieta db, "CANDIDATI", "Cognome", "Description", "In maiuscolo, senza spazi doppi"
    Proprieta db, "CANDIDATI", "Telefono", "Description", "Solo cifre, 9-11"
    Proprieta db, "CANDIDATI", "Telefono2", "Description", "Secondo numero (facoltativo)"
    Proprieta db, "PRATICHE", "DataRegistrazione", "Description", "Vuota solo per pratiche importate senza data; scadenza = registrazione + mesi di validita'"
    Proprieta db, "SEDUTE", "Posti", "Description", "Posti per i privatisti in ogni turno (3 o 4)"
    Proprieta db, "TURNI", "Ora", "Description", "Solo l'ora (08:30 ... 12:30)"
    Proprieta db, "PRENOTAZIONI", "Postazione", "Description", "Da 1 ai posti della seduta; univoca nel turno"
    Proprieta db, "PRENOTAZIONI", "MarcaOperativa", "Description", "Prefisso accettato + cifre (vedi IMPOSTAZIONI)"
    Proprieta db, "PRENOTAZIONI", "Operatore", "Description", "Utente di Windows che ha inserito la prenotazione"
    Proprieta db, "REGISTRO", "Operazione", "Description", "Annullata, Spostata, Modificata, ... (nessun nome di candidato)"
End Sub

' ============================== Utilita' ==============================

Private Sub CampoID(td As DAO.TableDef, ByVal nome As String)
    Dim f As DAO.Field
    Set f = td.CreateField(nome, dbLong)
    f.Attributes = dbAutoIncrField
    td.Fields.Append f
End Sub

Private Sub CampoTesto(td As DAO.TableDef, ByVal nome As String, ByVal dimensione As Long, Optional ByVal richiesto As Boolean = False)
    Dim f As DAO.Field
    Set f = td.CreateField(nome, dbText, dimensione)
    f.Required = richiesto
    f.AllowZeroLength = False                 ' testo vuoto = Null
    td.Fields.Append f
End Sub

Private Sub CampoMemo(td As DAO.TableDef, ByVal nome As String)
    Dim f As DAO.Field
    Set f = td.CreateField(nome, dbMemo)
    f.AllowZeroLength = False
    td.Fields.Append f
End Sub

Private Sub CampoNumero(td As DAO.TableDef, ByVal nome As String, ByVal tipo As Integer, ByVal richiesto As Boolean, _
                        Optional ByVal predefinito As String = "", Optional ByVal regola As String = "", _
                        Optional ByVal testoRegola As String = "")
    Dim f As DAO.Field
    Set f = td.CreateField(nome, tipo)
    f.Required = richiesto
    If Len(predefinito) > 0 Then f.DefaultValue = predefinito
    If Len(regola) > 0 Then f.ValidationRule = regola: f.ValidationText = testoRegola
    td.Fields.Append f
End Sub

Private Sub CampoData(td As DAO.TableDef, ByVal nome As String, ByVal richiesto As Boolean, _
                      Optional ByVal predefinito As String = "", Optional ByVal regola As String = "", _
                      Optional ByVal testoRegola As String = "")
    Dim f As DAO.Field
    Set f = td.CreateField(nome, dbDate)
    f.Required = richiesto
    If Len(predefinito) > 0 Then f.DefaultValue = predefinito
    If Len(regola) > 0 Then f.ValidationRule = regola: f.ValidationText = testoRegola
    td.Fields.Append f
End Sub

Private Sub Indice(td As DAO.TableDef, ByVal nome As String, ByVal campi As String, _
                   Optional ByVal univoco As Boolean = False, Optional ByVal primario As Boolean = False)
    Dim ix As DAO.Index, c As Variant
    Set ix = td.CreateIndex(nome)
    For Each c In Split(campi, ";")
        ix.Fields.Append ix.CreateField(CStr(c))
    Next c
    ix.Primary = primario
    ix.Unique = (univoco Or primario)
    td.Indexes.Append ix
End Sub

Private Sub Relazione(db As DAO.Database, ByVal nome As String, ByVal tabella As String, ByVal tabellaCollegata As String, _
                      ByVal campo As String, ByVal cascata As Boolean)
    Dim r As DAO.Relation, f As DAO.Field
    passo = "relazione " & tabella & " - " & tabellaCollegata
    Set r = db.CreateRelation(nome, tabella, tabellaCollegata, IIf(cascata, dbRelationDeleteCascade, 0))
    Set f = r.CreateField(campo)
    f.ForeignName = campo
    r.Fields.Append f
    db.Relations.Append r
End Sub

Private Sub Proprieta(db As DAO.Database, ByVal tabella As String, ByVal campo As String, ByVal nome As String, ByVal valore As String)
    Dim f As DAO.Field
    Set f = db.TableDefs(tabella).Fields(campo)
    On Error Resume Next
    f.Properties(nome).Value = valore
    If Err.Number <> 0 Then
        Err.Clear
        f.Properties.Append f.CreateProperty(nome, dbText, valore)
    End If
End Sub

Public Function EsisteTabella(db As DAO.Database, ByVal nome As String) As Boolean
    Dim td As DAO.TableDef
    For Each td In db.TableDefs
        If StrComp(td.Name, nome, vbTextCompare) = 0 Then EsisteTabella = True: Exit Function
    Next td
End Function
