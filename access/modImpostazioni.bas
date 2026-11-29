Attribute VB_Name = "modImpostazioni"
Option Compare Database
Option Explicit

' ============================================================================
' IMPOSTAZIONI (versione Access)
' Legge i parametri dalla tabella IMPOSTAZIONI (Parametro, Valore).
' Stessi nomi delle funzioni del file Excel, cosi' il resto del codice si riusa.
' I valori restano in memoria per 30 secondi: le query che chiamano queste
' funzioni riga per riga non rileggono la tabella ogni volta.
' Da importare nel file QUIZ_APP.accdb.
' ============================================================================

Public Const IMP_MARCA_PREFISSO As String = "Prefisso marca operativa in uso"
Public Const IMP_MARCA_ACCETTATI As String = "Prefissi marca operativa accettati"
Public Const IMP_MARCA_CIFRE As String = "Cifre dopo il prefisso"
Public Const IMP_MESI_CONSERVAZIONE As String = "Mesi di conservazione dei dati"
Public Const IMP_INTERVALLO_MESI As String = "Intervallo minimo tra due prove: mesi"
Public Const IMP_INTERVALLO_GIORNI As String = "Intervallo minimo tra due prove: giorni in piu'"
Public Const IMP_PROVE_MAX As String = "Prove di teoria per pratica"
Public Const IMP_VALIDITA_MESI As String = "Mesi di validita' della pratica"
Public Const IMP_POSTI_TURNO As String = "Posti privatisti per turno (nuove sedute)"
Public Const IMP_EMAIL_OGGETTO As String = "Email seduta: oggetto"
Public Const IMP_EMAIL_TESTO As String = "Email seduta: testo"
Public Const IMP_GIORNI_CHIUSURA As String = "Altri giorni di chiusura (niente sedute)"
Public Const IMP_PROMEMORIA_EMAIL As String = "Promemoria email: giorni prima della seduta"
Public Const IMP_AVVISO_SCADENZA As String = "Pratiche in scadenza: giorni di anticipo"
Public Const IMP_PROPONI_PULIZIA As String = "Proponi la pulizia mensile all'apertura"
Public Const IMP_BACKUP_CARTELLA As String = "Cartella dei backup"
Public Const IMP_BACKUP_COPIE As String = "Copie di backup da conservare"

Private mCache As Object
Private mLettoAlle As Double

' Valore di un parametro (testo), oppure il predefinito se manca o e' vuoto
Public Function Impostazione(ByVal nome As String, ByVal predefinito As String) As String
    Dim rs As DAO.Recordset, v As String
    If mCache Is Nothing Or Abs(Timer - mLettoAlle) > 30 Then
        Set mCache = CreateObject("Scripting.Dictionary")
        mCache.CompareMode = 1                        ' vbTextCompare
        Set rs = CurrentDb.OpenRecordset("SELECT Parametro, Valore FROM IMPOSTAZIONI", dbOpenSnapshot)
        Do While Not rs.EOF
            mCache(CStr(rs!Parametro)) = Nz(rs!Valore, "")
            rs.MoveNext
        Loop
        rs.Close
        mLettoAlle = Timer
    End If
    Impostazione = predefinito
    If mCache.Exists(nome) Then
        v = Trim$(mCache(nome))
        If Len(v) > 0 Then Impostazione = v
    End If
End Function

' Da chiamare dopo aver modificato la tabella IMPOSTAZIONI: rilegge subito i valori
Public Sub RileggiImpostazioni()
    Set mCache = Nothing
End Sub

' Scrive un parametro (lo crea se non c'e')
Public Sub ScriviImpostazione(ByVal nome As String, ByVal valore As String)
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM IMPOSTAZIONI WHERE Parametro = '" & Replace(nome, "'", "''") & "'", dbOpenDynaset)
    If rs.EOF Then
        rs.AddNew
        rs!Parametro = nome
    Else
        rs.Edit
    End If
    If Len(Trim$(valore)) > 0 Then rs!Valore = valore Else rs!Valore = Null
    rs.Update
    rs.Close
    RileggiImpostazioni
End Sub

' Utente di Windows (al posto di Application.UserName di Excel)
Public Function NomeOperatore() As String
    NomeOperatore = Environ$("USERNAME")
    If Len(NomeOperatore) = 0 Then NomeOperatore = "operatore"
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

' Maiuscolo, senza spazi; se sono state scritte solo le cifre aggiunge il prefisso in uso
Public Function MarcaNormalizzata(ByVal marca As String) As String
    marca = UCase$(Replace(Trim$(marca), " ", ""))
    If Len(marca) = MarcaCifre() And marca Like String$(MarcaCifre(), "#") Then marca = MarcaPrefisso() & marca
    MarcaNormalizzata = marca
End Function

Public Function MarcaValida(ByVal marca As String) As Boolean
    Dim p As Variant
    For Each p In MarcaPrefissiAccettati()
        If Len(p) > 0 Then
            If Left$(marca, Len(p)) = p And Len(marca) = Len(p) + MarcaCifre() Then
                If Mid$(marca, Len(p) + 1) Like String$(MarcaCifre(), "#") Then MarcaValida = True: Exit Function
            End If
        End If
    Next p
End Function

Public Function MarcaFormatoTesto() As String
    Dim p As Variant, s As String
    For Each p In MarcaPrefissiAccettati()
        If Len(p) > 0 Then s = s & IIf(Len(s) > 0, " o ", "") & p
    Next p
    MarcaFormatoTesto = s & " + " & MarcaCifre() & " cifre"
End Function

' ----------------------------------------------------------- regole e parametri
Public Function MesiConservazione() As Long
    MesiConservazione = Val(Impostazione(IMP_MESI_CONSERVAZIONE, "18"))
    If MesiConservazione < 1 Then MesiConservazione = 18
End Function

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

Public Function PostiPredefiniti() As Long
    PostiPredefiniti = Val(Impostazione(IMP_POSTI_TURNO, "3"))
    If PostiPredefiniti < 1 Or PostiPredefiniti > 4 Then PostiPredefiniti = 3
End Function

Public Function GiorniAvvisoScadenza() As Long
    GiorniAvvisoScadenza = Val(Impostazione(IMP_AVVISO_SCADENZA, "45"))
    If GiorniAvvisoScadenza < 1 Then GiorniAvvisoScadenza = 45
End Function

Public Function ProponiPuliziaAttiva() As Boolean
    ProponiPuliziaAttiva = (UCase$(Left$(Impostazione(IMP_PROPONI_PULIZIA, "SI"), 1)) <> "N")
End Function

Public Function GiorniPromemoriaEmail() As Long
    GiorniPromemoriaEmail = Val(Impostazione(IMP_PROMEMORIA_EMAIL, "3"))
    If GiorniPromemoriaEmail < 0 Then GiorniPromemoriaEmail = 3
End Function

' Scadenza della pratica (Null se la data di registrazione non c'e'): usata anche nelle query
Public Function ScadenzaPratica(ByVal dataRegistrazione As Variant) As Variant
    ScadenzaPratica = Null
    If IsNull(dataRegistrazione) Or IsEmpty(dataRegistrazione) Then Exit Function
    ScadenzaPratica = DateAdd("m", MesiValiditaPratica(), CDate(dataRegistrazione))
End Function

' ----------------------------------------------------------- email della seduta
Public Function EmailOggetto(ByVal d As Date) As String
    EmailOggetto = Replace(Impostazione(IMP_EMAIL_OGGETTO, "Convocazione esame di teoria - [DATA]"), "[DATA]", Format$(d, "dddd dd/mm/yyyy"))
End Function

Public Function EmailTesto(ByVal d As Date) As String
    Dim t As String
    t = Impostazione(IMP_EMAIL_TESTO, "Gentile candidata/o," & vbCrLf & vbCrLf & _
        "ricordiamo che [DATA] e' in programma il suo esame di teoria per la patente di guida.")
    t = Replace(Replace(t, vbCrLf, vbLf), vbLf, vbCrLf)
    EmailTesto = Replace(t, "[DATA]", Format$(d, "dddd dd/mm/yyyy"))
End Function
