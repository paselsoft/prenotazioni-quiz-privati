Attribute VB_Name = "modProvaAggiornamento"
Option Explicit

' ============================================================================
' PROVA PER L'AGGIORNAMENTO AUTOMATICO (solo controlli: non modifica nulla)
'   Alt+F8 > ProvaAggiornamento
' Controlla, sul PC dove viene lanciata:
'   1. se Excel consente alle macro di sostituire altre macro
'      (accesso al modello a oggetti dei progetti VBA)
'   2. se GitHub e' raggiungibile e la versione pubblicata e' leggibile
'   3. se la cartella temporanea e' scrivibile (serve per importare i moduli)
'   4. (facoltativo) se una cartella di rete e' leggibile e scrivibile
' Alla fine mostra un riepilogo da fotografare.
' ============================================================================

Private Const URL_PROVA As String = "https://raw.githubusercontent.com/paselsoft/prenotazioni-quiz-privati/claude/relaxed-carson-g4vkt7/Versione.bas"

Public Sub ProvaAggiornamento()
    Dim esito As String, ok1 As Boolean, ok2 As Boolean, ok3 As Boolean, dettaglio As String
    Dim cartella As String, esitoRete As String

    ' 1. accesso al progetto VBA
    ok1 = AccessoProgettoVBA(dettaglio)
    esito = IIf(ok1, "OK", "NO") & "  -  1. Accesso al progetto VBA: " & dettaglio & vbLf

    ' 2. GitHub
    ok2 = ProvaGitHub(dettaglio)
    esito = esito & IIf(ok2, "OK", "NO") & "  -  2. GitHub: " & dettaglio & vbLf

    ' 3. cartella temporanea
    ok3 = ProvaScrittura(Environ$("TEMP"), dettaglio)
    esito = esito & IIf(ok3, "OK", "NO") & "  -  3. Cartella temporanea: " & dettaglio & vbLf

    ' 4. cartella di rete (facoltativa)
    cartella = InputBox("Facoltativo: percorso di una cartella di rete condivisa dell'ufficio" & vbLf & _
                        "(es. \\server\condivisa\Quiz oppure S:\Quiz)." & vbLf & vbLf & _
                        "Lascia vuoto e premi OK per saltare questo controllo.", "Prova aggiornamento")
    cartella = Trim$(cartella)
    If Len(cartella) > 0 Then
        If ProvaScrittura(cartella, dettaglio) Then esitoRete = "OK" Else esitoRete = "NO"
        esito = esito & esitoRete & "  -  4. Cartella di rete: " & dettaglio & vbLf
    Else
        esito = esito & "--  -  4. Cartella di rete: non provata" & vbLf
    End If

    esito = esito & vbLf
    If ok1 And ok2 And ok3 Then
        esito = esito & "L'aggiornamento automatico da GitHub si puo' fare su questo PC."
    ElseIf ok1 And ok3 And esitoRete = "OK" Then
        esito = esito & "GitHub non va, ma l'aggiornamento dalla cartella di rete si puo' fare."
    ElseIf Not ok1 Then
        esito = esito & "Senza l'accesso al progetto VBA l'aggiornamento automatico non e' possibile." & vbLf & _
                "Si attiva in: File > Opzioni > Centro protezione > Impostazioni Centro protezione >" & vbLf & _
                "Impostazioni macro > ""Considera attendibile l'accesso al modello a oggetti dei progetti VBA""" & vbLf & _
                "(se e' grigia, l'ha bloccata l'amministratore di rete)."
    Else
        esito = esito & "Qualcosa non va: manda una foto di questo messaggio."
    End If

    MsgBox esito, IIf(ok1 And (ok2 Or esitoRete = "OK") And ok3, vbInformation, vbExclamation), _
           "Prova aggiornamento - PC " & Environ$("COMPUTERNAME")
End Sub

' Le macro possono leggere (e quindi sostituire) i moduli del file?
Private Function AccessoProgettoVBA(ByRef dettaglio As String) As Boolean
    Dim n As Long
    On Error Resume Next
    n = ThisWorkbook.VBProject.VBComponents.Count
    If Err.Number <> 0 Then
        dettaglio = "non consentito (" & Err.Description & ")"
    Else
        dettaglio = "consentito (" & n & " componenti nel file)"
        AccessoProgettoVBA = True
    End If
End Function

' Scarica Versione.bas da GitHub e legge la versione pubblicata
Private Function ProvaGitHub(ByRef dettaglio As String) As Boolean
    Dim testo As String, errore As String, p As Long, versione As String
    testo = Scarica(URL_PROVA & "?t=" & CLng(Timer), errore)
    If Len(errore) > 0 Then
        dettaglio = "non raggiungibile (" & errore & ")"
        Exit Function
    End If
    p = InStr(testo, "VERSIONE_MACRO As String = """)
    If p = 0 Then
        dettaglio = "raggiunto, ma il file scaricato non e' quello atteso"
        Exit Function
    End If
    versione = Mid$(testo, p + Len("VERSIONE_MACRO As String = """), 10)
    dettaglio = "raggiungibile; versione pubblicata " & versione & ", versione in questo file " & VERSIONE_MACRO
    ProvaGitHub = True
End Function

' GET di un indirizzo: prova prima con le impostazioni di rete di Windows (proxy dell'ufficio), poi con WinHTTP
Private Function Scarica(ByVal url As String, ByRef errore As String) As String
    Dim http As Object, tentativo As Long
    For tentativo = 1 To 2
        errore = ""
        On Error Resume Next
        If tentativo = 1 Then
            Set http = CreateObject("MSXML2.XMLHTTP.6.0")
        Else
            Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        End If
        http.Open "GET", url, False
        http.send
        If Err.Number <> 0 Then
            errore = Err.Description
        ElseIf http.Status <> 200 Then
            errore = "risposta " & http.Status
        Else
            Scarica = http.responseText
            Exit Function
        End If
        On Error GoTo 0
        Set http = Nothing
    Next tentativo
End Function

' La cartella esiste e ci si puo' scrivere? (crea e cancella un file di prova)
Private Function ProvaScrittura(ByVal cartella As String, ByRef dettaglio As String) As Boolean
    Dim f As String, n As Integer
    If Right$(cartella, 1) <> "\" Then cartella = cartella & "\"
    On Error Resume Next
    If Len(Dir$(cartella, vbDirectory)) = 0 Then
        dettaglio = cartella & " non trovata o non accessibile"
        Exit Function
    End If
    f = cartella & "prova_aggiornamento_" & Format$(Now, "hhnnss") & ".txt"
    n = FreeFile
    Open f For Output As #n
    Print #n, "prova"
    Close #n
    If Err.Number <> 0 Or Len(Dir$(f)) = 0 Then
        dettaglio = cartella & " leggibile ma non scrivibile"
        Exit Function
    End If
    Kill f
    dettaglio = cartella & " leggibile e scrivibile"
    ProvaScrittura = True
End Function
