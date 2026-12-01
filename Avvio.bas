Attribute VB_Name = "modAvvio"
Option Explicit

' ============================================================================
' CONTROLLI ALL'APERTURA DEL FILE
'   ControlliAvvio     -> lanciata da Workbook_Open (subito dopo l'apertura):
'                         avviso se il file e' in sola lettura perche' un collega
'                         lo ha aperto, poi proposta della pulizia mensile
'   SolaLettura        -> True (con un messaggio) se il file non si puo' salvare:
'                         la usano le macro che modificano i dati
'   ChiHaIlFile        -> nome del collega che ha il file aperto ("" se non si sa)
'   PuliziaDovuta      -> True se la pulizia mensile e' da fare
' Alla fine, se c'e' il modulo modAggiornamento, controlla gli aggiornamenti delle macro.
' Richiede modImpostazioni e modPuliziaStorico.
' ============================================================================

Private Const NOME_PROPOSTA As String = "mpUltimaPropostaPulizia"   ' nome nascosto: giorno dell'ultima proposta

Public Sub ControlliAvvio()
    On Error Resume Next
    TogliNotifica                               ' una fascia di notifica rimasta salvata nel file
    If ActiveSheet.Name = "Home" Then NascondiSelezione ActiveSheet   ' a file visibile: toglie il bordo della cella selezionata
    If ThisWorkbook.ReadOnly Then
        AvvisoSolaLettura
        Exit Sub                                ' in sola lettura non si propone la pulizia
    End If
    ProponiPulizia
    ' aggiornamenti delle macro: lanciati a parte, cosi' questo modulo non e' in uso mentre viene aggiornato
    If ModuloPresente("modAggiornamento") Then Application.OnTime Now + TimeSerial(0, 0, 2), "ControllaAggiornamenti"
End Sub

' True se nel file c'e' il modulo indicato (False anche se Excel non consente di leggere i moduli)
Private Function ModuloPresente(ByVal nome As String) As Boolean
    Dim c As Object
    On Error Resume Next
    Set c = ThisWorkbook.VBProject.VBComponents(nome)
    ModuloPresente = Not c Is Nothing
End Function

' ---------------------------------------------------------------- sola lettura
Public Sub AvvisoSolaLettura()
    Dim chi As String
    chi = ChiHaIlFile()
    MsgBox "Il file e' aperto in SOLA LETTURA" & IIf(Len(chi) > 0, ": lo sta usando " & chi & ".", ".") & vbLf & vbLf & _
           "Puoi consultare sedute e prenotazioni, ma non prenotare, spostare, annullare o aprire sedute: le modifiche non verrebbero salvate." & vbLf & vbLf & _
           "Chiudi il file e riaprilo quando " & IIf(Len(chi) > 0, chi, "il collega") & " lo ha chiuso.", vbExclamation, "File gia' aperto"
End Sub

' Da chiamare all'inizio di ogni operazione che modifica i dati: If SolaLettura("Titolo") Then Exit Sub
Public Function SolaLettura(Optional ByVal titolo As String = "Sola lettura") As Boolean
    Dim chi As String
    If Not ThisWorkbook.ReadOnly Then Exit Function
    chi = ChiHaIlFile()
    MsgBox "Il file e' aperto in sola lettura" & IIf(Len(chi) > 0, " (lo sta usando " & chi & ")", "") & ": questa operazione non si puo' salvare." & vbLf & vbLf & _
           "Chiudi il file e riaprilo quando " & IIf(Len(chi) > 0, chi, "il collega") & " lo ha chiuso.", vbExclamation, titolo
    SolaLettura = True
End Function

' Il nome di chi ha il file aperto e' scritto da Excel nel file nascosto "~$<nome del file>"
' accanto al file: il primo byte e' la lunghezza del nome, poi il nome.
Public Function ChiHaIlFile() As String
    Dim percorso As String, f As Integer, b() As Byte, n As Long, i As Long, s As String
    On Error GoTo Fine
    percorso = ThisWorkbook.Path & Application.PathSeparator & "~$" & ThisWorkbook.Name
    If Len(Dir$(percorso, vbHidden + vbSystem + vbNormal)) = 0 Then Exit Function
    f = FreeFile
    Open percorso For Binary Access Read Shared As #f
    If LOF(f) < 2 Then Close #f: Exit Function
    ReDim b(0 To LOF(f) - 1)
    Get #f, 1, b
    Close #f
    n = b(0)
    If n < 1 Or n > 53 Or n > UBound(b) Then Exit Function
    For i = 1 To n
        s = s & Chr$(b(i))
    Next i
    ChiHaIlFile = Trim$(s)
    Exit Function
Fine:
    On Error Resume Next
    If f > 0 Then Close #f
    ChiHaIlFile = ""
End Function

' ---------------------------------------------------------------- pulizia mensile
Public Function UltimaPulizia() As Date
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Registro pulizie")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    For r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        If VarType(ws.Cells(r, 1).Value) = vbDate Then UltimaPulizia = ws.Cells(r, 1).Value: Exit Function
    Next r
End Function

' Pulizia da fare: mai eseguita, oppure l'ultima e' di piu' di un mese fa (stessa regola dell'avviso sulla Home)
Public Function PuliziaDovuta() As Boolean
    Dim ultima As Date
    ultima = UltimaPulizia()
    PuliziaDovuta = (ultima = 0 Or Date - Int(ultima) > 31)
End Function

' All'apertura: se la pulizia e' da fare, la propone (al massimo una volta al giorno)
Public Sub ProponiPulizia()
    Dim ultima As Date, risposta As VbMsgBoxResult
    If Not ProponiPuliziaAttiva() Then Exit Sub
    If Not PuliziaDovuta() Then Exit Sub
    If GiornoUltimaProposta() = CLng(Date) Then Exit Sub
    SegnaProposta
    ultima = UltimaPulizia()
    risposta = MsgBox("E' il momento della pulizia mensile dei dati" & IIf(ultima > 0, " (l'ultima e' del " & Format$(ultima, "dd/mm/yyyy") & ")", "") & "." & vbLf & vbLf & _
                      "Elimina le prenotazioni con esame piu' vecchio di " & MesiConservazione() & " mesi. Prima mostra cosa eliminera' e chiede conferma." & vbLf & vbLf & _
                      "Si' = la faccio adesso" & vbLf & "No = me lo ricordi domani", vbQuestion + vbYesNo, "Pulizia mensile")
    If risposta = vbYes Then
        PulisciStorico
        On Error Resume Next
        AggiornaHome
    End If
End Sub

Private Function GiornoUltimaProposta() As Long
    Dim t As String
    On Error Resume Next
    t = ThisWorkbook.Names(NOME_PROPOSTA).RefersTo
    If Len(t) > 1 Then GiornoUltimaProposta = CLng(Val(Mid$(t, 2)))
End Function

Private Sub SegnaProposta()
    On Error Resume Next
    ThisWorkbook.Names(NOME_PROPOSTA).Delete
    ThisWorkbook.Names.Add Name:=NOME_PROPOSTA, RefersTo:="=" & CLng(Date), Visible:=False
End Sub
