Attribute VB_Name = "modPrenotaCandidato"
Option Explicit

' ============================================================================
' PRENOTA CANDIDATO - nuova versione di "inserisciCandidato"
'
' Il nome resta "inserisciCandidato" cosi' il pulsante "Prenota Candidato"
' del Calendario continua a funzionare senza modifiche.
'
' Uso: nel Calendario scrivi il COGNOME in una postazione libera (colonne G-J),
' lascia il cursore su quella cella e premi "Prenota Candidato".
' La macro controlla dove hai cliccato e porta cognome, data e ora nella Maschera.
' ============================================================================

Private Const FOGLIO_CALENDARIO As String = "Calendario"
Private Const FOGLIO_MASCHERA As String = "Maschera"
Private Const COL_DATA As Long = 4               ' D: data della riga
Private Const COL_ORA As Long = 6                ' F: ora del turno
Private Const COL_PRIMA_POSTAZIONE As Long = 7   ' G: postazione 1

Public Sub inserisciCandidato()
    Dim cella As Range, wsCal As Worksheet, m As Worksheet
    Dim cognome As String, dataEsame As Variant, oraEsame As Variant, inSospeso As String

    Set wsCal = ThisWorkbook.Worksheets(FOGLIO_CALENDARIO)
    Set m = ThisWorkbook.Worksheets(FOGLIO_MASCHERA)
    Set cella = ActiveCell

    ' --- Dove hai cliccato? ---
    If Not cella.Worksheet Is wsCal Then
        MsgBox "Vai al Calendario e seleziona la postazione con il cognome del candidato.", vbExclamation, "Prenota candidato"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.CountLarge > 1 Then
        MsgBox "Seleziona una sola cella: la postazione del candidato.", vbExclamation, "Prenota candidato"
        Exit Sub
    End If
    If cella.Column < COL_PRIMA_POSTAZIONE Or cella.Column > GP_COL_PMAX Then
        MsgBox "Seleziona una postazione (colonne da G a J) nella riga dell'orario.", vbExclamation, "Prenota candidato"
        Exit Sub
    End If
    If cella.Column >= COL_PRIMA_POSTAZIONE + PostiRiga(cella.Row) Then
        MsgBox "La postazione " & (cella.Column - COL_PRIMA_POSTAZIONE + 1) & " non e' attiva in questo turno (posti: " & _
               PostiRiga(cella.Row) & "). Per aprirla usa ""Posti seduta"".", vbExclamation, "Prenota candidato"
        Exit Sub
    End If

    dataEsame = wsCal.Cells(cella.Row, COL_DATA).Value
    oraEsame = wsCal.Cells(cella.Row, COL_ORA).Value2
    If VarType(dataEsame) <> vbDate Or Not IsNumeric(oraEsame) Or Len(Trim$(CStr(oraEsame))) = 0 Then
        MsgBox "La cella selezionata non e' in una riga di turno (manca la data o l'ora)." & vbLf & _
               "Seleziona la postazione nella riga dell'orario desiderato.", vbExclamation, "Prenota candidato"
        Exit Sub
    End If
    If CDate(dataEsame) < Date Then
        MsgBox "La seduta del " & Format$(dataEsame, "dd/mm/yyyy") & " e' gia' passata.", vbExclamation, "Prenota candidato"
        Exit Sub
    End If

    cognome = UCase$(Application.WorksheetFunction.Trim(CStr(cella.Value)))
    If Len(cognome) = 0 Then
        MsgBox "La postazione e' vuota: scrivi prima il COGNOME del candidato, poi premi Prenota.", vbExclamation, "Prenota candidato"
        Exit Sub
    End If
    If cognome Like "*[0-9]*" Then
        MsgBox "Nella postazione c'e' """ & cognome & """: non sembra un cognome.", vbExclamation, "Prenota candidato"
        Exit Sub
    End If

    ' --- La Maschera contiene una prenotazione non ancora archiviata? ---
    If Application.WorksheetFunction.CountA(m.Range("A5"), m.Range("D5:F5")) > 0 Then
        inSospeso = Trim$(CStr(m.Range("C5").Value) & " " & CStr(m.Range("D5").Value))
        If MsgBox("Nella Maschera ci sono dati non ancora archiviati" & _
                  IIf(Len(inSospeso) > 0, " (" & inSospeso & ")", "") & "." & vbLf & vbLf & _
                  "Li cancello e preparo la prenotazione di " & cognome & "?", _
                  vbExclamation + vbYesNo + vbDefaultButton2, "Prenota candidato") = vbNo Then Exit Sub
    End If

    ' --- Compila la Maschera ---
    If cella.Value <> cognome Then cella.Value = cognome   ' uniforma il cognome anche nel Calendario
    m.Range("A5").ClearContents
    m.Range("D5:F5").ClearContents
    m.Range("A5").NumberFormat = "@"
    m.Range("E5").NumberFormat = "@"
    m.Range("B5").Value = Date
    m.Range("C5").Value = cognome
    m.Range("G5").Value = CDate(dataEsame)
    m.Range("H5").Value = CDbl(oraEsame) - Int(CDbl(oraEsame))
    m.Range("B5").NumberFormat = "dd/mm/yyyy"
    m.Range("G5").NumberFormat = "dd/mm/yyyy"
    m.Range("H5").NumberFormat = "hh:mm"

    m.Activate
    m.Range("A5").Select                    ' il cursore va sulla marca operativa
    Application.StatusBar = "Prenotazione di " & cognome & " - " & Format$(dataEsame, "dddd dd/mm/yyyy") & _
                            " ore " & Format$(m.Range("H5").Value, "hh:mm") & ", postazione " & _
                            (cella.Column - COL_PRIMA_POSTAZIONE + 1) & ": completa i dati e premi Archivia"
End Sub
