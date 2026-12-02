Attribute VB_Name = "modVersione"
Option Explicit

' ============================================================================
' VERSIONE DELLE MACRO
' Mostrata sulla Home. Va aggiornata (insieme alle note) a ogni modifica
' delle macro: chi apre il file vede subito quale versione sta usando.
' ============================================================================

Public Const VERSIONE_MACRO As String = "02/12/2026 (4)"
Public Const NOTE_VERSIONE As String = "55 interventi. Ultimi: posti liberi a ridosso della seduta con i candidati da chiamare, seduta di oggi evidenziata nel foglio Settimana, marca della pratica in corso proposta per un'altra prova, email della seduta in Outlook sul web dalla casella condivisa, conferme in una fascia verde, fogli tecnici senza linguetta, tasti rapidi, riquadri della Home cliccabili, aggiornamento automatico delle macro con finestra e barra di avanzamento. Elenco completo nel report (sezione A.8)."

' Alt+F8 > InfoVersione: mostra versione e note
Public Sub InfoVersione()
    MsgBox "Versione delle macro: " & VERSIONE_MACRO & vbLf & vbLf & NOTE_VERSIONE, vbInformation, "Versione"
End Sub
