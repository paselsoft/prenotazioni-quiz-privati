Attribute VB_Name = "modVersione"
Option Explicit

' ============================================================================
' VERSIONE DELLE MACRO
' Mostrata sulla Home. Va aggiornata (insieme alle note) a ogni modifica
' delle macro: chi apre il file vede subito quale versione sta usando.
' ============================================================================

Public Const VERSIONE_MACRO As String = "29/11/2026 c"
Public Const NOTE_VERSIONE As String = "40 interventi: pratiche in scadenza, pulizia proposta all'apertura, avviso sola lettura, piu' sedute insieme, correzioni dalla Verifica, promemoria email, Home in stile app, foglio Settimana, foglio Sedute aperte, finestre ridisegnate, prenotazione guidata, ricerca e modifica, sedute, email, Home, verifica, protezione, backup, istruzioni, prima data utile"

' Alt+F8 > InfoVersione: mostra versione e note
Public Sub InfoVersione()
    MsgBox "Versione delle macro: " & VERSIONE_MACRO & vbLf & vbLf & NOTE_VERSIONE, vbInformation, "Versione"
End Sub
