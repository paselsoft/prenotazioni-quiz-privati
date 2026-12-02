Attribute VB_Name = "modVersione"
Option Explicit

' ============================================================================
' VERSIONE DELLE MACRO
' Mostrata sulla Home. Va aggiornata (insieme alle note) a ogni modifica
' delle macro: chi apre il file vede subito quale versione sta usando.
' ============================================================================

Public Const VERSIONE_MACRO As String = "02/12/2026"
Public Const NOTE_VERSIONE As String = "53 interventi: marca della pratica in corso proposta per un'altra prova, email della seduta aperta in Outlook con un clic, conferme in una fascia verde che sparisce da sola, linguette dei fogli tecnici nascoste, tasti rapidi, riquadri della Home cliccabili, ricerca candidati per telefono, finestra di aggiornamento con barra di avanzamento, foglio Verifica in stile app e Istruzioni aggiornate, completamento dei cognomi solo nel Calendario anche in sedute piene, aggiornamento automatico delle macro, cognomi solo nel Calendario trovati da Cerca, avviso posti in esaurimento, Verifica sempre aggiornata, dettaglio delle sedute aperte, modalita' app (barre nascoste), giorni di chiusura, pratiche in scadenza, pulizia proposta all'apertura, avviso sola lettura, piu' sedute insieme, correzioni dalla Verifica, promemoria email, Home in stile app, foglio Settimana, foglio Sedute aperte, finestre ridisegnate, prenotazione guidata, ricerca e modifica, sedute, email, Home, verifica, protezione, backup, istruzioni, prima data utile"

' Alt+F8 > InfoVersione: mostra versione e note
Public Sub InfoVersione()
    MsgBox "Versione delle macro: " & VERSIONE_MACRO & vbLf & vbLf & NOTE_VERSIONE, vbInformation, "Versione"
End Sub
