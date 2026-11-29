Attribute VB_Name = "modPrimaData"
Option Explicit

' ============================================================================
' PRIMA DATA UTILE per un candidato
' La prima seduta futura (da domani) con almeno un posto libero che rispetta:
'   - almeno 1 mese e 1 giorno da ogni altra prova della stessa persona
'   - la scadenza della pratica (registrazione + 6 mesi) e il massimo di 2 prove
' Usata dal modulo "Nuova prenotazione". Richiede modGestionePrenotazioni e modImpostazioni.
' ============================================================================

' Restituisce la data (0 = nessuna seduta aperta utile) e in rigaTurno la riga del Calendario del primo turno libero
Public Function PrimaDataUtile(ByVal cognome As String, ByVal nome As String, ByVal dataPratica As Date, ByRef rigaTurno As Long) As Date
    Dim s As Variant, t As Variant, d As Date, scadenza As Date
    Dim bl As String, blP As String, av As String, valida As Boolean

    rigaTurno = 0
    cognome = TestoPulito(cognome): nome = TestoPulito(nome)
    If dataPratica > 0 Then scadenza = DateAdd("m", MesiValiditaPratica(), dataPratica)

    For Each s In SeduteFuture()
        d = s(0)
        If scadenza > 0 And d > scadenza Then Exit Function          ' oltre la scadenza: non ci sono date utili
        If d > Date And s(1) > 0 Then
            If Len(cognome) > 0 Then
                ControllaProve cognome, nome, d, 0, dataPratica, bl, blP, av
                valida = (Len(bl) = 0 And Len(blP) = 0)
            Else
                valida = True
            End If
            If valida Then
                For Each t In TurniSeduta(d)
                    If t(2) > 0 Then
                        rigaTurno = t(0)
                        PrimaDataUtile = d
                        Exit Function
                    End If
                Next t
            End If
        End If
    Next s
End Function
