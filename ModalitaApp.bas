Attribute VB_Name = "modModalitaApp"
Option Explicit

' ============================================================================
' MODALITA' APP: piu' spazio sullo schermo
'   EntraModalitaApp  -> nasconde barra multifunzione e barra della formula
'                        (se nelle Impostazioni e' SI); lanciata quando il file
'                        si apre o torna in primo piano
'   EsciModalitaApp   -> le rimette visibili; lanciata quando si passa a un
'                        altro file o si chiude questo
'   AlternaBarre      -> Ctrl+Maiusc+B: mostra o nasconde le barre a mano
' Le barre tornano sempre negli altri file di Excel.
' Scorciatoie (solo in questo file): Ctrl+Maiusc+N nuova prenotazione,
' Ctrl+Maiusc+F Cerca, Ctrl+Maiusc+H Home.
' Fogli tecnici (Registro pulizie, Registro operazioni, Impostazioni, Verifica):
' linguette nascoste, si aprono dalla Home; restano visibili solo mentre li usi.
'   NascondiFogliTecnici -> (anche ad ogni cambio di foglio) nasconde quelli non in uso
'   MostraFogliTecnici   -> Alt+F8: rimostra tutte le linguette fino alla chiusura del file
'   ApriFoglioTecnico    -> rende visibile e apre uno di questi fogli
' Richiede modImpostazioni.
' ============================================================================

Private Const FOGLI_TECNICI As String = "Registro pulizie|Registro operazioni|Impostazioni|Verifica"
Private mMostraTutti As Boolean                    ' True dopo MostraFogliTecnici (fino alla chiusura del file)

Public Sub EntraModalitaApp()
    On Error Resume Next
    Application.OnKey "^+b", "AlternaBarre"
    Application.OnKey "^+B", "AlternaBarre"
    Application.OnKey "^+n", "ApriPrenotazione"
    Application.OnKey "^+N", "ApriPrenotazione"
    Application.OnKey "^+f", "ApriRicerca"
    Application.OnKey "^+F", "ApriRicerca"
    Application.OnKey "^+h", "VaiHome"
    Application.OnKey "^+H", "VaiHome"
    If ModalitaAppAttiva() Then NascondiBarre
End Sub

Public Sub EsciModalitaApp()
    On Error Resume Next
    Application.OnKey "^+b"
    Application.OnKey "^+B"
    Application.OnKey "^+n"
    Application.OnKey "^+N"
    Application.OnKey "^+f"
    Application.OnKey "^+F"
    Application.OnKey "^+h"
    Application.OnKey "^+H"
    MostraBarre
End Sub

' ---------------------------------------------------------------- fogli tecnici
' Nasconde le linguette dei fogli tecnici, tranne quello che si sta usando
Public Sub NascondiFogliTecnici()
    Dim nome As Variant, ws As Worksheet
    On Error Resume Next
    If mMostraTutti Then Exit Sub
    If UCase$(Left$(Impostazione(IMP_FOGLI_TECNICI, "SI"), 1)) = "N" Then Exit Sub
    For Each nome In Split(FOGLI_TECNICI, "|")
        Set ws = Nothing
        Set ws = ThisWorkbook.Worksheets(CStr(nome))
        If Not ws Is Nothing Then
            If Not ws Is ActiveSheet And ws.Visible = xlSheetVisible Then ws.Visible = xlSheetHidden
        End If
    Next nome
End Sub

' Alt+F8: rimostra tutte le linguette (fino alla chiusura del file)
Public Sub MostraFogliTecnici()
    Dim nome As Variant
    On Error Resume Next
    mMostraTutti = True
    For Each nome In Split(FOGLI_TECNICI, "|")
        ThisWorkbook.Worksheets(CStr(nome)).Visible = xlSheetVisible
    Next nome
End Sub

' Rende visibile un foglio tecnico (prima di attivarlo da codice)
Public Sub RendiVisibile(ByVal nome As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(nome).Visible = xlSheetVisible
End Sub

Public Sub AlternaBarre()
    If Application.DisplayFormulaBar Then NascondiBarre Else MostraBarre
End Sub

Private Sub NascondiBarre()
    On Error Resume Next
    Application.DisplayFormulaBar = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",False)"
End Sub

Private Sub MostraBarre()
    On Error Resume Next
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",True)"
    Application.DisplayFormulaBar = True
End Sub
