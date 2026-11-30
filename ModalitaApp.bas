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
' Richiede modImpostazioni.
' ============================================================================

Public Sub EntraModalitaApp()
    On Error Resume Next
    Application.OnKey "^+b", "AlternaBarre"
    Application.OnKey "^+B", "AlternaBarre"
    If ModalitaAppAttiva() Then NascondiBarre
End Sub

Public Sub EsciModalitaApp()
    On Error Resume Next
    Application.OnKey "^+b"
    Application.OnKey "^+B"
    MostraBarre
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
