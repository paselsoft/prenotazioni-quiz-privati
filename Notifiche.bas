Attribute VB_Name = "modNotifiche"
Option Explicit

' ============================================================================
' NOTIFICHE NON BLOCCANTI
'   Notifica testo  -> una fascia verde in alto sul foglio visibile ("Prenotato ...")
'                      che sparisce da sola dopo qualche secondo: niente OK da premere.
'                      Compare appena la macro in corso e' finita (anche se si cambia foglio).
'   TogliNotifica   -> toglie la fascia (anche all'apertura del file, se ne fosse rimasta una)
' Il testo va anche nella barra di stato in basso.
' Richiede modProtezione (SbloccaFoglio / RiproteggiFoglio).
' ============================================================================

Private Const NOME_FASCIA As String = "notificaFascia"
Private Const SECONDI As Long = 5
Private mTesto As String
Private mErasalvato As Boolean

Public Sub Notifica(ByVal testo As String)
    mTesto = testo
    Application.StatusBar = testo
    On Error Resume Next
    Application.OnTime Now, "MostraNotifica"           ' a macro finita, sul foglio che resta visibile
End Sub

Public Sub MostraNotifica()
    Dim ws As Worksheet, s As Shape, l As Single, t As Single, w As Single
    On Error Resume Next
    If Len(mTesto) = 0 Then Exit Sub
    TogliNotifica
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub
    mErasalvato = ThisWorkbook.Saved
    w = 460
    l = ActiveWindow.VisibleRange.Left + (ActiveWindow.UsableWidth - w) / 2
    If l < ActiveWindow.VisibleRange.Left + 10 Then l = ActiveWindow.VisibleRange.Left + 10
    t = ActiveWindow.VisibleRange.Top + 8
    SbloccaFoglio ws
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, l, t, w, 36)
    If Not s Is Nothing Then
        s.Name = NOME_FASCIA
        s.Placement = xlFreeFloating
        s.Fill.ForeColor.RGB = RGB(22, 101, 52)
        s.Line.Visible = msoFalse
        s.Shadow.Visible = msoTrue
        s.Shadow.OffsetX = 0: s.Shadow.OffsetY = 2: s.Shadow.Transparency = 0.7
        With s.TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .MarginLeft = 10: .MarginRight = 10
            .TextRange.Text = ChrW(10003) & "  " & mTesto
            .TextRange.Font.Name = "Segoe UI"
            .TextRange.Font.Size = 10.5
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        End With
        s.OnAction = "TogliNotifica"                    ' un clic la chiude subito
    End If
    RiproteggiFoglio ws
    If mErasalvato Then ThisWorkbook.Saved = True       ' la fascia non deve far chiedere "Salvare?"
    Application.OnTime Now + TimeSerial(0, 0, SECONDI), "TogliNotifica"
End Sub

Public Sub TogliNotifica()
    Dim ws As Worksheet, s As Shape, salvato As Boolean, trovata As Boolean
    On Error Resume Next
    salvato = ThisWorkbook.Saved
    For Each ws In ThisWorkbook.Worksheets
        Set s = Nothing
        Set s = ws.Shapes(NOME_FASCIA)
        If Not s Is Nothing Then
            SbloccaFoglio ws
            s.Delete
            RiproteggiFoglio ws
            trovata = True
        End If
    Next ws
    If trovata And (salvato Or mErasalvato) Then ThisWorkbook.Saved = True
    mErasalvato = False
    If trovata Then Application.StatusBar = False
End Sub
