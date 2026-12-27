Option Explicit

' What the controls of this library paint alike. In the flat look the shades come from the host's table
' of colors, in the classic one from the raised and sunken edges of an old toolbar.

Public Function ExLineColor() As Long
    ExLineColor = OxThemeEdgeShadow()
    If OxIsFlat() Then ExLineColor = OxLook(oxLookLine)
End Function

' The quiet ground of a heading, or of a marked row in a list without the focus.
Public Function ExQuietColor() As Long
    ExQuietColor = OxThemeFaceColor(oxControlCommandButton, False, True)
    If OxIsFlat() Then ExQuietColor = OxLook(oxLookGround)
End Function

' The ground of a button that shows itself only under the pointer, or while it is on or pressed.
Public Sub ExPaintFace(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, _
        ByVal Hot As Boolean, ByVal Down As Boolean)
    If Not Hot And Not Down Then Exit Sub
    If OxIsFlat() Then
        OxFlatBox Surface, X, Y, W, H, OxLook(IIf(Down, oxLookPressedButton, oxLookButton)), OxLook(IIf(Down, oxLookAccent, oxLookLine))
    Else
        Surface.DrawEdge X, Y, W, H, IIf(Down, "sunken", "raised"), OxThemeEdgeLight(), OxThemeEdgeShadow()
    End If
End Sub

' A small arrow downwards around a point. It is one figure: rows of its own would come out uneven where a
' point is no whole number of pixels.
Public Sub ExPaintArrow(ByVal Surface As OxSceneBuilder, ByVal Core As OxControlCore, ByVal X As Single, ByVal Y As Single)
    Surface.Polygon OxThemeResolveText(Core), 255, X - 2.625, Y - 1.5, X + 2.625, Y - 1.5, X, Y + 1.5
End Sub
