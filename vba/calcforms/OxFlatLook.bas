Option Explicit

' A flat look with a table of colors from the host, for an application's own windows. Without one the
' controls look as Excel draws them (OxTheme.bas), and that is what a workbook's forms get.
Public Enum OxLookColor
    oxLookGround = 0
    oxLookField = 1
    oxLookInk = 2
    oxLookPaleInk = 3
    oxLookLine = 4
    oxLookAccent = 5
    oxLookInkOnAccent = 6
    oxLookButton = 7
    oxLookPressedButton = 8
    oxLookRadius = 9 ' of corners, in tenths of a point
End Enum

Private mTable(0 To 9) As Long
Private mFlat As Boolean

' The ten numbers of OxLookColor, separated by commas; colors are red-first (&HRRGGBB). An empty text
' brings the classic look back. A form that is on the screen takes the new look at its Repaint.
Public Sub OxUseLook(ByVal Colors As String)
    Dim Parts() As String, I As Long
    mFlat = Len(Colors) > 0
    If Not mFlat Then Exit Sub
    Parts = Split(Colors, ",")
    If UBound(Parts) <> 9 Then Err.Raise 5
    For I = 0 To 9
        mTable(I) = CLng(Parts(I))
    Next I
End Sub

Public Function OxIsFlat() As Boolean
    OxIsFlat = mFlat
End Function

Public Function OxLook(ByVal Which As OxLookColor) As Long
    OxLook = mTable(Which)
End Function

Public Function OxFlatFace(ByVal Kind As OxControlKind, ByVal IsPressed As Boolean, ByVal IsEnabled As Boolean) As Long
    Select Case Kind
        Case oxControlTextBox, oxControlListBox, oxControlComboBox, oxControlOtherField, oxControlCheckBox, oxControlOptionButton
            OxFlatFace = mTable(IIf(IsEnabled, oxLookField, oxLookGround))
        Case oxControlCommandButton, oxControlToggleButton, oxControlSpinButton
            OxFlatFace = mTable(IIf(IsPressed, oxLookPressedButton, oxLookButton))
        Case Else
            OxFlatFace = mTable(oxLookGround)
    End Select
End Function

' The number of a Windows system color.
Public Function OxFlatSystemColor(ByVal Number As Long) As Long
    Select Case Number
        Case 5: OxFlatSystemColor = mTable(oxLookField)
        Case 7, 8, 9, 18, 19, 23: OxFlatSystemColor = mTable(oxLookInk)
        Case 17: OxFlatSystemColor = mTable(oxLookPaleInk)
        Case 6, 10, 11, 16, 20, 21, 22: OxFlatSystemColor = mTable(oxLookLine)
        Case 2, 13, 26: OxFlatSystemColor = mTable(oxLookAccent)
        Case 14: OxFlatSystemColor = mTable(oxLookInkOnAccent)
        Case 24: OxFlatSystemColor = mTable(oxLookField)
        Case Else: OxFlatSystemColor = mTable(oxLookGround)
    End Select
End Function

Public Sub OxFlatFrame(ByVal Core As OxControlCore, ByVal Surface As OxSceneBuilder, ByVal Accent As Boolean)
    Dim Line As Long
    If Core.BackStyle = 0 Then Exit Sub
    Line = mTable(IIf(Accent, oxLookAccent, oxLookLine))
    Select Case Core.Kind
        Case oxControlLabel, oxControlImage, oxControlFrame
            Surface.FillRect Core.PaintLeft, Core.PaintTop, Core.Width, Core.Height, OxThemeResolveFace(Core), 255
        Case Else
            OxFlatBox Surface, Core.PaintLeft, Core.PaintTop, Core.Width, Core.Height, OxThemeResolveFace(Core), Line
    End Select
End Sub

' A filled box with a thin line and the look's corners.
Public Sub OxFlatBox(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, _
        ByVal Fill As Long, ByVal Line As Long)
    Surface.RoundRect X + 0.375, Y + 0.375, W - 0.75, H - 0.75, mTable(oxLookRadius) / 10, Fill, 255, Line, 255, 0.75
End Sub

Public Sub OxFlatCheck(ByVal Core As OxControlCore, ByVal Surface As OxSceneBuilder, _
        ByVal X As Single, ByVal Y As Single, ByVal Checked As Boolean)
    Const SIDE As Single = 9
    Dim Color As Long
    If Not Checked Then
        Surface.RoundRect X + 0.375, Y + 0.375, SIDE, SIDE, 1.5, OxThemeFaceColor(Core.Kind, Core.Pressed, Core.Enabled), 255, _
            mTable(oxLookPaleInk), 255, 0.75
        Exit Sub
    End If
    Color = mTable(IIf(Core.Enabled, oxLookAccent, oxLookPaleInk))
    Surface.RoundRect X + 0.375, Y + 0.375, SIDE, SIDE, 1.5, Color, 255, Color, 255, 0.75
    Surface.Line X + 2.4, Y + 5, X + 4.2, Y + 6.9, mTable(oxLookInkOnAccent), 255, 1.2
    Surface.Line X + 4.2, Y + 6.9, X + 7.5, Y + 3, mTable(oxLookInkOnAccent), 255, 1.2
End Sub

Public Sub OxFlatOption(ByVal Core As OxControlCore, ByVal Surface As OxSceneBuilder, _
        ByVal X As Single, ByVal Y As Single, ByVal Checked As Boolean)
    Const SIDE As Single = 9
    Dim Color As Long
    Color = mTable(IIf(Core.Enabled And Checked, oxLookAccent, oxLookPaleInk))
    Surface.Ellipse X + 0.375, Y + 0.375, SIDE, SIDE, OxThemeFaceColor(Core.Kind, Core.Pressed, Core.Enabled), 255, Color, 255, 0.75
    If Checked Then Surface.Ellipse X + 2.625, Y + 2.625, 4.5, 4.5, Color, 255, Color, 255, 0
End Sub

' The thumb of a scroll bar: a narrow rounded stroke in the middle of the track.
Public Sub OxFlatThumb(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single)
    Dim Inset As Single, Radius As Single
    If W < H Then Inset = W / 4 Else Inset = H / 4
    Radius = Inset
    Surface.RoundRect X + Inset, Y + Inset, W - 2 * Inset, H - 2 * Inset, Radius, mTable(oxLookLine), 255, mTable(oxLookLine), 255, 0
End Sub
