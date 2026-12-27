Option Explicit

' The standard control paint: face fill + 3D edge (or flat single border) + text,
' resolved through the internal ThemePainter seam. Label and CommandButton paint
' this way, so their IOxControl_Render is a single call.
' A control with bespoke parts (a CheckBox glyph, a TextBox caret) gives those
' their own sub-part nodes in its own Render instead of calling this. See the
' "add a control" recipe in docs/specs/RENDERING_ARCHITECTURE.md s5.
'
' Geometry is surface-absolute (v1 identity transforms). Text references the content-
' hash run id the measure pre-pass stamped on Core.RunId (UserForm, via
' CalcForms.Surface.MeasureBatch); color/edge selection is the only appearance the kernel
' ever receives, already resolved to bytes.

Public Sub OxPaintStandardControl( _
        ByVal Core As OxControlCore, _
        ByVal Surface As OxSceneBuilder, _
        ByVal Align As String, _
        Optional ByVal Focused As Boolean = False, _
        Optional ByVal DefaultOutline As Boolean = False)
    Surface.OpenNode Core.NodeId, True, Core.PaintParentId, Core.ZOrder, _
        Core.PaintLeft, Core.PaintTop, Core.Width, Core.Height, Core.Visible

    OxThemePaintControlFrame Core, Surface, DefaultOutline
    OxPaintCaptionPicture Core, Surface

    If Len(Core.DisplayText) > 0 Then
        Dim Tx As Single, Ty As Single, Tw As Single, Th As Single
        Tx = Core.PaintLeft + 4
        Ty = Core.PaintTop + 3
        Tw = Core.Width - 8
        If Tw < 1 Then Tw = 1
        Th = Core.Height - 6
        If Core.Kind = oxControlLabel Then
            ' Label captions start at the site edge and use a top-aligned line;
            ' button-style padding and vertical centering move them visibly.
            Tx = Core.PaintLeft
            Ty = Core.PaintTop + 0.75
            If Core.DialogText Then Ty = Core.PaintTop - 0.75
            Tw = Core.Width
            Th = Core.MeasuredHeight
            If Th > Core.Height - 0.75 Then Th = Core.Height - 0.75
        Else
            OxRoomForLine Core, Ty, Th
        End If
        If Th < 1 Then Th = 1
        OxPaintCaption Core, Surface, Tx, Ty, Tw, Th, Align
    End If

    If Focused And Core.Enabled Then
        Surface.StrokeRect Core.PaintLeft, Core.PaintTop, Core.Width, Core.Height, _
            OxThemeFocusAdornerColor(), 255, 1
    End If

    Surface.CloseNode
End Sub

' The caption in the place given to it, or beside the control's picture. It stands in the middle of the
' height, or starts at the top where its lines need more than that.
Public Sub OxPaintCaption( _
        ByVal Core As OxControlCore, ByVal Surface As OxSceneBuilder, _
        ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, ByVal Align As String)
    Dim RunId As String, TextWidth As Single, TextHeight As Single
    If Not Core.Picture Is Nothing Then
        OxPlacePicture Core, X, Y, W, H, Align
    Else
        OxCaptionSize Core, W, TextWidth, TextHeight
        If TextHeight > Core.MeasuredHeight Then
            If Core.Kind <> oxControlLabel And TextHeight < H Then Y = Y + (H - TextHeight) / 2
            PaintCaptionLines Core, Surface, X, Y, W, Align
            Exit Sub
        End If
    End If
    RunId = Core.RunId
    If Len(RunId) = 0 Then RunId = "0"
    Dim Side As String
    Side = Align
    If Core.DialogText And Core.MeasuredWidth > W Then Side = "left"
    OxThemePaintTextRun Core, Surface, X, Y, W, H, RunId, Side, False, True, False
End Sub

Private Function IsLineBreak(ByVal Token As String) As Boolean
    IsLineBreak = (Token = vbCr Or Token = vbLf Or Token = vbCrLf)
End Function

Private Function IsSpace(ByVal Token As String) As Boolean
    IsSpace = (Left$(Token, 1) = " " Or Left$(Token, 1) = vbTab)
End Function

' The last part of the caption's line that starts at part First, how wide the line is without the
' spaces at its end, and the part that the next line starts with (0 after the last line). A line ends
' at a line break and, with WordWrap, before the word that does not fit.
Private Sub TakeLine(ByVal Core As OxControlCore, ByVal First As Long, ByVal Wide As Single, _
        ByRef Last As Long, ByRef LineWidth As Single, ByRef NextFirst As Long)
    Dim I As Long, Token As String, X As Single, HasWord As Boolean
    Last = First - 1
    LineWidth = 0
    NextFirst = 0
    For I = First To Core.MeasureTextCount - 1
        Token = Core.MeasureText(I)
        If IsLineBreak(Token) Then
            NextFirst = I + 1
            Exit Sub
        End If
        X = X + Core.TextPartWidth(I)
        If Not IsSpace(Token) Then
            If Core.WordWrap And HasWord And X > Wide Then
                NextFirst = I
                Exit Sub
            End If
            HasWord = True
            Last = I
            LineWidth = X
        End If
    Next I
End Sub

' The size of the caption with all its lines, in a place of this width.
Public Sub OxCaptionSize(ByVal Core As OxControlCore, ByVal Wide As Single, _
        ByRef TextWidth As Single, ByRef TextHeight As Single)
    Dim First As Long, Last As Long, NextFirst As Long, LineWidth As Single, Lines As Long
    TextWidth = Core.MeasuredWidth
    TextHeight = Core.MeasuredHeight
    If Core.MeasureTextCount < 2 Then Exit Sub
    TextWidth = 0
    First = 1
    Do While First > 0
        Lines = Lines + 1
        TakeLine Core, First, Wide, Last, LineWidth, NextFirst
        If LineWidth > TextWidth Then TextWidth = LineWidth
        First = NextFirst
    Loop
    TextHeight = Lines * Core.MeasuredHeight
End Sub

' The lines from Y down. A last line that only partly fits is cut off at the control's edge.
Private Sub PaintCaptionLines( _
        ByVal Core As OxControlCore, ByVal Surface As OxSceneBuilder, _
        ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal Align As String)
    Dim LineHeight As Single, First As Long, Last As Long, NextFirst As Long, LineWidth As Single
    Dim I As Long, TextX As Single, Bottom As Single
    LineHeight = Core.MeasuredHeight
    If LineHeight < 1 Then LineHeight = 1
    Bottom = Core.PaintTop + Core.Height
    Surface.ClipNode Core.PaintLeft, Core.PaintTop, Core.Width, Core.Height
    First = 1
    Do While First > 0 And Y < Bottom
        TakeLine Core, First, W, Last, LineWidth, NextFirst
        Select Case Align
            Case "center": TextX = X + (W - LineWidth) / 2
            Case "right": TextX = X + W - LineWidth
            Case Else: TextX = X
        End Select
        For I = First To Last
            If Core.TextPartWidth(I) > 0 And Not IsSpace(Core.MeasureText(I)) Then
                OxThemePaintTextRun Core, Surface, TextX, Y, Core.TextPartWidth(I), LineHeight, _
                    Core.TextPartRunId(I), "left", False, True, False
            End If
            TextX = TextX + Core.TextPartWidth(I)
        Next I
        Y = Y + LineHeight
        First = NextFirst
    Loop
End Sub

Public Sub OxPaintToggleButton( _
        ByVal Core As OxControlCore, _
        ByVal Surface As OxSceneBuilder, _
        ByVal Focused As Boolean, _
        ByVal Latched As Boolean)
    OxThemePaintToggleButton Core, Surface, Focused, Latched
End Sub

Public Sub OxPaintOptionButton( _
        ByVal Core As OxControlCore, _
        ByVal Surface As OxSceneBuilder, _
        ByVal Focused As Boolean, _
        ByVal Checked As Boolean)
    OxThemePaintOptionButton Core, Surface, Checked, Focused
End Sub

' Where the picture beside a caption stands, and the caption's own place, both in the control. The
' two stand together in the middle, the picture by PicturePosition: 0 to 2 left of the caption, 3 to
' 5 right of it, 6 to 8 above it, 9 to 11 below it, 12 behind it.
Private Sub LayOutPicture(ByVal Core As OxControlCore, _
        ByRef PictureX As Single, ByRef PictureY As Single, ByRef TextX As Single, ByRef TextY As Single)
    Const GAP As Single = 3
    Dim Pw As Single, Ph As Single, Tw As Single, Th As Single, Side As Long, Along As Long, Between As Single
    Dim W As Single, H As Single
    Pw = Core.Picture.PointsWide
    Ph = Core.Picture.PointsHigh
    If Len(Core.DisplayText) > 0 Then
        Tw = Core.MeasuredWidth
        Th = Core.MeasuredHeight
        Between = GAP
    End If
    Side = Core.PicturePosition \ 3
    Along = Core.PicturePosition Mod 3
    If Side = 4 Then
        PictureX = (Core.Width - Pw) / 2
        PictureY = (Core.Height - Ph) / 2
        TextX = (Core.Width - Tw) / 2
        TextY = (Core.Height - Th) / 2
        Exit Sub
    End If
    If Side < 2 Then
        W = Pw + Between + Tw
        H = Larger(Ph, Th)
    Else
        W = Larger(Pw, Tw)
        H = Ph + Between + Th
    End If
    PictureX = (Core.Width - W) / 2
    PictureY = (Core.Height - H) / 2
    TextX = PictureX
    TextY = PictureY
    ' The smaller of the two stands at the start, in the middle or at the end of the larger one.
    If Side < 2 Then
        PictureY = PictureY + (H - Ph) * Along / 2
        TextY = TextY + (H - Th) * Along / 2
        If Side = 0 Then TextX = TextX + Pw + Between Else PictureX = PictureX + Tw + Between
    Else
        PictureX = PictureX + (W - Pw) * Along / 2
        TextX = TextX + (W - Tw) * Along / 2
        If Side = 2 Then TextY = TextY + Ph + Between Else PictureY = PictureY + Th + Between
    End If
End Sub

Private Function Larger(ByVal A As Single, ByVal B As Single) As Single
    If A > B Then Larger = A Else Larger = B
End Function

' Moves the caption's place, given for a control without a picture, to its place beside the picture.
Public Sub OxPlacePicture(ByVal Core As OxControlCore, _
        ByRef Tx As Single, ByRef Ty As Single, ByRef Tw As Single, ByRef Th As Single, ByRef Align As String)
    Dim Px As Single, Py As Single, X As Single, Y As Single
    LayOutPicture Core, Px, Py, X, Y
    Tx = Core.PaintLeft + X
    Ty = Core.PaintTop + Y
    Tw = Core.MeasuredWidth
    Th = Core.MeasuredHeight
    Align = "left"
End Sub

Public Sub OxPaintCaptionPicture(ByVal Core As OxControlCore, ByVal Surface As OxSceneBuilder)
    Dim Px As Single, Py As Single, X As Single, Y As Single
    If Core.Picture Is Nothing Then Exit Sub
    LayOutPicture Core, Px, Py, X, Y
    PaintPart Surface, Core.Picture, Core.PaintLeft + Px, Core.PaintTop + Py, _
        Core.Picture.PointsWide, Core.Picture.PointsHigh, _
        Core.PaintLeft, Core.PaintTop, Core.PaintLeft + Core.Width, Core.PaintTop + Core.Height
End Sub

' A picture in an area, by the MSForms properties of the same names.
Public Sub OxPaintPicture(ByVal Surface As OxSceneBuilder, ByVal Picture As OxPicture, _
        ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, _
        ByVal SizeMode As Long, ByVal Alignment As Long, ByVal Tiling As Boolean)
    Dim Pw As Single, Ph As Single, Px As Single, Py As Single, Factor As Single
    If W <= 0 Or H <= 0 Then Exit Sub
    Pw = Picture.PointsWide
    Ph = Picture.PointsHigh
    If SizeMode = 1 Then
        Pw = W
        Ph = H
    ElseIf SizeMode = 3 Then
        Factor = W / Pw
        If H / Ph < Factor Then Factor = H / Ph
        Pw = Pw * Factor
        Ph = Ph * Factor
    End If
    Select Case Alignment
        Case 1, 4: Px = X + W - Pw
        Case 2: Px = X + (W - Pw) / 2
        Case Else: Px = X
    End Select
    Select Case Alignment
        Case 3, 4: Py = Y + H - Ph
        Case 2: Py = Y + (H - Ph) / 2
        Case Else: Py = Y
    End Select
    If Not Tiling Then
        PaintPart Surface, Picture, Px, Py, Pw, Ph, X, Y, X + W, Y + H
        Exit Sub
    End If
    ' A tiny picture repeats at most this often each way.
    Const MOST As Long = 64
    Dim Row As Long, Column As Long, FirstX As Single
    FirstX = Px - Pw * -Int(-(Px - X) / Pw)
    Py = Py - Ph * -Int(-(Py - Y) / Ph)
    For Row = 0 To MOST
        If Py + Row * Ph >= Y + H Then Exit For
        For Column = 0 To MOST
            If FirstX + Column * Pw >= X + W Then Exit For
            PaintPart Surface, Picture, FirstX + Column * Pw, Py + Row * Ph, Pw, Ph, X, Y, X + W, Y + H
        Next Column
    Next Row
End Sub

' The part of a picture that lies in an area. The source is in points of the picture's own size.
Private Sub PaintPart(ByVal Surface As OxSceneBuilder, ByVal Picture As OxPicture, _
        ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, _
        ByVal Left As Single, ByVal Top As Single, ByVal Right As Single, ByVal Bottom As Single)
    Dim ScaleX As Single, ScaleY As Single
    If Left < X Then Left = X
    If Top < Y Then Top = Y
    If Right > X + W Then Right = X + W
    If Bottom > Y + H Then Bottom = Y + H
    If Right <= Left Or Bottom <= Top Then Exit Sub
    ScaleX = Picture.PointsWide / W
    ScaleY = Picture.PointsHigh / H
    Surface.DrawImage Picture.Number, _
        (Left - X) * ScaleX, (Top - Y) * ScaleY, (Right - Left) * ScaleX, (Bottom - Top) * ScaleY, _
        Left, Top, Right - Left, Bottom - Top, "stretch"
End Sub
