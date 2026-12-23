Option Explicit

' Where the parts of a color palette lie, and how they are painted. A part is a color, or a row with a
' caption: Automatic above the colors, No Color and More Colors below them. All places are in points
' from the palette's upper left corner.

' The numbers of the rows with a caption; a color has its place in the list, from 0.
Public Enum exPalettePart
    exPaletteNothing = -1
    exPaletteAutomatic = -2
    exPaletteNoColor = -3
    exPaletteMore = -4
End Enum

Private Type Part
    Id As Long
    X As Single
    Y As Single
    W As Single
    H As Single
    Text As Long ' the core's text part, 0 for none
End Type

Private Const CELL As Single = 12.75
Private Const PITCH As Single = 15.75
Private Const ROW_HIGH As Single = 18
Private Const HEAD_HIGH As Single = 15
Private Const PAD As Single = 4.5

Private mColors() As Long
Private mNames() As String
Private mCount As Long
Private mHeads As Collection ' the text and the first color of each section
Private mStarts As Collection
Private mParts() As Part
Private mPartCount As Long
Private mTexts As Collection
Private mWidth As Single
Private mHeight As Single

Private Sub Class_Initialize()
    Read ""
End Sub

' Each line is a section: its head, then its colors, separated by tabs. A color is six hexadecimal
' digits, red first, and may have a name after a space: "FFFFFF White".
Public Sub Read(ByVal Colors As String)
    Dim Lines() As String, Cells() As String, L As Long, C As Long
    mCount = 0
    ReDim mColors(0 To 0)
    ReDim mNames(0 To 0)
    Set mHeads = New Collection
    Set mStarts = New Collection
    If Len(Colors) = 0 Then Exit Sub
    Lines = Split(Replace(Colors, vbCrLf, vbLf), vbLf)
    For L = 0 To UBound(Lines)
        If Len(Lines(L)) > 0 Then
            Cells = Split(Lines(L), vbTab)
            mHeads.Add Cells(0)
            mStarts.Add mCount
            For C = 1 To UBound(Cells)
                ReDim Preserve mColors(0 To mCount)
                ReDim Preserve mNames(0 To mCount)
                If Len(Cells(C)) < 6 Then Err.Raise 5, "CalcFormsExtra", "A color has six hexadecimal digits"
                mColors(mCount) = CLng(Val("&H" & Mid$(Cells(C), 1, 6) & "&"))
                mNames(mCount) = Mid$(Cells(C), 8)
                mCount = mCount + 1
            Next C
        End If
    Next L
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

' Red first (&HRRGGBB).
Public Property Get ColorOf(ByVal Id As Long) As Long
    ColorOf = mColors(Id)
End Property

Public Property Get NameOf(ByVal Id As Long) As String
    NameOf = mNames(Id)
    If Len(NameOf) = 0 Then NameOf = "#" & Right$("00000" & Hex$(mColors(Id)), 6)
End Property

Public Property Get Width() As Single
    Width = mWidth
End Property

Public Property Get Height() As Single
    Height = mHeight
End Property

' Give every part its place, and return the texts of the parts.
Public Function LayOut(ByVal Columns As Long, ByVal Automatic As String, ByVal NoColor As String, ByVal More As String) As Collection
    Dim Section As Long, First As Long, Last As Long, I As Long, At As Long, Y As Single
    mPartCount = 0
    ReDim mParts(0 To mCount + mHeads.Count + 2)
    Set mTexts = New Collection
    mWidth = Columns * PITCH - (PITCH - CELL) + PAD * 2
    Y = PAD
    If Len(Automatic) > 0 Then Y = AddRow(exPaletteAutomatic, Automatic, Y, ROW_HIGH)
    For Section = 1 To mHeads.Count
        If Len(mHeads.Item(Section)) > 0 Then
            Y = AddRow(exPaletteNothing, mHeads.Item(Section), Y, HEAD_HIGH)
        End If
        First = mStarts.Item(Section)
        If Section = mHeads.Count Then Last = mCount - 1 Else Last = mStarts.Item(Section + 1) - 1
        For I = First To Last
            At = I - First
            AddPart I, PAD + (At Mod Columns) * PITCH, Y + (At \ Columns) * PITCH, CELL, CELL, 0
        Next I
        If Last >= First Then Y = Y + ((Last - First) \ Columns + 1) * PITCH
    Next Section
    If Len(NoColor) > 0 Then Y = AddRow(exPaletteNoColor, NoColor, Y, ROW_HIGH)
    If Len(More) > 0 Then Y = AddRow(exPaletteMore, More, Y, ROW_HIGH)
    mHeight = Y + PAD - (PITCH - CELL)
    If Len(NoColor) + Len(More) > 0 Then mHeight = Y + PAD
    Set LayOut = mTexts
End Function

Private Function AddRow(ByVal Id As Long, ByVal Text As String, ByVal Y As Single, ByVal High As Single) As Single
    mTexts.Add Text
    AddPart Id, PAD, Y, mWidth - PAD * 2, High, mTexts.Count
    AddRow = Y + High
End Function

Private Sub AddPart(ByVal Id As Long, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, ByVal Text As Long)
    With mParts(mPartCount)
        .Id = Id
        .X = X
        .Y = Y
        .W = W
        .H = H
        .Text = Text
    End With
    mPartCount = mPartCount + 1
End Sub

' The part under a point. The gaps between the colors belong to no part.
Public Function PartAt(ByVal X As Single, ByVal Y As Single) As Long
    Dim I As Long
    PartAt = exPaletteNothing
    For I = 0 To mPartCount - 1
        With mParts(I)
            If X >= .X And X < .X + .W And Y >= .Y And Y < .Y + .H Then PartAt = .Id
        End With
    Next I
End Function

' The part that an arrow key goes to from Id; Id itself where there is no more in that direction.
Public Function Neighbour(ByVal Id As Long, ByVal DX As Long, ByVal DY As Long) As Long
    Dim Here As Long, I As Long, Best As Long, Distance As Single, Nearest As Single
    Neighbour = Id
    Here = IndexOf(Id)
    If Here < 0 Then
        For I = mPartCount - 1 To 0 Step -1
            If mParts(I).Id <> exPaletteNothing Then Neighbour = mParts(I).Id
        Next I
        Exit Function
    End If
    If DX <> 0 Then
        ' In the order of reading, over the ends of the rows.
        I = Here + DX
        Do While I >= 0 And I < mPartCount
            If mParts(I).Id <> exPaletteNothing Then
                Neighbour = mParts(I).Id
                Exit Function
            End If
            I = I + DX
        Loop
        Exit Function
    End If
    Best = -1
    For I = 0 To mPartCount - 1
        If mParts(I).Id <> exPaletteNothing And (mParts(I).Y - mParts(Here).Y) * DY > 1 Then
            Distance = Abs(mParts(I).Y - mParts(Here).Y) * 1000 + Abs(mParts(I).X - mParts(Here).X)
            If Best < 0 Or Distance < Nearest Then
                Best = I
                Nearest = Distance
            End If
        End If
    Next I
    If Best >= 0 Then Neighbour = mParts(Best).Id
End Function

Private Function IndexOf(ByVal Id As Long) As Long
    Dim I As Long
    IndexOf = -1
    If Id = exPaletteNothing Then Exit Function
    For I = 0 To mPartCount - 1
        If mParts(I).Id = Id Then
            IndexOf = I
            Exit Function
        End If
    Next I
End Function

' FirstText is the core's text part before this palette's own.
Public Sub Paint(ByVal Surface As OxSceneBuilder, ByVal Core As OxControlCore, ByVal X As Single, ByVal Y As Single, _
        ByVal FirstText As Long, ByVal Chosen As Long, ByVal Hot As Long, ByVal AutomaticColor As Long)
    Dim I As Long, TextLeft As Single
    For I = 0 To mPartCount - 1
        With mParts(I)
            If .Id >= 0 Then
                PaintColor Surface, X + .X, Y + .Y, .W, .H, mColors(.Id), Core.Enabled
            Else
                TextLeft = X + .X
                If .Id <> exPaletteNothing Then
                    TextLeft = TextLeft + 3
                    If .Id = Hot Then Surface.FillRect X + .X, Y + .Y, .W, .H, OxThemeFaceColor(oxControlCommandButton, True, True), 255
                End If
                If .Id = exPaletteAutomatic Then
                    PaintColor Surface, X + .X + 3, Y + .Y + (.H - 10.5) / 2, 10.5, 10.5, AutomaticColor, Core.Enabled
                    TextLeft = TextLeft + 15
                End If
                PaintText Surface, Core, FirstText + .Text, TextLeft, Y + .Y, X + .X + .W - TextLeft, .H
            End If
            If .Id <> exPaletteNothing Then
                If .Id = Chosen Or .Id = Hot Then PaintMark Surface, X + .X, Y + .Y, .W, .H, .Id >= 0
            End If
        End With
    Next I
End Sub

Public Sub PaintText(ByVal Surface As OxSceneBuilder, ByVal Core As OxControlCore, ByVal TextPart As Long, _
        ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single)
    Dim High As Single
    High = Core.TextPartHeight(TextPart)
    If Len(Core.TextPartRunId(TextPart)) = 0 Then Exit Sub
    OxThemePaintTextRun Core, Surface, X, Y + (H - High) / 2, W, High, Core.TextPartRunId(TextPart), "left", False, True, False
End Sub

Public Sub PaintColor(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, _
        ByVal Color As Long, ByVal Enabled As Boolean)
    Dim Alpha As Long
    Alpha = 255
    If Not Enabled Then Alpha = 90
    Surface.FillRect X, Y, W, H, Color, Alpha
    Surface.StrokeRect X, Y, W, H, OxThemeBorderColor(), Alpha, 0.75
End Sub

' Around the chosen part and the one under the mouse: a line in the accent color, and a thin light one
' inside it, so that the mark shows on every color.
Private Sub PaintMark(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, _
        ByVal OnColor As Boolean)
    If OnColor Then
        Surface.StrokeRect X + 0.75, Y + 0.75, W - 1.5, H - 1.5, &HFFFFFF, 255, 0.75
        Surface.StrokeRect X - 0.75, Y - 0.75, W + 1.5, H + 1.5, OxThemeFocusAdornerColor(), 255, 1.5
    Else
        Surface.StrokeRect X, Y, W, H, OxThemeFocusAdornerColor(), 255, 0.75
    End If
End Sub
