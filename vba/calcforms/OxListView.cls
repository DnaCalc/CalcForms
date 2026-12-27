Option Explicit

' How the rows of a ListBox, or of an opened ComboBox, lie in its client area: column heads, marks,
' columns and scroll bars, their sizes, the place under the mouse and the drawing. The owner keeps the
' selection and the first row in view. All sizes are Excel 16.0.20625's at 96 dpi.

' A mark's room, 17 pixels: a row with a mark is as high as that too.
Private Const MARK_PIXELS As Long = 17
Private Const MARK_WIDTH As Single = 12.75
Private Const BAR As Single = 12.75

Private mCore As OxControlCore
Private mRows As OxListRows
Private mBars As OxScroller
Private mColumns As Long
Private mMarks As Long
Private mHeads As Boolean
' What one row takes of the vertical bar's content.
Private mStep As Single
Private mShown As Long
Private mPressed As Boolean

Private Sub Class_Initialize()
    Set mBars = New OxScroller
    mBars.Bars = 3
    mBars.Keep = 0
    mColumns = 1
End Sub

Public Sub Attach(ByVal Core As OxControlCore, ByVal Rows As OxListRows)
    Set mCore = Core
    Set mRows = Rows
End Sub

Public Property Get Bars() As OxScroller
    Set Bars = mBars
End Property

Public Property Let Columns(ByVal Value As Long)
    mColumns = Value
End Property

' 0 none, 1 option buttons, 2 check boxes.
Public Property Get Marks() As Long
    Marks = mMarks
End Property
Public Property Let Marks(ByVal Value As Long)
    mMarks = Value
End Property

Public Property Get Heads() As Boolean
    Heads = mHeads
End Property
Public Property Let Heads(ByVal Value As Boolean)
    mHeads = Value
End Property

' --- Sizes ---
' The height of a row's text in device pixels: the font's em in whole pixels (truncated) times the
' family's line-height ratio, rounded. Tahoma 8.25 gives 13px at 100% and 19px at 150%, Tahoma 10 gives
' 16px; Arial 12 gives 18px and 27px. Tahoma and Arial are the families measured. Segoe UI has higher
' lines: 15px for 9 points at 100%, the height that Windows dialogs count with. Any other family uses the
' Tahoma ratio.
Private Function TextPixels(ByVal Dpi As Single) As Long
    Dim Em As Long, Ratio As Single
    Em = Int(mCore.FontSize * Dpi / 72 + 0.0001)
    Select Case LCase(mCore.FontName)
        Case "arial": Ratio = 1.117
        Case "segoe ui": If mCore.DialogText Then Ratio = 1.207 Else Ratio = 1.25
        Case Else: Ratio = 1.207
    End Select
    TextPixels = Int(Em * Ratio + 0.5)
    If TextPixels < 1 Then TextPixels = 1
End Function

Public Function RowPixels(ByVal Dpi As Single) As Long
    Dim Mark As Long
    RowPixels = TextPixels(Dpi)
    If mMarks = 0 Then Exit Function
    Mark = Int(MARK_PIXELS * Dpi / 96 + 0.5)
    If RowPixels < Mark Then RowPixels = Mark
End Function

' What the heads take, and the bar along the bottom. Overflow: there are more rows than fit.
Public Function ExtraPixels(ByVal Dpi As Single, ByVal Width As Single, ByVal Overflow As Boolean) As Long
    If mHeads Then ExtraPixels = TextPixels(Dpi)
    If BottomBar(Width, Overflow) Then ExtraPixels = ExtraPixels + Int(BAR * Dpi / 72 + 0.5)
End Function

Public Function RowHeight() As Single
    RowHeight = RowPixels(ScreenDpi()) * 72! / ScreenDpi()
End Function

Public Function HeadHeight() As Single
    If mHeads Then HeadHeight = TextPixels(ScreenDpi()) * 72! / ScreenDpi()
End Function

Private Function ScreenDpi() As Single
    ScreenDpi = 96! * mCore.HostZoom() / 100!
End Function

' Whether the columns need a bar along the bottom in a client area of this width.
Public Function BottomBar(ByVal Width As Single, ByVal Overflow As Boolean) As Boolean
    Dim Needed As Single
    Needed = NaturalWidth()
    If Overflow Then Width = Width - BAR
    BottomBar = Needed > 0 And Needed > Width + 0.01
End Function

Private Function MarkWidth() As Single
    If mMarks > 0 Then MarkWidth = MARK_WIDTH
End Function

Private Function NaturalWidth() As Single
    Dim Edges() As Single
    Edges = mRows.ColumnEdges(mColumns, 0)
    If Edges(mColumns) > 0 Then NaturalWidth = Edges(mColumns) + MarkWidth()
End Function

' The client area, how many rows show in it, and the first of them.
Public Sub Place(ByVal Width As Single, ByVal Height As Single, ByVal Shown As Long, ByVal TopRow As Long)
    mBars.Place Width, Height
    mBars.ContentWidth = NaturalWidth()
    mBars.ContentHeight = 0
    mShown = Shown
    mStep = 0
    If mRows.Count > Shown And Shown > 0 Then
        ' The bar counts in points: the rows in view fill it.
        mBars.ContentHeight = Height * 1000
        mStep = mBars.ViewHeight / Shown
        mBars.LineStep = mStep
        mBars.ContentHeight = mRows.Count * mStep
    End If
    If TopRow < 0 Then TopRow = 0
    mBars.MoveBy 0, TopRow * mStep - mBars.Top
End Sub

' --- The mouse, in the client area ---
' The row there, or -1.
Public Function RowAt(ByVal X As Single, ByVal Y As Single, ByVal TopRow As Long) As Long
    RowAt = -1
    If X < 0 Or Y < HeadHeight() Or mBars.Holds(X, Y) Then Exit Function
    If TopRow < 0 Then TopRow = 0
    RowAt = TopRow + Int((Y - HeadHeight()) / RowHeight())
    If RowAt >= mRows.Count Then RowAt = -1
End Function

' A press on a bar. True when it is one; TopRow is then the new first row.
Public Function Press(ByVal X As Single, ByVal Y As Single, ByRef TopRow As Long) As Boolean
    mPressed = mBars.Holds(X, Y)
    Press = mPressed
    If Not mPressed Then Exit Function
    If mBars.AskPress(X, Y) Then Follow TopRow
End Function

' The press on an arrow or on the track goes on.
Public Sub Repeat(ByVal X As Single, ByVal Y As Single, ByRef TopRow As Long)
    If mBars.AskRepeat(X, Y) Then Follow TopRow
End Sub

' True while a thumb is held.
Public Function Drag(ByVal X As Single, ByVal Y As Single, ByRef TopRow As Long) As Boolean
    Drag = mBars.Dragging
    If Not Drag Then Exit Function
    If mBars.AskDrag(X, Y) Then Follow TopRow
End Function

' The mouse button goes up. True when the press was on a bar.
Public Function Release() As Boolean
    Release = mPressed
    mPressed = False
    mBars.Release
End Function

Private Sub Follow(ByRef TopRow As Long)
    Dim Row As Long
    mBars.MoveBy mBars.PossibleX, 0
    If mBars.RequestY <> 0 And mStep > 0 Then
        Row = CLng((mBars.Top + mBars.PossibleY) / mStep)
        ' A part of the bar that moves less than half a row still moves.
        If Row = TopRow And Not mBars.Dragging Then Row = Row + Sgn(mBars.RequestY)
        If Row > mRows.Count - mShown Then Row = mRows.Count - mShown
        If Row < 0 Then Row = 0
        TopRow = Row
        mBars.MoveBy 0, TopRow * mStep - mBars.Top
    End If
    mCore.MarkDirty
End Sub

' --- Painting ---
' Into the open node, the client area starting at X and Y. The texts of the row TopRow start at the
' core's text part FirstPart, those of the heads at HeadPart. FocusRow has the focus frame, or -1.
Public Sub Paint(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal Height As Single, _
        ByVal TopRow As Long, ByVal SelectedCsv As String, ByVal Current As Long, ByVal FocusRow As Long, _
        ByVal FirstPart As Long, ByVal HeadPart As Long)
    Dim Edges() As Single, Row As Long, RowY As Single, High As Single, TextLeft As Single
    Dim View As Single, BandLeft As Single, Color As Long, Selected As Boolean, TextHigh As Single
    View = mBars.ViewWidth
    High = RowHeight()
    TextHigh = TextPixels(ScreenDpi()) * 72! / ScreenDpi()
    TextLeft = X + MarkWidth() - mBars.Left
    BandLeft = TextLeft
    If BandLeft < X Then BandLeft = X
    Edges = mRows.ColumnEdges(mColumns, View - MarkWidth())
    If TopRow < 0 Then TopRow = 0
    ' The bands first: one drawn after the row above it would take the feet of that row's letters.
    RowY = Y + HeadHeight()
    For Row = TopRow To mRows.Count - 1
        If RowY >= Y + Height - 0.1 Then Exit For
        If IsChosen(Row, SelectedCsv, Current) Then
            Surface.FillRect BandLeft, RowY, X + View - BandLeft, High, OxThemeSelectionBackColor(), 255
        End If
        RowY = RowY + High
    Next Row
    RowY = Y + HeadHeight()
    For Row = TopRow To mRows.Count - 1
        If RowY >= Y + Height - 0.1 Then Exit For
        Selected = IsChosen(Row, SelectedCsv, Current)
        If Selected Then Color = OxThemeSelectionTextColor() Else Color = OxThemeResolveText(mCore)
        If mMarks > 0 Then OxThemePaintListMark mCore, Surface, TextLeft - MARK_WIDTH, RowY, MARK_WIDTH, High, mMarks, Selected
        PaintCells Surface, Edges, TextLeft, X + View, RowY, TextHigh, FirstPart + (Row - TopRow) * mColumns, Color
        If Row = FocusRow Then
            Surface.StrokeRect BandLeft, RowY, X + View - BandLeft, High, OxThemeFocusAdornerColor(), 255, 1
        End If
        RowY = RowY + High
    Next Row
    If mHeads Then PaintHeads Surface, Edges, X, Y, TextLeft, TextHigh, HeadPart
End Sub

Private Function IsChosen(ByVal Row As Long, ByVal SelectedCsv As String, ByVal Current As Long) As Boolean
    If Len(SelectedCsv) = 0 Then
        IsChosen = (Row = Current)
    Else
        IsChosen = InStr(1, SelectedCsv, "," & CStr(Row) & ",", vbBinaryCompare) > 0
    End If
End Function

Private Sub PaintHeads(ByVal Surface As OxSceneBuilder, ByRef Edges() As Single, ByVal X As Single, ByVal Y As Single, _
        ByVal TextLeft As Single, ByVal High As Single, ByVal HeadPart As Long)
    Dim Column As Long, Color As Long, At As Single, Right As Single
    Color = OxThemeResolveText(mCore)
    Right = X + mBars.ViewWidth
    PaintCells Surface, Edges, TextLeft, Right, Y, High, HeadPart, Color
    Surface.FillRect X, Y + High - 0.75, Right - X, 0.75, Color, 255
    For Column = 0 To mColumns - 1
        At = TextLeft + Edges(Column)
        If (Column > 0 Or mMarks > 0) And At > X And At < Right Then
            Surface.FillRect At, Y, 0.75, High, Color, 255
        End If
    Next Column
End Sub

Private Sub PaintCells(ByVal Surface As OxSceneBuilder, ByRef Edges() As Single, ByVal TextLeft As Single, ByVal Right As Single, _
        ByVal Y As Single, ByVal High As Single, ByVal Part As Long, ByVal Color As Long)
    Dim Column As Long, At As Single, Wide As Single, RunId As String
    For Column = 0 To mColumns - 1
        At = TextLeft + Edges(Column) + mCore.RowTextInset
        Wide = TextLeft + Edges(Column + 1) - At
        If Column = mColumns - 1 Or At + Wide > Right Then Wide = Right - At
        RunId = mCore.TextPartRunId(Part + Column)
        If Len(RunId) > 0 And Wide > 0 Then
            Surface.DrawText At, Y, Wide, High, RunId, mCore.AlignName, False, True, Color, 255, False, Not mCore.Enabled
        End If
    Next Column
End Sub
