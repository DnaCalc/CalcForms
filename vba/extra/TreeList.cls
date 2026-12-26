Option Explicit
Implements IOxControl
Implements IOxRepeat
Implements IOxDropDown

' Rows of text under each other, where a row can have rows of a deeper level below it that an arrow
' opens and closes. A row can have a paler text at the right edge and, with CheckBoxes, a check box.
'
' Rows have numbers from 0 in the order in which they were added; closed rows keep theirs.

' The person chose the row, with the mouse on its text or with Enter.
Public Event Click(ByVal Index As Long)
Public Event DblClick(ByVal Index As Long)
' The marked row is another one: ListIndex says which.
Public Event Change()
' The person opened or closed the rows below a row.
Public Event Expand(ByVal Index As Long, ByVal Opened As Boolean)
' The person set or cleared the check box of a row; the owner carries it to the rows above and below.
Public Event Check(ByVal Index As Long, ByVal Value As Boolean)
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event Enter()
Public Event [Exit](ByVal Cancel As ReturnBoolean)

Private Const LINE_READ As String = vbNullChar
Private Const KEY_ENTER As Integer = 13
Private Const KEY_SPACE As Integer = 32
Private Const KEY_PAGE_UP As Integer = 33
Private Const KEY_PAGE_DOWN As Integer = 34
Private Const KEY_END As Integer = 35
Private Const KEY_HOME As Integer = 36
Private Const KEY_LEFT As Integer = 37
Private Const KEY_UP As Integer = 38
Private Const KEY_RIGHT As Integer = 39
Private Const KEY_DOWN As Integer = 40

Private Const EDGE As Single = 1.5
Private Const INDENT As Single = 10.5
Private Const ARROW_WIDTH As Single = 11.25
Private Const CHECK_WIDTH As Single = 13.5
Private Const CHECK_SIDE As Single = 9.5
Private Const DETAIL_GAP As Single = 6

Private Type TreeRow
    Text As String
    Detail As String
    Level As Long
    Closed As Boolean
    Off As Boolean
    Checked As Long ' 0, 1, or 2 where some of the rows below are checked
    HasRows As Boolean
End Type

Private mCore As OxControlCore
Private mBars As OxScroller
Private mRows() As TreeRow
Private mCount As Long
' Lines of AddList: each is read into its row when that is first asked for, and is LINE_READ from then on.
Private mLines() As String
Private mFirstLine As Long
Private mLineCount As Long
' No closed row hides any of the rows from this one on, so no list of them is kept.
Private mPlain As Long
' The rows before mPlain that no closed row hides, and where each row stands among them: -1 for a hidden one.
Private mShown() As Long
Private mPlaces() As Long
Private mListedCount As Long
Private mShownCount As Long
Private mListed As Boolean
Private mRowHeight As Single
Private mCheckBoxes As Boolean
Private mIndex As Long
Private mPressed As Long
Private mBarPress As Boolean
Private mFocused As Boolean
Private mSeek As Boolean ' the marked row is to be in view at the next drawing, whatever the size is then
' The first place whose texts the core has, and how many: two parts each from part 1 on.
Private mFirst As Long
Private mPrepared As Long

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    Set mBars = New OxScroller
    mBars.Bars = 2
    mBars.Keep = 0
    mRowHeight = 15
    Clear
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' --- The rows ---
Public Sub Clear()
    mCount = 0
    mPlain = 0
    mLineCount = 0
    ReDim mRows(0 To 31)
    mIndex = -1
    mPressed = -1
    mBars.MoveBy 0, -mBars.Top
    Changed
End Sub

' A row belongs to the last row before it with a lower Level, from 0. Rows start open. Gives its number.
Public Function AddItem(ByVal Text As String, Optional ByVal Level As Long, Optional ByVal Detail As String) As Long
    Dim Fresh As TreeRow, Deepest As Long
    ReadTo mCount
    If mCount > 0 Then Deepest = mRows(mCount - 1).Level + 1
    If Level < 0 Or Level > Deepest Then Err.Raise 5, "CalcFormsExtra", "Could not add the item. Invalid level"
    If mCount > UBound(mRows) Then ReDim Preserve mRows(0 To mCount * 2 - 1)
    mRows(mCount) = Fresh
    With mRows(mCount)
        .Text = Text
        .Level = Level
        .Detail = Detail
    End With
    If mCount > 0 And Level = Deepest Then mRows(mCount - 1).HasRows = True
    AddItem = mCount
    mCount = mCount + 1
    mPlain = mCount
    Changed
End Function

' Adds many rows at once, however many there are. Each line is one: its text, then if need be a tab and the Detail,
' then a tab and letters: d for a row that is off, c for a checked one, p for Checked = Null, m for a closed one
' whose rows are not in the list. Its arrow raises Expand, and the owner gives them then. Then a tab and the Level,
' which is 0 without one and at most one more than that of the row before.
Public Sub AddList(ByVal Lines As String)
    Dim I As Long, Above As Long
    If Len(Lines) = 0 Then Exit Sub
    For I = 0 To mLineCount - 1
        ReadLine mFirstLine + I
    Next I
    mLines = Split(Lines, vbLf)
    mFirstLine = mCount
    mLineCount = UBound(mLines) + 1
    mCount = mCount + mLineCount
    If mCount > UBound(mRows) + 1 Then ReDim Preserve mRows(0 To mCount - 1)
    Changed
    If LevelOf(mFirstLine) = 0 Then Exit Sub
    If mFirstLine > 0 Then
        If LevelOf(mFirstLine) = mRows(mFirstLine - 1).Level + 1 Then mRows(mFirstLine - 1).HasRows = True
    End If
    Above = ParentOf(mFirstLine)
    Do While Above >= 0
        If mRows(Above).Closed Then
            ReadTo mCount
            Exit Do
        End If
        Above = ParentOf(Above)
    Loop
End Sub

Private Sub ReadLine(ByVal Index As Long)
    Dim Cells() As String
    If Index < mFirstLine Or Index >= mFirstLine + mLineCount Then Exit Sub
    If mLines(Index - mFirstLine) = LINE_READ Then Exit Sub
    Cells = Split(mLines(Index - mFirstLine) & vbTab & vbTab & vbTab, vbTab)
    mLines(Index - mFirstLine) = LINE_READ
    With mRows(Index)
        .Text = Cells(0)
        .Detail = Cells(1)
        .Level = Val(Cells(3))
        .Off = InStr(Cells(2), "d") > 0
        If InStr(Cells(2), "p") > 0 Then
            .Checked = 2
        ElseIf InStr(Cells(2), "c") > 0 Then
            .Checked = 1
        End If
        .Closed = InStr(Cells(2), "m") > 0
        .HasRows = .Closed
        If Index + 1 < mCount And Not .Closed Then .HasRows = LevelOf(Index + 1) > .Level
    End With
End Sub

' Reads the rows up to here, so that a closed row can hide some of them.
Private Sub ReadTo(ByVal Count As Long)
    Do While mPlain < Count
        ReadLine mPlain
        mPlain = mPlain + 1
    Loop
End Sub

Private Function LevelOf(ByVal Index As Long) As Long
    Dim Cells() As String
    LevelOf = mRows(Index).Level
    If Index < mFirstLine Or Index >= mFirstLine + mLineCount Then Exit Function
    If mLines(Index - mFirstLine) = LINE_READ Then Exit Function
    Cells = Split(mLines(Index - mFirstLine), vbTab)
    If UBound(Cells) > 2 Then LevelOf = Val(Cells(3))
End Function

Private Sub Changed()
    mListed = False
    mCore.MarkDirty
End Sub

Private Sub CheckItem(ByVal Index As Long)
    If Index < 0 Or Index >= mCount Then Err.Raise 9
    ReadLine Index
End Sub

Public Property Get ItemCount() As Long
    ItemCount = mCount
End Property

Public Property Get ItemText(ByVal Index As Long) As String
    CheckItem Index
    ItemText = mRows(Index).Text
End Property
Public Property Let ItemText(ByVal Index As Long, ByVal Value As String)
    CheckItem Index
    mRows(Index).Text = Value
    mCore.MarkDirty
End Property

Public Property Get ItemDetail(ByVal Index As Long) As String
    CheckItem Index
    ItemDetail = mRows(Index).Detail
End Property
Public Property Let ItemDetail(ByVal Index As Long, ByVal Value As String)
    CheckItem Index
    mRows(Index).Detail = Value
    mCore.MarkDirty
End Property

Public Property Get ItemLevel(ByVal Index As Long) As Long
    CheckItem Index
    ItemLevel = mRows(Index).Level
End Property

' A row that is off can be marked, but not chosen or checked.
Public Property Get ItemEnabled(ByVal Index As Long) As Boolean
    CheckItem Index
    ItemEnabled = Not mRows(Index).Off
End Property
Public Property Let ItemEnabled(ByVal Index As Long, ByVal Value As Boolean)
    CheckItem Index
    mRows(Index).Off = Not Value
    mCore.MarkDirty
End Property

' Whether the rows below it show. Code can set it before there are any.
Public Property Get Expanded(ByVal Index As Long) As Boolean
    CheckItem Index
    Expanded = Not mRows(Index).Closed
End Property
Public Property Let Expanded(ByVal Index As Long, ByVal Value As Boolean)
    CheckItem Index
    If mRows(Index).Closed <> Value Then Exit Property
    If Not Value And mPlain < mCount Then
        If LastBelow(Index) > Index Then ReadTo LastBelow(Index) + 1
    End If
    mRows(Index).Closed = Not Value
    Changed
    If Value Or mIndex <= Index Or mIndex >= mCount Then Exit Property
    ' The mark does not stay on a row that is hidden now.
    If LastBelow(Index) >= mIndex Then MarkRow Index
End Property

Private Function LastBelow(ByVal Index As Long) As Long
    LastBelow = Index
    Do While LastBelow + 1 < mCount
        If LevelOf(LastBelow + 1) <= LevelOf(Index) Then Exit Do
        LastBelow = LastBelow + 1
    Loop
End Function

Private Function ParentOf(ByVal Index As Long) As Long
    ParentOf = -1
    If LevelOf(Index) = 0 Then Exit Function
    ParentOf = Index - 1
    Do While ParentOf >= 0
        If LevelOf(ParentOf) < LevelOf(Index) Then Exit Do
        ParentOf = ParentOf - 1
    Loop
End Function

Public Property Get CheckBoxes() As Boolean
    CheckBoxes = mCheckBoxes
End Property
Public Property Let CheckBoxes(ByVal Value As Boolean)
    mCheckBoxes = Value
    mCore.MarkDirty
End Property

' True, False, or Null where only some of the rows below are checked, as the Value of a CheckBox.
Public Property Get Checked(ByVal Index As Long) As Variant
    CheckItem Index
    Checked = Null
    If mRows(Index).Checked < 2 Then Checked = mRows(Index).Checked = 1
End Property
Public Property Let Checked(ByVal Index As Long, ByVal Value As Variant)
    CheckItem Index
    If IsNull(Value) Then
        mRows(Index).Checked = 2
    Else
        mRows(Index).Checked = IIf(CBool(Value), 1, 0)
    End If
    mCore.MarkDirty
End Property

' The marked row, -1 for none. Setting it opens the rows above it and brings it into view.
Public Property Get ListIndex() As Long
    ListIndex = mIndex
End Property
Public Property Let ListIndex(ByVal Value As Long)
    Dim Above As Long
    If Value < -1 Or Value >= mCount Then Err.Raise 380, "CalcFormsExtra", "Could not set the ListIndex property. Invalid property value"
    If Value >= 0 Then
        Above = ParentOf(Value)
        Do While Above >= 0
            Expanded(Above) = True
            Above = ParentOf(Above)
        Loop
    End If
    GoToRow Value
End Property

Public Property Get RowHeight() As Single
    RowHeight = mRowHeight
End Property
Public Property Let RowHeight(ByVal Value As Single)
    If Value <= 0 Then Err.Raise 380, "CalcFormsExtra", "Could not set the RowHeight property. Invalid property value"
    mRowHeight = Value
    mCore.MarkDirty
End Property

' The height that shows every row that is not hidden.
Public Property Get BestHeight() As Single
    ListRows
    BestHeight = mShownCount * mRowHeight + EDGE * 2
End Property

Private Sub ListRows()
    Dim I As Long, HiddenBelow As Long
    If mListed Then Exit Sub
    mListed = True
    ReDim mShown(0 To mPlain)
    ReDim mPlaces(0 To mPlain)
    mListedCount = 0
    HiddenBelow = -1 ' the level of the closed row whose rows are passed over
    For I = 0 To mPlain - 1
        If HiddenBelow >= 0 Then
            If mRows(I).Level <= HiddenBelow Then HiddenBelow = -1
        End If
        If HiddenBelow >= 0 Then
            mPlaces(I) = -1
        Else
            mPlaces(I) = mListedCount
            mShown(mListedCount) = I
            mListedCount = mListedCount + 1
            If mRows(I).Closed Then HiddenBelow = mRows(I).Level
        End If
    Next I
    mShownCount = mListedCount + mCount - mPlain
End Sub

' The row at a place among those that are not hidden.
Private Function RowOf(ByVal Place As Long) As Long
    If Place < mListedCount Then RowOf = mShown(Place) Else RowOf = mPlain + Place - mListedCount
End Function

Private Function PlaceOf(ByVal Index As Long) As Long
    PlaceOf = -1
    If Index < 0 Then Exit Function
    If Index < mPlain Then PlaceOf = mPlaces(Index) Else PlaceOf = mListedCount + Index - mPlain
End Function

' --- Scrolling ---
Private Sub PlaceBars()
    ListRows
    mBars.LineStep = mRowHeight
    mBars.Place mCore.Width - EDGE * 2, mCore.Height - EDGE * 2
    mBars.ContentHeight = mShownCount * mRowHeight
    mBars.MoveBy 0, 0
    If Not mSeek Or mIndex < 0 Then Exit Sub
    If mBars.AskView(0, PlaceOf(mIndex) * mRowHeight, 1, mRowHeight) Then mBars.MoveBy 0, mBars.PossibleY
End Sub

Public Property Get ScrollTop() As Single
    PlaceBars
    ScrollTop = mBars.Top
End Property
Public Property Let ScrollTop(ByVal Value As Single)
    PlaceBars
    If mBars.AskPosition(0, Value, 0) Then Follow
End Property

Private Sub Follow()
    mSeek = False
    mBars.MoveBy 0, mBars.PossibleY
    mCore.MarkDirty
End Sub

' --- Texts: only those of the rows in view are measured, just before they are drawn ---
Private Sub IOxDropDown_PrepareText(ByVal FormHeight As Single)
    Dim Texts As Collection, Place As Long, Last As Long
    PlaceBars
    mSeek = False
    mFirst = Int(mBars.Top / mRowHeight)
    Last = Int((mBars.Top + mBars.ViewHeight) / mRowHeight)
    If Last > mShownCount - 1 Then Last = mShownCount - 1
    Set Texts = New Collection
    Texts.Add ""
    For Place = mFirst To Last
        ReadLine RowOf(Place)
        Texts.Add mRows(RowOf(Place)).Text
        Texts.Add mRows(RowOf(Place)).Detail
    Next Place
    mPrepared = Last - mFirst + 1
    mCore.SetTextParts Texts
End Sub

Private Property Get IOxDropDown_DropDownOpen() As Boolean
End Property

Private Property Get IOxDropDown_ListNodeId() As Long
    IOxDropDown_ListNodeId = mCore.NodeId * 1000 + 910
End Property

Private Sub IOxDropDown_PaintList(ByVal Surface As OxSceneBuilder, ByVal FormWidth As Single, ByVal FormHeight As Single)
End Sub

Private Function IOxDropDown_ListHolds(ByVal X As Single, ByVal Y As Single) As Boolean
End Function

Private Sub IOxDropDown_CloseDropDown()
End Sub

' --- Painting ---
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, I As Long
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    Surface.FillRect X, Y, W, H, Face(), 255
    For I = 0 To mPrepared - 1
        PaintRow Surface, RowOf(mFirst + I), I * 2 + 1, X + EDGE, Y + EDGE + (mFirst + I) * mRowHeight - mBars.Top, mBars.ViewWidth
    Next I
    mBars.Paint Surface, X + EDGE, Y + EDGE
    Surface.StrokeRect X, Y, W, H, IIf(mFocused And mCore.FocusShown, OxThemeFocusAdornerColor(), OxThemeBorderColor()), 255, 0.75
    Surface.CloseNode
End Sub

Private Function Face() As Long
    Face = OxThemeFaceColor(oxControlTextBox, False, mCore.Enabled)
End Function

Private Sub PaintRow(ByVal Surface As OxSceneBuilder, ByVal Index As Long, ByVal Part As Long, _
        ByVal X As Single, ByVal Y As Single, ByVal W As Single)
    Dim Ink As Long, Pale As Long, At As Single, MidY As Single, Room As Single, DetailWide As Single
    With mRows(Index)
        Pale = OxThemeTextColor(oxControlLabel, False)
        Ink = IIf(.Off Or Not mCore.Enabled, Pale, OxThemeTextColor(oxControlLabel, True))
        If Index = mIndex Then
            If mFocused Then
                Surface.FillRect X, Y, W, mRowHeight, OxThemeSelectionBackColor(), 255
                If Not .Off Then Ink = OxThemeSelectionTextColor()
                Pale = Ink
            Else
                Surface.FillRect X, Y, W, mRowHeight, ExQuietColor(), 255
            End If
        End If
        MidY = Y + mRowHeight / 2
        At = X + .Level * INDENT
        If .HasRows Then
            If .Closed Then
                Surface.Polygon Ink, 255, At + 4.125, MidY - 3, At + 7.125, MidY, At + 4.125, MidY + 3
            Else
                Surface.Polygon Ink, 255, At + 2.625, MidY - 1.5, At + 8.625, MidY - 1.5, At + 5.625, MidY + 1.5
            End If
        End If
        At = At + ARROW_WIDTH
        If mCheckBoxes Then
            OxThemePaintListMark mCore, Surface, At, Y, CHECK_WIDTH, mRowHeight, 2, .Checked = 1
            If .Checked = 2 Then
                Surface.FillRect At + (CHECK_WIDTH - CHECK_SIDE) / 2 + 2.25, MidY - CHECK_SIDE / 2 + 2.25, _
                    CHECK_SIDE - 4.5, CHECK_SIDE - 4.5, OxThemeTextColor(oxControlLabel, mCore.Enabled And Not .Off), 255
            End If
            At = At + CHECK_WIDTH
        End If
        At = At + 1.5
        Room = X + W - 3 - At
        ' The row's own text comes first: the paler one shows where there is room for both.
        If Len(.Detail) > 0 Then DetailWide = mCore.TextPartWidth(Part + 1)
        If DetailWide > 0 And mCore.TextPartWidth(Part) + DETAIL_GAP + DetailWide <= Room Then
            PaintText Surface, Part + 1, At, Y, Room, "right", Pale
        End If
        PaintText Surface, Part, At, Y, Room, "left", Ink
    End With
End Sub

Private Sub PaintText(ByVal Surface As OxSceneBuilder, ByVal Part As Long, ByVal X As Single, ByVal Y As Single, _
        ByVal W As Single, ByVal Align As String, ByVal Ink As Long)
    Dim High As Single
    If W <= 0 Or Len(mCore.TextPartRunId(Part)) = 0 Then Exit Sub
    High = mCore.TextPartHeight(Part)
    Surface.DrawText X, Y + (mRowHeight - High) / 2, W, High, mCore.TextPartRunId(Part), Align, False, True, Ink, 255, False, False
End Sub

' --- The mouse ---
Private Function RowAt(ByVal X As Single, ByVal Y As Single) As Long
    Dim Place As Long
    RowAt = -1
    X = X - EDGE
    Y = Y - EDGE
    PlaceBars
    If X < 0 Or Y < 0 Or X >= mBars.ViewWidth Or Y >= mBars.ViewHeight Then Exit Function
    Place = Int((Y + mBars.Top) / mRowHeight)
    If Place >= mShownCount Then Exit Function
    RowAt = RowOf(Place)
    ReadLine RowAt
End Function

Private Function OnArrow(ByVal Index As Long, ByVal X As Single) As Boolean
    X = X - EDGE - mRows(Index).Level * INDENT
    OnArrow = mRows(Index).HasRows And X >= 0 And X < ARROW_WIDTH
End Function

Private Function OnCheck(ByVal Index As Long, ByVal X As Single) As Boolean
    X = X - EDGE - mRows(Index).Level * INDENT - ARROW_WIDTH
    OnCheck = mCheckBoxes And X >= 0 And X < CHECK_WIDTH
End Function

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Index As Long
    If Button <> 1 Then Exit Sub
    PlaceBars
    mPressed = -1
    mBarPress = mBars.Holds(X - EDGE, Y - EDGE)
    If mBarPress Then
        If mBars.AskPress(X - EDGE, Y - EDGE) Then Follow
        Exit Sub
    End If
    Index = RowAt(X, Y)
    If Index < 0 Then Exit Sub
    If OnArrow(Index, X) Then
        Toggle Index
    ElseIf OnCheck(Index, X) Then
        GoToRow Index
        ToggleCheck Index
    Else
        GoToRow Index
        mPressed = Index
    End If
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mBars.Dragging Then
        If mBars.AskDrag(X - EDGE, Y - EDGE) Then Follow
    End If
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Index As Long
    If Button <> 1 Then Exit Sub
    Index = mPressed
    mPressed = -1
    If mBarPress Then
        mBarPress = False
        mBars.Release
    ElseIf Index >= 0 And Index = RowAt(X, Y) Then
        Choose Index
    End If
End Sub

' The second press of a double click: on an arrow or a check box it is one more click.
Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Index As Long
    IOxControl_OnMouseDown 1, 0, X, Y
    Index = mPressed
    mPressed = -1
    If Index < 0 Then Exit Function
    ReadLine Index
    If Not mRows(Index).Off Then RaiseEvent DblClick(Index)
End Function

Private Property Get IOxRepeat_RepeatDelay() As Long
    If mBarPress Then IOxRepeat_RepeatDelay = mBars.RepeatDelay
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If mBars.AskRepeat(X - EDGE, Y - EDGE) Then Follow
End Sub

' --- The keys ---
Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    IOxControl_OnKeyDown = Key.Value
    If mCount = 0 Then Exit Function
    PlaceBars
    ReadLine mIndex
    Select Case Key.Value
        Case KEY_UP: GoToPlace PlaceOf(mIndex) - 1
        Case KEY_DOWN: GoToPlace PlaceOf(mIndex) + 1
        Case KEY_HOME: GoToPlace 0
        Case KEY_END: GoToPlace mShownCount - 1
        Case KEY_PAGE_UP: GoToPlace PlaceOf(mIndex) - PageRows()
        Case KEY_PAGE_DOWN: GoToPlace PlaceOf(mIndex) + PageRows()
        Case KEY_LEFT
            If mIndex < 0 Then Exit Function
            If mRows(mIndex).HasRows And Not mRows(mIndex).Closed Then
                Toggle mIndex
            ElseIf ParentOf(mIndex) >= 0 Then
                GoToRow ParentOf(mIndex)
            End If
        Case KEY_RIGHT
            If mIndex < 0 Then Exit Function
            If Not mRows(mIndex).HasRows Then Exit Function
            If mRows(mIndex).Closed Then
                Toggle mIndex
            ElseIf LastBelow(mIndex) > mIndex Then
                GoToRow mIndex + 1
            End If
        Case KEY_ENTER
            If mIndex < 0 Then Exit Function
            mCore.TookKey = True
            Choose mIndex
        Case KEY_SPACE
            If mCheckBoxes And mIndex >= 0 Then ToggleCheck mIndex
    End Select
End Function

Private Function PageRows() As Long
    PageRows = Int(mBars.ViewHeight / mRowHeight) - 1
    If PageRows < 1 Then PageRows = 1
End Function

Private Sub GoToPlace(ByVal Place As Long)
    If Place > mShownCount - 1 Then Place = mShownCount - 1
    If Place < 0 Then Place = 0
    GoToRow RowOf(Place)
End Sub

' A letter goes to the next row in view whose text begins with it.
Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
    Dim I As Long, Place As Long
    If Len(Text) <> 1 Or Text <= " " Or mCount = 0 Then Exit Sub
    ListRows
    Place = PlaceOf(mIndex)
    For I = 1 To mShownCount
        Place = Place + 1
        If Place >= mShownCount Then Place = 0
        If StrComp(FirstLetter(RowOf(Place)), Text, vbTextCompare) = 0 Then
            GoToRow RowOf(Place)
            Exit Sub
        End If
    Next I
End Sub

Private Function FirstLetter(ByVal Index As Long) As String
    FirstLetter = Left$(mRows(Index).Text, 1)
    If Len(FirstLetter) > 0 Or Index < mFirstLine Or Index >= mFirstLine + mLineCount Then Exit Function
    FirstLetter = Left$(mLines(Index - mFirstLine), 1)
End Function

' --- What rows do ---
Private Sub GoToRow(ByVal Index As Long)
    MarkRow Index
    mSeek = True
End Sub

Private Sub MarkRow(ByVal Index As Long)
    mCore.MarkDirty
    If Index = mIndex Then Exit Sub
    mIndex = Index
    RaiseEvent Change
End Sub

Private Sub Toggle(ByVal Index As Long)
    Dim Opened As Boolean
    Opened = mRows(Index).Closed
    Expanded(Index) = Opened
    RaiseEvent Expand(Index, Opened)
End Sub

Private Sub ToggleCheck(ByVal Index As Long)
    ReadLine Index
    If mRows(Index).Off Or mCore.Locked Then Exit Sub
    mRows(Index).Checked = IIf(mRows(Index).Checked = 1, 0, 1)
    mCore.MarkDirty
    RaiseEvent Check(Index, mRows(Index).Checked = 1)
End Sub

Private Sub Choose(ByVal Index As Long)
    ReadLine Index
    If Not mRows(Index).Off Then RaiseEvent Click(Index)
End Sub

Private Property Get IOxControl_AccessibilityValue() As String
    If mIndex >= 0 Then IOxControl_AccessibilityValue = ItemText(mIndex)
End Property

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyUp(Key, Shift)
    IOxControl_OnKeyUp = Key.Value
End Function

Private Sub IOxControl_OnEnter()
    mFocused = True
    mCore.MarkDirty
    RaiseEvent Enter
End Sub

Private Function IOxControl_OnExit() As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent [Exit](Cancel)
    IOxControl_OnExit = Cancel.Value
    If Cancel.Value Then Exit Function
    mFocused = False
    mCore.MarkDirty
End Function

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "tree"
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "value"
End Property

' --- What this control has no use for ---
Private Property Get IOxControl_HasChildren() As Boolean
End Property

Private Property Get IOxControl_Children() As Controls
End Property

Private Sub IOxControl_OnClick()
End Sub

Private Property Get IOxControl_SupportsClick() As Boolean
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
End Property

Private Function IOxControl_OnBeforeUpdate() As Boolean
End Function

Private Property Get IOxControl_IsDefault() As Boolean
End Property

Private Property Get IOxControl_IsCancel() As Boolean
End Property

Private Property Get IOxControl_AcceleratorKey() As String
End Property

Private Function IOxControl_TryKeyboardActivate(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal HasDefaultButton As Boolean) As Boolean
End Function

Private Function IOxControl_OnPaste(ByVal Text As String, ByVal Action As Integer, ByVal Shift As Integer) As Boolean
End Function

Private Function IOxControl_OnCopy() As String
End Function

Private Function IOxControl_OnCut() As String
End Function

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    ListRows
    IOxControl_AccessibilityRowCount = mShownCount
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
End Property

Private Property Get IOxControl_IsDirty() As Boolean
End Property

Private Sub IOxControl_OnAfterUpdate()
End Sub

' --- Properties that every control has ---
Public Property Get Name() As String
    Name = mCore.Name
End Property

Public Property Get Left() As Single
    Left = mCore.Left
End Property
Public Property Let Left(ByVal Value As Single)
    mCore.Left = mCore.Twips(Value)
End Property

Public Property Get Top() As Single
    Top = mCore.Top
End Property
Public Property Let Top(ByVal Value As Single)
    mCore.Top = mCore.Twips(Value)
End Property

Public Property Get Width() As Single
    Width = mCore.Width
End Property
Public Property Let Width(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcFormsExtra", "Could not set the Width property. Invalid property value"
    mCore.Width = mCore.Twips(Value)
End Property

Public Property Get Height() As Single
    Height = mCore.Height
End Property
Public Property Let Height(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcFormsExtra", "Could not set the Height property. Invalid property value"
    mCore.Height = mCore.Twips(Value)
End Property

Public Property Get Visible() As Boolean
    Visible = mCore.Visible
End Property
Public Property Let Visible(ByVal Value As Boolean)
    mCore.Visible = Value
End Property

Public Property Get Enabled() As Boolean
    Enabled = mCore.Enabled
End Property
Public Property Let Enabled(ByVal Value As Boolean)
    mCore.Enabled = Value
End Property

Public Property Get Font() As Font
    Set Font = mCore.FontObject
End Property

Public Property Get ControlTipText() As String
    ControlTipText = mCore.ControlTipText
End Property
Public Property Let ControlTipText(ByVal Value As String)
    mCore.ControlTipText = Value
End Property

Public Property Get TabStop() As Boolean
    TabStop = mCore.TabStop
End Property
Public Property Let TabStop(ByVal Value As Boolean)
    mCore.TabStop = Value
End Property
