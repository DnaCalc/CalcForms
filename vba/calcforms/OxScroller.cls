Option Explicit

' The scroll bars and the scroll position of a UserForm, a Frame, a Page or a TextBox. The owner gives the size
' of its client area, asks where a press goes and paints; a change of the position goes through the
' owner's Scroll event, so the scroller only says what is asked for.

' As thick as the system's scroll bar at 96 dpi, 17 pixels.
Private Const BAR As Single = 12.75
Private Const LEAST_THUMB As Single = 8
' Milliseconds between two steps of a held arrow, as the Delay of a ScrollBar is unless code sets it.
Private Const REPEAT_EVERY As Long = 50

Private mBars As Long
Private mKeep As Long
Private mLineStep As Single
Private mSide As Long
Private mContentWidth As Single
Private mContentHeight As Single
Private mLeft As Single
Private mTop As Single
Private mWidth As Single
Private mHeight As Single

' The drag of a thumb: 1 along the horizontal bar, 2 along the vertical one, and how far from the
' thumb's start the press was.
Private mDrag As Long
Private mGrip As Single
' The action of an arrow or a part of the track that is held, and whether its bar is the horizontal one.
Private mHeld As Long
Private mAcross As Boolean

Private mActionX As Long
Private mActionY As Long
Private mRequestX As Single
Private mRequestY As Single

Private Sub Class_Initialize()
    mKeep = 3
    mLineStep = 6
End Sub

Public Property Get Bars() As Long
    Bars = mBars
End Property
Public Property Let Bars(ByVal Value As Long)
    CheckRange Value, 3, "ScrollBars"
    mBars = Value
End Property

Public Property Get Keep() As Long
    Keep = mKeep
End Property
Public Property Let Keep(ByVal Value As Long)
    CheckRange Value, 3, "KeepScrollBarsVisible"
    mKeep = Value
End Property

' 1 when the vertical bar stands at the left.
Public Property Get Side() As Long
    Side = mSide
End Property
Public Property Let Side(ByVal Value As Long)
    CheckRange Value, 1, "VerticalScrollBarSide"
    mSide = Value
End Property

Private Sub CheckRange(ByVal Value As Long, ByVal Last As Long, ByVal Name As String)
    If Value < 0 Or Value > Last Then Err.Raise 380, "CalcForms", "Could not set the " & Name & " property. Invalid property value."
End Sub

Public Property Get ContentWidth() As Single
    ContentWidth = mContentWidth
End Property
Public Property Let ContentWidth(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the ScrollWidth property. Invalid property value."
    mContentWidth = Value
End Property

Public Property Get ContentHeight() As Single
    ContentHeight = mContentHeight
End Property
Public Property Let ContentHeight(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the ScrollHeight property. Invalid property value."
    mContentHeight = Value
End Property

Public Property Get Left() As Single
    Left = mLeft
End Property

Public Property Get Top() As Single
    Top = mTop
End Property

' The owner's client area, bars included.
Public Sub Place(ByVal Width As Single, ByVal Height As Single)
    mWidth = Width
    mHeight = Height
End Sub

' How far an arrow of a bar moves.
Public Property Let LineStep(ByVal Value As Single)
    mLineStep = Value
End Property

' A bar that is shown only where it is needed can be needed because the other one takes its room.
Public Property Get ShowsHorizontal() As Boolean
    ShowsHorizontal = Needed(1, mContentWidth, mWidth) Or _
        Needed(2, mContentHeight, mHeight) And Needed(1, mContentWidth, mWidth - BAR)
End Property

Public Property Get ShowsVertical() As Boolean
    ShowsVertical = Needed(2, mContentHeight, mHeight) Or _
        Needed(1, mContentWidth, mWidth) And Needed(2, mContentHeight, mHeight - BAR)
End Property

Private Function Needed(ByVal Direction As Long, ByVal Content As Single, ByVal Room As Single) As Boolean
    Needed = (mBars And Direction) <> 0 And ((mKeep And Direction) <> 0 Or Content > Room)
End Function

' What the bars take of the client area on each side.
Public Property Get LeftMargin() As Single
    If mSide = 1 And ShowsVertical Then LeftMargin = BAR
End Property

Public Property Get RightMargin() As Single
    If mSide = 0 And ShowsVertical Then RightMargin = BAR
End Property

Public Property Get BottomMargin() As Single
    If ShowsHorizontal Then BottomMargin = BAR
End Property

Public Property Get ViewWidth() As Single
    ViewWidth = mWidth - LeftMargin - RightMargin
    If ViewWidth < 1 Then ViewWidth = 1
End Property

Public Property Get ViewHeight() As Single
    ViewHeight = mHeight - BottomMargin
    If ViewHeight < 1 Then ViewHeight = 1
End Property

' --- What is asked for ---
Public Property Get ActionX() As Long
    ActionX = mActionX
End Property
Public Property Get ActionY() As Long
    ActionY = mActionY
End Property
Public Property Get RequestX() As Single
    RequestX = mRequestX
End Property
Public Property Get RequestY() As Single
    RequestY = mRequestY
End Property

' Each of these says whether the position is to change.
Public Function AskPosition(ByVal NewLeft As Single, ByVal NewTop As Single, ByVal Action As Long) As Boolean
    mRequestX = Held(NewLeft, mContentWidth - ViewWidth) - mLeft
    mRequestY = Held(NewTop, mContentHeight - ViewHeight) - mTop
    mActionX = 0
    mActionY = 0
    If mRequestX <> 0 Then mActionX = Action
    If mRequestY <> 0 Then mActionY = Action
    AskPosition = (mRequestX <> 0 Or mRequestY <> 0)
End Function

' The actions of the Scroll method and of the bars, by the numbers of fmScrollAction. As in Excel, the
' whole step is asked for, also where less of it is left, and nothing at all at the end.
Public Function AskAction(ByVal AcrossAction As Long, ByVal DownAction As Long) As Boolean
    mActionX = AcrossAction
    mActionY = DownAction
    mRequestX = StepOf(mLeft, AcrossAction, ViewWidth, mContentWidth)
    mRequestY = StepOf(mTop, DownAction, ViewHeight, mContentHeight)
    AskAction = (mRequestX <> 0 Or mRequestY <> 0)
End Function

' What the request can move.
Public Property Get PossibleX() As Single
    PossibleX = Held(mLeft + mRequestX, mContentWidth - ViewWidth) - mLeft
End Property
Public Property Get PossibleY() As Single
    PossibleY = Held(mTop + mRequestY, mContentHeight - ViewHeight) - mTop
End Property

' So far that the rectangle, in the owner's scrolled coordinates, is in view: its start wins.
Public Function AskView(ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single) As Boolean
    AskView = AskPosition(ToSee(mLeft, ViewWidth, X, W), ToSee(mTop, ViewHeight, Y, H), 10)
End Function

Private Function ToSee(ByVal Position As Single, ByVal View As Single, ByVal Start As Single, ByVal Size As Single) As Single
    ToSee = Position
    If Start + Size > ToSee + View Then ToSee = Start + Size - View
    If Start < ToSee Then ToSee = Start
End Function

Private Function StepOf(ByVal Position As Single, ByVal Action As Long, ByVal View As Single, ByVal Content As Single) As Single
    Select Case Action
        Case 1: StepOf = -mLineStep
        Case 2: StepOf = mLineStep
        Case 3: StepOf = -View * 0.75
        Case 4: StepOf = View * 0.75
        Case 5: StepOf = -Position
        Case 6: StepOf = Held(Content, Content - View) - Position
    End Select
End Function

Private Function Held(ByVal Value As Single, ByVal Last As Single) As Single
    If Value > Last Then Value = Last
    If Value < 0 Then Value = 0
    Held = Value
End Function

Public Sub MoveBy(ByVal Across As Single, ByVal Down As Single)
    mLeft = Held(mLeft + Across, mContentWidth - ViewWidth)
    mTop = Held(mTop + Down, mContentHeight - ViewHeight)
End Sub

' --- The mouse, in the client area ---
Public Function Holds(ByVal X As Single, ByVal Y As Single) As Boolean
    If X < 0 Or Y < 0 Or X >= mWidth Or Y >= mHeight Then Exit Function
    Holds = X < LeftMargin Or X >= mWidth - RightMargin Or Y >= mHeight - BottomMargin
End Function

Public Property Get Dragging() As Boolean
    Dragging = (mDrag <> 0)
End Property

' A press on a bar.
Public Function AskPress(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Grip As Single
    mDrag = 0
    mHeld = ActionAt(X, Y, mAcross, Grip)
    If mHeld = 7 Then
        mDrag = IIf(mAcross, 1, 2)
        mGrip = Grip
        mHeld = 0
    End If
    AskPress = AskHeld()
End Function

' The press on an arrow or on the track goes on, until the thumb is under the pointer.
Public Function AskRepeat(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Across As Boolean, Grip As Single
    If mHeld = 0 Or Not Holds(X, Y) Then Exit Function
    If ActionAt(X, Y, Across, Grip) = mHeld And Across = mAcross Then AskRepeat = AskHeld()
End Function

Public Property Get RepeatDelay() As Long
    If mHeld <> 0 Then RepeatDelay = REPEAT_EVERY
End Property

Private Function AskHeld() As Boolean
    If mHeld = 0 Then Exit Function
    If mAcross Then AskHeld = AskAction(mHeld, 0) Else AskHeld = AskAction(0, mHeld)
End Function

' What a press there asks for, by the numbers of fmScrollAction: 7 is the thumb, held Grip from its start.
Private Function ActionAt(ByVal X As Single, ByVal Y As Single, ByRef Across As Boolean, ByRef Grip As Single) As Long
    Dim At As Single, Length As Single, Button As Single, Start As Single, Size As Single
    Across = ShowsHorizontal And Y >= mHeight - BottomMargin
    If Across Then
        If X < LeftMargin Or X >= LeftMargin + ViewWidth Then Exit Function
        At = X - LeftMargin
        Length = ViewWidth
        ThumbOf Length, mLeft, mContentWidth, Button, Start, Size
    ElseIf ShowsVertical Then
        At = Y
        Length = ViewHeight
        ThumbOf Length, mTop, mContentHeight, Button, Start, Size
    Else
        Exit Function
    End If
    If At < Button Then
        ActionAt = 1
    ElseIf At >= Length - Button Then
        ActionAt = 2
    ElseIf Size <= 0 Then
        ActionAt = 0
    ElseIf At < Start Then
        ActionAt = 3
    ElseIf At >= Start + Size Then
        ActionAt = 4
    Else
        ActionAt = 7
        Grip = At - Start
    End If
End Function

Public Function AskDrag(ByVal X As Single, ByVal Y As Single) As Boolean
    If mDrag = 1 Then
        AskDrag = AskPosition(DraggedTo(X - LeftMargin, ViewWidth, mContentWidth), mTop, 7)
    ElseIf mDrag = 2 Then
        AskDrag = AskPosition(mLeft, DraggedTo(Y, ViewHeight, mContentHeight), 7)
    End If
End Function

Private Function DraggedTo(ByVal At As Single, ByVal Length As Single, ByVal Content As Single) As Single
    Dim Button As Single, Start As Single, Size As Single, Free As Single
    ThumbOf Length, 0, Content, Button, Start, Size
    Free = Length - Button * 2 - Size
    If Free > 0 Then DraggedTo = (At - mGrip - Button) / Free * (Content - Length)
End Function

Public Sub Release()
    mDrag = 0
    mHeld = 0
End Sub

' The length of a bar's buttons, and its thumb: as long as the part of the content that is in view.
' There is no thumb where everything is in view.
Private Sub ThumbOf(ByVal Length As Single, ByVal Position As Single, ByVal Content As Single, _
        ByRef Button As Single, ByRef Start As Single, ByRef Size As Single)
    Dim Track As Single
    Button = BAR
    If Button > Length / 2 Then Button = Length / 2
    Start = Button
    Size = 0
    Track = Length - Button * 2
    If Content <= Length Or Track < LEAST_THUMB Then Exit Sub
    Size = Track * Length / Content
    If Size < LEAST_THUMB Then Size = LEAST_THUMB
    Start = Button + (Track - Size) * Position / (Content - Length)
End Sub

' --- Painting ---
Public Sub Paint(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single)
    If ShowsHorizontal Then
        PaintBar Surface, X + LeftMargin, Y + mHeight - BAR, ViewWidth, False, mLeft, mContentWidth
        If ShowsVertical Then
            Surface.FillRect X + IIf(mSide = 1, 0, mWidth - BAR), Y + mHeight - BAR, BAR, BAR, _
                OxThemeFaceColor(oxControlScrollBar, False, True), 255
        End If
    End If
    If ShowsVertical Then
        PaintBar Surface, X + IIf(mSide = 1, 0, mWidth - BAR), Y, ViewHeight, True, mTop, mContentHeight
    End If
End Sub

Private Sub PaintBar(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal Length As Single, _
        ByVal Vertical As Boolean, ByVal Position As Single, ByVal Content As Single)
    Dim Button As Single, Start As Single, Size As Single
    ThumbOf Length, Position, Content, Button, Start, Size
    If Vertical Then
        Surface.FillRect X, Y, BAR, Length, OxThemeTrackColor(), 255
    Else
        Surface.FillRect X, Y, Length, BAR, OxThemeTrackColor(), 255
    End If
    PaintPart Surface, X, Y, 0, Button, Vertical, False
    PaintPart Surface, X, Y, Length - Button, Button, Vertical, False
    PaintArrow Surface, X, Y, Button / 2, -1, Vertical, Size > 0
    PaintArrow Surface, X, Y, Length - Button / 2, 1, Vertical, Size > 0
    If Size > 0 Then PaintPart Surface, X, Y, Start, Size, Vertical, True
End Sub

Private Sub PaintPart(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, _
        ByVal Offset As Single, ByVal Length As Single, ByVal Vertical As Boolean, ByVal IsThumb As Boolean)
    Dim W As Single, H As Single
    W = BAR
    H = BAR
    If Vertical Then
        Y = Y + Offset
        H = Length
    Else
        X = X + Offset
        W = Length
    End If
    Surface.FillRect X, Y, W, H, OxThemeFaceColor(oxControlScrollBar, False, True), 255
    OxThemePaintBarPart Surface, X, Y, W, H, IsThumb, False
End Sub

Private Sub PaintArrow(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, _
        ByVal Offset As Single, ByVal Direction As Long, ByVal Vertical As Boolean, ByVal Usable As Boolean)
    Dim Color As Long
    Color = OxThemeTextColor(oxControlScrollBar, Usable)
    If Vertical Then
        X = X + BAR / 2
        Y = Y + Offset
        Surface.Polygon Color, 255, X, Y + 2 * Direction, X - 3, Y - 1.5 * Direction, X + 3, Y - 1.5 * Direction
    Else
        X = X + Offset
        Y = Y + BAR / 2
        Surface.Polygon Color, 255, X + 2 * Direction, Y, X - 1.5 * Direction, Y - 3, X - 1.5 * Direction, Y + 3
    End If
End Sub
