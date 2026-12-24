Option Explicit
Implements IOxControl
Implements IOxRepeat

' The tabs of a workbook's sheets, side by side, with a button for a new one after the last. Tabs that
' don't fit scroll, with two arrows at the left. The owner answers the events: the control itself never
' changes the active tab, the selected group or the order.
'
' Tabs have numbers from 0. A tab that is being dragged is known by its key, so the owner may fill the
' control anew while the button is down.

Public Enum exTabPlace
    exTabNone = -1 ' the empty place beside the tabs
    exTabArrows = -2
    exTabNew = -3
End Enum

' At the press of the left button, or Enter or Space.
Public Event Click(ByVal Index As Long, ByVal Shift As Integer)
Public Event DblClick(ByVal Index As Long)
' Index: a tab or an exTabPlace. X and Y are points from the control's corner.
Public Event RightClick(ByVal Index As Long, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event AddNew(ByVal Shift As Integer)
' The tab was dropped before tab Before, which is TabCount for the end. Copies: Ctrl was down.
Public Event Move(ByVal Index As Long, ByVal Before As Long, ByVal Copies As Boolean)
' The tabs lie elsewhere now, after scrolling: what the owner has put over one follows.
Public Event Scroll()
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event Enter()
Public Event [Exit](ByVal Cancel As ReturnBoolean)

Private Const KEY_ENTER As Integer = 13
Private Const KEY_ESCAPE As Integer = 27
Private Const KEY_SPACE As Integer = 32
Private Const KEY_END As Integer = 35
Private Const KEY_HOME As Integer = 36
Private Const KEY_LEFT As Integer = 37
Private Const KEY_RIGHT As Integer = 39
Private Const KEY_MENU As Integer = 93
Private Const KEY_F10 As Integer = 121

Private Const PAD As Single = 9 ' at both sides of a caption
Private Const GAP As Single = 3 ' before a mark
Private Const LEAST As Single = 27
Private Const ARROW_WIDE As Single = 13.5
Private Const NEW_WIDE As Single = 19.5
Private Const DRAG_FROM As Single = 3
Private Const DRAG_STEP As Single = 18
Private Const REPEAT_EVERY As Long = 50

Private Type SheetTab
    Key As String
    Caption As String
    Color As Long ' -1 for none
    LightText As Boolean
    Selected As Boolean
    InSpan As Boolean
    Off As Boolean
    Vacant As Boolean
    Tip As String
    TextPart As Long
    FirstMark As Long ' its marks follow each other, 0 for none
    X As Single ' from the first tab
    Wide As Single
End Type

Private Type TabMark
    TextPart As Long
    Color As Long
    NextMark As Long
End Type

Private mCore As OxControlCore
Private mTabs() As SheetTab
Private mCount As Long
Private mMarks() As TabMark
Private mMarkCount As Long
Private mTexts As Collection
Private mActive As Long
Private mShowNew As Boolean
Private mCanAdd As Boolean
Private mCanMove As Boolean
Private mScroll As Single
Private mTotal As Single ' the width of all tabs
Private mSeek As Long ' the tab to bring into view at the next drawing, -1 for none
Private mMarked As Long ' where the keys are
Private mFocused As Boolean
Private mHot As Long ' what the pointer is over: a tab or an exTabPlace
Private mHeld As Long ' the arrow that is held, -1 or 1
Private mDragKey As String
Private mPressed As Boolean
Private mPressX As Single
Private mDragging As Boolean
Private mBefore As Long
Private mCopies As Boolean

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    mCore.TracksPointer = True
    mShowNew = True
    mCanAdd = True
    mCanMove = True
    Clear
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' --- The tabs ---
' The tabs stay scrolled as they were, as far as the new ones reach.
Public Sub Clear()
    mCount = 0
    ReDim mTabs(0 To 15)
    mMarkCount = 1
    ReDim mMarks(0 To 15)
    Set mTexts = New Collection
    mTexts.Add ""
    mTexts.Add "+"
    mCore.SetTextParts mTexts
    mActive = -1
    mSeek = -1
    mMarked = -1
    mHot = exTabNone
    mCore.MarkDirty
End Sub

' Color: the tab's own color, -1 for none. Gives the tab's number.
Public Function AddTab(ByVal Key As String, ByVal Caption As String, Optional ByVal Color As Long = -1) As Long
    Dim Fresh As SheetTab
    If mCount > UBound(mTabs) Then ReDim Preserve mTabs(0 To mCount * 2 - 1)
    mTabs(mCount) = Fresh
    With mTabs(mCount)
        .Key = Key
        .Caption = Caption
        .Color = Color
        .TextPart = AddText(Caption)
    End With
    AddTab = mCount
    mCount = mCount + 1
    mCore.MarkDirty
End Function

' A short text in a color of its own behind the caption, such as a number in a circle.
Public Sub AddMark(ByVal Index As Long, ByVal Text As String, ByVal Color As Long)
    Dim At As Long
    CheckTab Index
    If mMarkCount > UBound(mMarks) Then ReDim Preserve mMarks(0 To mMarkCount * 2 - 1)
    mMarks(mMarkCount).TextPart = AddText(Text)
    mMarks(mMarkCount).Color = Color
    mMarks(mMarkCount).NextMark = 0
    If mTabs(Index).FirstMark = 0 Then
        mTabs(Index).FirstMark = mMarkCount
    Else
        At = mTabs(Index).FirstMark
        Do While mMarks(At).NextMark > 0
            At = mMarks(At).NextMark
        Loop
        mMarks(At).NextMark = mMarkCount
    End If
    mMarkCount = mMarkCount + 1
    mCore.MarkDirty
End Sub

Public Sub ClearMarks(ByVal Index As Long)
    CheckTab Index
    mTabs(Index).FirstMark = 0
    mCore.MarkDirty
End Sub

Private Function AddText(ByVal Text As String) As Long
    mTexts.Add Text
    AddText = mTexts.Count - 1
    mCore.SetTextParts mTexts
End Function

Private Sub CheckTab(ByVal Index As Long)
    If Index < 0 Or Index >= mCount Then Err.Raise 9
End Sub

Public Property Get TabCount() As Long
    TabCount = mCount
End Property

Public Property Get TabKey(ByVal Index As Long) As String
    CheckTab Index
    TabKey = mTabs(Index).Key
End Property

Public Property Get TabCaption(ByVal Index As Long) As String
    CheckTab Index
    TabCaption = mTabs(Index).Caption
End Property
Public Property Let TabCaption(ByVal Index As Long, ByVal Value As String)
    CheckTab Index
    If Value = mTabs(Index).Caption Then Exit Property
    mTabs(Index).Caption = Value
    mTabs(Index).TextPart = AddText(Value)
    mCore.MarkDirty
End Property

Public Property Get TabColor(ByVal Index As Long) As Long
    CheckTab Index
    TabColor = mTabs(Index).Color
End Property
Public Property Let TabColor(ByVal Index As Long, ByVal Value As Long)
    CheckTab Index
    mTabs(Index).Color = Value
    mCore.MarkDirty
End Property

' A caption on the tab's own color is light instead of dark.
Public Property Get TabLightText(ByVal Index As Long) As Boolean
    CheckTab Index
    TabLightText = mTabs(Index).LightText
End Property
Public Property Let TabLightText(ByVal Index As Long, ByVal Value As Boolean)
    CheckTab Index
    mTabs(Index).LightText = Value
    mCore.MarkDirty
End Property

' The tab belongs to the group of selected sheets.
Public Property Get TabSelected(ByVal Index As Long) As Boolean
    CheckTab Index
    TabSelected = mTabs(Index).Selected
End Property
Public Property Let TabSelected(ByVal Index As Long, ByVal Value As Boolean)
    CheckTab Index
    mTabs(Index).Selected = Value
    mCore.MarkDirty
End Property

' The tab belongs to the sheets of a reference that is being picked, as in Jan:Mar!A1.
Public Property Get TabInSpan(ByVal Index As Long) As Boolean
    CheckTab Index
    TabInSpan = mTabs(Index).InSpan
End Property
Public Property Let TabInSpan(ByVal Index As Long, ByVal Value As Boolean)
    CheckTab Index
    mTabs(Index).InSpan = Value
    mCore.MarkDirty
End Property

' A tab that is off is pale, and only its right click counts.
Public Property Get TabEnabled(ByVal Index As Long) As Boolean
    CheckTab Index
    TabEnabled = Not mTabs(Index).Off
End Property
Public Property Let TabEnabled(ByVal Index As Long, ByVal Value As Boolean)
    CheckTab Index
    mTabs(Index).Off = Not Value
    mCore.MarkDirty
End Property

' The tab keeps its place without its texts, while the owner has a field for its name there.
Public Property Get TabVacant(ByVal Index As Long) As Boolean
    CheckTab Index
    TabVacant = mTabs(Index).Vacant
End Property
Public Property Let TabVacant(ByVal Index As Long, ByVal Value As Boolean)
    CheckTab Index
    mTabs(Index).Vacant = Value
    mCore.MarkDirty
End Property

Public Property Get TabTip(ByVal Index As Long) As String
    CheckTab Index
    TabTip = mTabs(Index).Tip
End Property
Public Property Let TabTip(ByVal Index As Long, ByVal Value As String)
    CheckTab Index
    mTabs(Index).Tip = Value
End Property

' The active tab, -1 for none.
Public Property Get Active() As Long
    Active = mActive
End Property
Public Property Let Active(ByVal Value As Long)
    If Value <> -1 Then CheckTab Value
    mActive = Value
    mMarked = Value
    mCore.MarkDirty
End Property

' The button for a new tab.
Public Property Get ShowNew() As Boolean
    ShowNew = mShowNew
End Property
Public Property Let ShowNew(ByVal Value As Boolean)
    mShowNew = Value
    mCore.MarkDirty
End Property

Public Property Get NewEnabled() As Boolean
    NewEnabled = mCanAdd
End Property
Public Property Let NewEnabled(ByVal Value As Boolean)
    mCanAdd = Value
    mCore.MarkDirty
End Property

' Whether tabs can be dragged to another place.
Public Property Get CanMove() As Boolean
    CanMove = mCanMove
End Property
Public Property Let CanMove(ByVal Value As Boolean)
    mCanMove = Value
    If Not Value Then StopDrag
End Property

' --- Where they lie ---
' The widths follow from the texts, which a form measures when it draws. So these places count once the
' form has been drawn.
Private Sub LayOut()
    Dim I As Long, X As Single, Wide As Single, Mark As Long
    For I = 0 To mCount - 1
        With mTabs(I)
            Wide = PAD * 2 + mCore.TextPartWidth(.TextPart)
            Mark = .FirstMark
            Do While Mark > 0
                Wide = Wide + GAP + mCore.TextPartWidth(mMarks(Mark).TextPart)
                Mark = mMarks(Mark).NextMark
            Loop
            If Wide < LEAST Then Wide = LEAST
            .X = X
            .Wide = Wide
            X = X + Wide
        End With
    Next I
    mTotal = X
    If mSeek >= mCount Then mSeek = -1
    If mSeek >= 0 And Room() > 0 Then
        If mTabs(mSeek).X + mTabs(mSeek).Wide > mScroll + Room() Then mScroll = mTabs(mSeek).X + mTabs(mSeek).Wide - Room()
        If mTabs(mSeek).X < mScroll Then mScroll = mTabs(mSeek).X
        mSeek = -1
    End If
    If mScroll > mTotal - Room() Then mScroll = mTotal - Room()
    If mScroll < 0 Then mScroll = 0
End Sub

Private Function NewRoom() As Single
    If mShowNew Then NewRoom = NEW_WIDE
End Function

Private Function Scrolls() As Boolean
    Scrolls = mTotal > mCore.Width - NewRoom() + 0.01
End Function

' Where the tabs begin, and the width they show in.
Private Function First() As Single
    If Scrolls() Then First = ARROW_WIDE * 2
End Function

Private Function Room() As Single
    Room = mCore.Width - NewRoom() - First()
    If Room < 0 Then Room = 0
End Function

Private Function NewLeft() As Single
    NewLeft = First() + IIf(mTotal < Room(), mTotal, Room())
End Function

' A tab's place in points of the control. A part of it may lie outside the place for tabs.
Public Property Get TabLeft(ByVal Index As Long) As Single
    CheckTab Index
    TabLeft = First() + mTabs(Index).X - mScroll
End Property

Public Property Get TabWidth(ByVal Index As Long) As Single
    CheckTab Index
    TabWidth = mTabs(Index).Wide
End Property

' Setting it brings this tab into view at the next drawing. It gives the tab that waits for that, or -1.
Public Property Get InView() As Long
    InView = mSeek
End Property
Public Property Let InView(ByVal Value As Long)
    If Value <> -1 Then CheckTab Value
    mSeek = Value
    mCore.MarkDirty
End Property

Public Property Get ScrollLeft() As Single
    ScrollLeft = mScroll
End Property
Public Property Let ScrollLeft(ByVal Value As Single)
    If Value > mTotal - Room() Then Value = mTotal - Room()
    If Value < 0 Then Value = 0
    If Value = mScroll Then Exit Property
    mScroll = Value
    mCore.MarkDirty
    RaiseEvent Scroll
End Property

' To the next tab that is cut off or hidden at that side, or all the way.
Private Sub ScrollBy(ByVal Way As Long, ByVal AllTheWay As Boolean)
    Dim I As Long
    mSeek = -1
    If AllTheWay Then
        ScrollLeft = IIf(Way < 0, 0, mTotal)
    ElseIf Way > 0 Then
        For I = 0 To mCount - 1
            If mTabs(I).X > mScroll + 0.01 Then
                ScrollLeft = mTabs(I).X
                Exit Sub
            End If
        Next I
    Else
        For I = mCount - 1 To 0 Step -1
            If mTabs(I).X < mScroll - 0.01 Then
                ScrollLeft = mTabs(I).X
                Exit Sub
            End If
        Next I
    End If
End Sub

Private Function CanScroll(ByVal Way As Long) As Boolean
    If Way < 0 Then CanScroll = mScroll > 0.01 Else CanScroll = mScroll < mTotal - Room() - 0.01
End Function

' --- Painting ---
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, I As Long, TabX As Single
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    LayOut
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    Surface.FillRect X, Y, W, H, Ground(), 255
    Surface.FillRect X, Y, W, 0.75, ExLineColor(), 255
    For I = 0 To mCount - 1
        TabX = TabLeft(I)
        If TabX + mTabs(I).Wide > First() And TabX < First() + Room() Then PaintTab Surface, I, X + TabX, Y, H
    Next I
    ' Tabs that are cut off end under these.
    If First() > 0 Then
        Surface.FillRect X, Y, First(), H, Ground(), 255
        Surface.FillRect X, Y, First(), 0.75, ExLineColor(), 255
        PaintArrow Surface, X, Y, H, -1
        PaintArrow Surface, X + ARROW_WIDE, Y, H, 1
    End If
    If mShowNew Then
        TabX = X + NewLeft()
        Surface.FillRect TabX, Y, X + W - TabX, H, Ground(), 255
        Surface.FillRect TabX, Y, X + W - TabX, 0.75, ExLineColor(), 255
        If mCanAdd Then ExPaintFace Surface, TabX + 1.5, Y + 2.25, NEW_WIDE - 3, H - 4.5, mHot = exTabNew And mCore.PointerInside, False
        PaintText Surface, 1, TabX, Y, NEW_WIDE, H, "center", OxThemeTextColor(oxControlLabel, mCanAdd)
    End If
    If mDragging Then PaintDrop Surface, X, Y, H
    Surface.CloseNode
End Sub

Private Function Ground() As Long
    Ground = OxThemeFaceColor(oxControlLabel, False, True)
End Function

Private Function Field() As Long
    Field = OxThemeFaceColor(oxControlTextBox, False, True)
End Function

Private Sub PaintTab(ByVal Surface As OxSceneBuilder, ByVal Index As Long, ByVal X As Single, ByVal Y As Single, ByVal H As Single)
    Dim Ink As Long, Mark As Long, TextX As Single, Wide As Single, Own As Long, Accent As Long, Lit As Boolean, Band As Long
    Accent = OxThemeFocusAdornerColor()
    If OxIsFlat() Then Accent = OxLook(oxLookAccent)
    Ink = OxThemeTextColor(oxControlLabel, True)
    With mTabs(Index)
        Lit = Index = mActive Or .Selected
        If .Color <> -1 Then Own = OxThemeSceneColor(.Color)
        If Lit Then
            Surface.FillRect X, Y, .Wide, H, Field(), 255
            If .Color <> -1 Then
                ' The color comes up from below, in bands that every painter can draw.
                For Band = 1 To 6
                    Surface.FillRect X, Y + H * (Band + 2) / 9, .Wide, H / 9, Own, Band * 25
                Next Band
            End If
            If Index = mActive Then Surface.FillRect X + 3, Y + H - 2.25, .Wide - 6, 1.5, Accent, 255
        ElseIf .Color <> -1 Then
            Surface.FillRect X, Y + 0.75, .Wide, H - 0.75, Own, 255
            Ink = IIf(.LightText, &HFFFFFF, 0)
        ElseIf Index = mHot And mCore.PointerInside And Not .Off Then
            Surface.FillRect X, Y + 0.75, .Wide, H - 0.75, Field(), 130
        End If
        Surface.FillRect X + .Wide - 0.75, Y + IIf(Lit, 0, 3), 0.75, H - IIf(Lit, 0, 6), ExLineColor(), 255
        If Lit Then Surface.FillRect X - 0.75, Y, 0.75, H, ExLineColor(), 255
        If .InSpan Then Surface.StrokeRect X + 1.125, Y + 1.125, .Wide - 3, H - 2.25, Accent, 255, 0.75
        If mFocused And Index = mMarked Then Surface.StrokeRect X + 2.625, Y + 2.625, .Wide - 6, H - 5.25, OxThemeFocusAdornerColor(), 255, 0.75
        If .Vacant Then Exit Sub
        If .Off Then Ink = OxThemeTextColor(oxControlLabel, False)
        ' A tab that is wider than its texts has them in the middle.
        TextX = PAD * 2 + mCore.TextPartWidth(.TextPart)
        Mark = .FirstMark
        Do While Mark > 0
            TextX = TextX + GAP + mCore.TextPartWidth(mMarks(Mark).TextPart)
            Mark = mMarks(Mark).NextMark
        Loop
        TextX = X + PAD + (.Wide - TextX) / 2
        Wide = mCore.TextPartWidth(.TextPart)
        PaintText Surface, .TextPart, TextX, Y, Wide, H, "left", Ink
        TextX = TextX + Wide + GAP
        Mark = .FirstMark
        Do While Mark > 0
            Wide = mCore.TextPartWidth(mMarks(Mark).TextPart)
            PaintText Surface, mMarks(Mark).TextPart, TextX, Y, Wide, H, "left", OxThemeSceneColor(mMarks(Mark).Color)
            TextX = TextX + Wide + GAP
            Mark = mMarks(Mark).NextMark
        Loop
    End With
End Sub

Private Sub PaintText(ByVal Surface As OxSceneBuilder, ByVal Part As Long, ByVal X As Single, ByVal Y As Single, _
        ByVal W As Single, ByVal H As Single, ByVal Align As String, ByVal Ink As Long)
    Dim High As Single
    If Len(mCore.TextPartRunId(Part)) = 0 Then Exit Sub
    High = mCore.TextPartHeight(Part)
    ' A half point more, so that rounding never cuts the last letter.
    Surface.DrawText X, Y + (H - High) / 2, W + 0.5, High, mCore.TextPartRunId(Part), Align, False, True, Ink, 255, False, False
End Sub

Private Sub PaintArrow(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal H As Single, ByVal Way As Long)
    Dim MidX As Single, MidY As Single
    MidX = X + ARROW_WIDE / 2
    MidY = Y + H / 2
    If mHeld = Way Then ExPaintFace Surface, X + 0.75, Y + 2.25, ARROW_WIDE - 1.5, H - 4.5, True, True
    Surface.Polygon OxThemeTextColor(oxControlLabel, CanScroll(Way)), 255, _
        MidX - 1.5 * Way, MidY - 3, MidX - 1.5 * Way, MidY + 3, MidX + 1.5 * Way, MidY
End Sub

' A small arrow at the place where the tab goes, with a plus beside it for a copy.
Private Sub PaintDrop(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal H As Single)
    Dim At As Single, Ink As Long
    If mBefore < 0 Then Exit Sub
    If mBefore < mCount Then At = TabLeft(mBefore) Else At = First() + mTotal - mScroll
    If At < First() Then At = First()
    If At > First() + Room() Then At = First() + Room()
    If At < 3.75 Then At = 3.75
    X = X + At
    Ink = OxThemeTextColor(oxControlLabel, True)
    Surface.Polygon Ink, 255, X - 3.75, Y, X + 3.75, Y, X, Y + 4.5
    Surface.FillRect X - 0.375, Y, 0.75, H, Ink, 255
    If mCopies Then
        Surface.FillRect X + 3.75, Y + 6.375, 4.5, 0.75, Ink, 255
        Surface.FillRect X + 5.625, Y + 4.5, 0.75, 4.5, Ink, 255
    End If
End Sub

' --- The pointer ---
Private Function PlaceAt(ByVal X As Single, ByVal Y As Single) As Long
    Dim I As Long
    PlaceAt = exTabNone
    If X < 0 Or Y < 0 Or X >= mCore.Width Or Y >= mCore.Height Then Exit Function
    If X < First() Then
        PlaceAt = exTabArrows
    ElseIf mShowNew And X >= NewLeft() Then
        If X < NewLeft() + NEW_WIDE Then PlaceAt = exTabNew
    Else
        For I = 0 To mCount - 1
            If X < TabLeft(I) + mTabs(I).Wide Then
                PlaceAt = I
                Exit Function
            End If
        Next I
    End If
End Function

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Over As Long
    If mPressed Then
        If Not mDragging And Abs(X - mPressX) >= DRAG_FROM Then mDragging = mCanMove
        If mDragging Then DragTo X, Shift
        Exit Sub
    End If
    If mHeld <> 0 Then Exit Sub
    Over = PlaceAt(X, Y)
    If Over = mHot Then Exit Sub
    mHot = Over
    mCore.ControlTipText = ""
    If Over >= 0 Then mCore.ControlTipText = mTabs(Over).Tip
    mCore.MarkDirty
End Sub

Private Sub DragTo(ByVal X As Single, ByVal Shift As Integer)
    Dim I As Long, Before As Long, Copies As Boolean
    Before = mCount
    For I = mCount - 1 To 0 Step -1
        If X < TabLeft(I) + mTabs(I).Wide / 2 Then Before = I
    Next I
    Copies = (Shift And 2) <> 0
    If Before = mBefore And Copies = mCopies Then Exit Sub
    mBefore = Before
    mCopies = Copies
    mCore.MarkDirty
End Sub

Private Sub StopDrag()
    mPressed = False
    mDragging = False
    mBefore = -1
    mCore.MarkDirty
End Sub

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Over As Long
    Over = PlaceAt(X, Y)
    If Button = 2 Then
        StopDrag
        RaiseEvent RightClick(Over, Shift, X, Y)
        Exit Sub
    End If
    If Button <> 1 Then Exit Sub
    If Over = exTabArrows Then
        mHeld = IIf(X < ARROW_WIDE, -1, 1)
        mCore.MarkDirty
        ScrollBy mHeld, (Shift And 2) <> 0
    ElseIf Over = exTabNew Then
        If mCanAdd Then RaiseEvent AddNew(Shift)
    ElseIf Over >= 0 Then
        If mTabs(Over).Off Then Exit Sub
        mPressed = True
        mPressX = X
        mDragKey = mTabs(Over).Key
        mBefore = -1
        mMarked = Over
        RaiseEvent Click(Over, Shift)
    End If
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Index As Long, Before As Long, Dropped As Boolean
    If Button <> 1 Then Exit Sub
    If mHeld <> 0 Then
        mHeld = 0
        mCore.MarkDirty
    End If
    If Not mPressed Then Exit Sub
    If mDragging Then DragTo X, Shift
    Dropped = mDragging And mBefore >= 0
    Before = mBefore
    StopDrag
    If Not Dropped Then Exit Sub
    For Index = 0 To mCount - 1
        If mTabs(Index).Key = mDragKey Then Exit For
    Next Index
    If Index = mCount Then Exit Sub
    ' A tab that would stay where it is does not move.
    If mCopies Or (Before <> Index And Before <> Index + 1) Then RaiseEvent Move(Index, Before, mCopies)
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Over As Long
    Over = PlaceAt(X, Y)
    If Over < 0 Then
        IOxControl_OnMouseDown 1, 0, X, Y
    ElseIf Not mTabs(Over).Off Then
        RaiseEvent DblClick(Over)
    End If
End Function

' A held arrow goes on, and a tab dragged to an end brings the tabs beyond it.
Private Property Get IOxRepeat_RepeatDelay() As Long
    If mHeld <> 0 Or mPressed Then IOxRepeat_RepeatDelay = REPEAT_EVERY
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If mHeld <> 0 Then
        If PlaceAt(X, Y) = exTabArrows And (X < ARROW_WIDE) = (mHeld < 0) Then ScrollBy mHeld, False
    ElseIf mDragging Then
        If X < First() Then
            ScrollLeft = mScroll - DRAG_STEP
        ElseIf X > First() + Room() Then
            ScrollLeft = mScroll + DRAG_STEP
        Else
            Exit Sub
        End If
        DragTo X, IIf(mCopies, 2, 0)
    End If
End Sub

' --- The keys ---
Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    IOxControl_OnKeyDown = Key.Value
    Select Case Key.Value
        Case KEY_LEFT: MarkTab mMarked, -1
        Case KEY_RIGHT: MarkTab mMarked, 1
        Case KEY_HOME: MarkTab -1, 1
        Case KEY_END: MarkTab mCount, -1
        Case KEY_ESCAPE
            If mPressed Then
                mCore.TookKey = True
                StopDrag
            End If
        Case KEY_ENTER, KEY_SPACE
            mCore.TookKey = True
            If mMarked >= 0 Then
                If Not mTabs(mMarked).Off Then RaiseEvent Click(mMarked, Shift)
            End If
        Case KEY_MENU: AskMenu Shift
        Case KEY_F10: If Shift = 1 Then AskMenu 0
    End Select
End Function

' The mark of the keys goes to the next tab that is not off.
Private Sub MarkTab(ByVal Index As Long, ByVal Way As Long)
    Do
        Index = Index + Way
        If Index < 0 Or Index >= mCount Then Exit Sub
    Loop While mTabs(Index).Off
    mMarked = Index
    InView = Index
End Sub

Private Sub AskMenu(ByVal Shift As Integer)
    mCore.TookKey = True
    If mMarked >= 0 Then RaiseEvent RightClick(mMarked, Shift, TabLeft(mMarked), 0)
End Sub

Private Property Get IOxControl_AccessibilityValue() As String
    If mMarked >= 0 Then IOxControl_AccessibilityValue = mTabs(mMarked).Caption
End Property

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "tabstrip"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = mCount
End Property

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
End Sub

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
