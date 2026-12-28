Option Explicit
Implements IOxControl
Implements IOxRepeat
Implements IOxCellBound

' MSForms-shaped TextBox. Focusable; Text value, selection, undo/redo,
' composition-preedit state, Change/keyboard/mouse/focus events. Note the
' Assigning a different Text/Value raises Change, including programmatic edits.
' Only user edits mark the value dirty for focus-out validation and undo.

Public Event Change()
Public Event DblClick(ByVal Cancel As ReturnBoolean)
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
' KeyPress carries a mutable KeyAscii (ReturnInteger); a handler sets KeyAscii.Value
' = 0 to swallow the typed character (clean-room name; MS Learn uses KeyANSI).
Public Event KeyPress(ByVal KeyAscii As ReturnInteger)
' The FM20 focus-exit event is the reserved word "Exit", declared via the VBA
' bracketed-name form [Exit] (CalcVBA accepts bracketed RaiseEvent names as of
' baseline 366a40e). Carries a mutable Cancel (ReturnBoolean); a handler sets
' Cancel.Value = True to keep focus.
Public Event [Exit](ByVal Cancel As ReturnBoolean)
' The FM20 focus-enter event fires (no args) when the control receives focus,
' after the losing control's [Exit] (oxforms-esq.6).
Public Event Enter()
' BeforeUpdate fires on focus-out when the value changed (dirty), carrying a mutable
' Cancel (ReturnBoolean) -- a handler sets Cancel.Value = True to cancel the update and
' keep focus. AfterUpdate fires (no args) after a committed update (oxforms-esq.7).
Public Event BeforeUpdate(ByVal Cancel As ReturnBoolean)
Public Event AfterUpdate()
' BeforeDropOrPaste fires before a clipboard paste (Ctrl+V) or drag-drop applies,
' carrying a mutable Cancel (ReturnBoolean) -- a handler sets Cancel.Value = True to
' cancel the paste -- plus the Action (fmAction; 2 = fmActionPaste) and Shift state.
' The live MSForms event also carries Data/X/Y/Effect; the clean-room model surfaces
' Cancel, Action, and Shift (oxforms-esq.9).
Public Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As Integer, ByVal Shift As Integer)

Private mCore As OxControlCore
' Uncommitted-edit flag for two-stage focus-out validation: set by a user edit (typed text),
' cleared on AfterUpdate. Programmatic .Text assignment does not set it.
Private mEditDirty As Boolean
Private mEditOriginalText As String
Private mAnchor As Long
Private mCaret As Long
Private mHideSelection As Boolean
Private mFocused As Boolean
Private mTextService As OxTextService
Private mScrollX As Single
Private mMultiLine As Boolean
Private mUndoStack As Collection
Private mRedoStack As Collection
Private mHistoryApplying As Boolean
Private mCompositionActive As Boolean
Private mCompositionText As String
Private mCompositionStart As Long
Private mCompositionLength As Long

Private Const OX_SHIFT_MASK As Integer = 1
Private Const OX_CTRL_MASK As Integer = 2
Private Const OX_KEY_BACKSPACE As Integer = 8
Private Const OX_KEY_ENTER As Integer = 13
Private Const OX_KEY_ESCAPE As Integer = 27
Private Const OX_KEY_HOME As Integer = 36
Private Const OX_KEY_END As Integer = 35
Private Const OX_KEY_LEFT As Integer = 37
Private Const OX_KEY_RIGHT As Integer = 39
Private Const OX_KEY_DELETE As Integer = 46
Private Const OX_KEY_TAB As Integer = 9
Private Const OX_KEY_PAGE_UP As Integer = 33
Private Const OX_KEY_PAGE_DOWN As Integer = 34
Private Const OX_KEY_UP As Integer = 38
Private Const OX_KEY_DOWN As Integer = 40
Private Const OX_KEY_A As Integer = 65
Private Const OX_KEY_Y As Integer = 89
Private Const OX_KEY_Z As Integer = 90
Private Const OX_BUTTON_LEFT As Integer = 1
' SelectionMargin, which is on at first, adds 6 points before the text.
Private Const OX_TEXT_INSET As Single = 3
Private Const OX_SELECTION_MARGIN As Single = 6
Private Const OX_TEXT_INSET_RIGHT As Single = 3
Private Const OX_TEXT_INSET_Y As Single = 3
' The edge around the text and the scroll bars.
Private Const OX_EDGE As Single = 1.5
Private Const OX_BAR As Single = 12.75

' Kept for code that reads them back; they change nothing yet.
Private mIMEMode As Long
Private mAutoTab As Boolean
Private mAutoWordSelect As Boolean
Private mSelectionMargin As Boolean
Private mDragBehavior As Long
Private mIntegralHeight As Boolean

' The bars show when the text does not fit, in a box that has or had the focus. A press on one leaves the caret where it is, so the view
' follows the caret only after the caret moved.
Private mScrollBars As Long
Private mScroller As OxScroller
Private mFollowCaret As Boolean
Private mHadFocus As Boolean
Private mPressOnBar As Boolean
Private mPointerOnBar As Boolean

Private mWordWrap As Boolean
Private mMaxLength As Long
Private mEnterKeyBehavior As Boolean
Private mTabKeyBehavior As Boolean
Private mEnterFieldBehavior As Long
' The lines of a MultiLine box, as they were last laid out: where each one starts, and where its text
' ends (before a line break). mTopLine is the first line in view.
Private mLineStart() As Long
Private mLineEnd() As Long
Private mLines As Long
Private mTopLine As Long
Private mGoalX As Single ' where Up and Down keep the caret, or -1
' The pieces of text in view: the core's text part 1 + n holds the text of piece n.
Private mPieceLine() As Long
Private mPieceX() As Single
Private mPieceSelected() As Boolean
Private mPieces As Long

' Where PaintUnderText placed the text and the selection.
Private mTextLeft As Single
Private mTextTop As Single
Private mTextX As Single
Private mTextHeight As Single
Private mSelLeft As Single
Private mSelWidth As Single

Private Sub Class_Initialize()
    Set mCore = Nothing
    Set mTextService = Nothing
    Set mUndoStack = Nothing
    Set mRedoStack = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlTextBox
    ' MSForms default size of a TextBox added by Controls.Add (native, round 14).
    mCore.Width = 72
    mCore.Height = 18
    Set mTextService = New OxTextService
    mAnchor = 0
    mCaret = 0
    mHideSelection = True
    mFocused = False
    mScrollX = 0
    mMultiLine = False
    Set mUndoStack = New Collection
    Set mRedoStack = New Collection
    mHistoryApplying = False
    mCompositionActive = False
    mCompositionText = ""
    mCompositionStart = 0
    mCompositionLength = 0
    mIMEMode = 0
    mAutoTab = False
    mAutoWordSelect = True
    mSelectionMargin = True
    mDragBehavior = 0
    Set mScroller = New OxScroller
    mScroller.Keep = 0
    mScrollBars = 0
    mFollowCaret = True
    mIntegralHeight = True
    mWordWrap = True
    mMaxLength = 0
    mEnterKeyBehavior = False
    mTabKeyBehavior = False
    mEnterFieldBehavior = 0
    mLines = 0
    mTopLine = 0
    mGoalX = -1
    mPieces = 0
End Sub

' --- IOxControl ---
Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

' Public ergonomic/runtime handle to the shared core (the IOxControl
' implementation is Private, so the runtime reaches the core through this).
Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' Sunken white field + left-aligned text plus first-class editing adorners. Caret,
' selection, hit-test, and horizontal-scroll geometry are driven through OxTextService
' from the shaped text-run caret stops returned by the Surface text service.
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    If mMultiLine Then
        RenderLines Surface
        Exit Sub
    End If
    Surface.OpenNode mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, mCore.Visible
    OxThemePaintControlFrame mCore, Surface
    PaintUnderText Surface
    PaintBars Surface
    Surface.CloseNode
    PaintText Surface
End Sub

' Inside the box's own node: what lies under the text, and the nodes that PaintText then makes.
Public Sub PaintUnderText(ByVal Surface As OxSceneBuilder)
    Dim SelLeft As Single, SelRight As Single, Cx As Single
    PlaceBarOfOneLine
    Surface.AddChild TextNodeId()
    Surface.AddChild SelectionOverlayNodeId()
    mTextLeft = mCore.PaintLeft + TextInsetLeft()
    mTextTop = mCore.PaintTop + OX_TEXT_INSET_Y
    ' A single text line starts at the inset; it is not centered in a tall field.
    mTextHeight = mCore.MeasuredHeight
    If mTextHeight > TextViewportHeight() Then mTextHeight = TextViewportHeight()
    If mTextHeight < 1 Then mTextHeight = 1
    ' Text that is shorter than the box stands where TextAlign puts it.
    mTextX = mTextLeft - mScrollX + AlignOffset()

    mSelLeft = mTextLeft
    mSelWidth = 0
    If SelectionLength() > 0 And ((mFocused And mCore.FocusShown) Or Not mHideSelection) Then
        SelLeft = mTextX + SelectionX()
        SelRight = SelLeft + SelectionWidth()
        If SelLeft < mTextLeft Then SelLeft = mTextLeft
        If SelRight > mTextLeft + TextViewportWidth() Then SelRight = mTextLeft + TextViewportWidth()
        mSelLeft = SelLeft
        mSelWidth = SelRight - SelLeft
        If mSelWidth > 0 Then
            If mSelWidth < 1 Then mSelWidth = 1
            Surface.FillRect mSelLeft, mTextTop, mSelWidth, mTextHeight, OxThemeSelectionBackColor(), 255
        End If
    End If

    If mFocused And mCore.FocusShown And mCore.Enabled And SelectionLength() = 0 Then
        Cx = mTextX + CaretX(mCaret)
        If Cx >= mTextLeft And Cx <= mTextLeft + TextViewportWidth() Then
            Surface.FillRect Cx, mTextTop + 1, 1, mTextHeight - 2, OxThemeCaretColor(), 255
        End If
    End If
End Sub

Public Sub PaintText(ByVal Surface As OxSceneBuilder)
    Dim TextW As Single, RunId As String, Shown As Boolean
    TextW = mTextService.TextWidth(mCore, TextLength())
    If TextW < TextViewportWidth() Then TextW = TextViewportWidth()
    RunId = mCore.RunId
    If Len(RunId) = 0 Then RunId = "0"
    Shown = Len(mCore.DisplayText) > 0

    Surface.OpenNodeClipped TextNodeId(), True, mCore.NodeId, 0, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, _
        Shown, mTextLeft, mTextTop, TextViewportWidth(), TextRoom()
    If Shown Then
        OxThemePaintTextRun mCore, Surface, mTextX, mTextTop, TextW, mTextHeight, RunId, "left", False, False, False
    End If
    Surface.CloseNode

    Shown = Shown And mSelWidth > 0
    Surface.OpenNodeClipped SelectionOverlayNodeId(), True, mCore.NodeId, 1, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, Shown, _
        mSelLeft, mTextTop, mSelWidth, TextRoom()
    If Shown Then
        Surface.DrawText mTextX, mTextTop, TextW, mTextHeight, RunId, "left", False, False, _
            OxThemeSelectionTextColor(), 255, False, Not mCore.Enabled
    End If
    Surface.CloseNode
End Sub

' A MultiLine box: only the lines in view, each as the pieces that LayOutPieces made.
Private Sub RenderLines(ByVal Surface As OxSceneBuilder)
    Dim I As Long, Y As Single, High As Single, Color As Long, Ty As Single, Tx As Single
    High = LineHeight()
    Tx = mCore.PaintLeft + TextInsetLeft() - mScrollX
    Ty = mCore.PaintTop + OX_TEXT_INSET_Y
    Surface.OpenNode mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, mCore.Visible
    Surface.AddChild TextNodeId()
    Surface.AddChild SelectionOverlayNodeId()
    OxThemePaintControlFrame mCore, Surface
    PaintBars Surface
    Surface.CloseNode

    Surface.OpenNodeClipped TextNodeId(), True, mCore.NodeId, 0, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, True, _
        Tx + mScrollX, Ty, TextViewportWidth(), TextViewportHeight()
    For I = 0 To mPieces - 1
        Y = Ty + (mPieceLine(I) - mTopLine) * High
        Color = OxThemeResolveText(mCore)
        If mPieceSelected(I) Then
            Surface.FillRect Tx + mPieceX(I), Y, mCore.TextPartWidth(I + 1), High, OxThemeSelectionBackColor(), 255
            Color = OxThemeSelectionTextColor()
        End If
        Surface.DrawText Tx + mPieceX(I), Y, mCore.TextPartWidth(I + 1), High, mCore.TextPartRunId(I + 1), _
            "left", False, False, Color, 255, False, Not mCore.Enabled
    Next I
    If mFocused And mCore.FocusShown And mCore.Enabled And SelectionLength() = 0 And mLines > 0 Then
        I = LineOf(mCaret)
        Surface.FillRect Tx + LineX(I, mCaret), Ty + (I - mTopLine) * High + 1, 1, High - 2, OxThemeCaretColor(), 255
    End If
    Surface.CloseNode

    ' The part that a one-line box shows its selection with.
    Surface.OpenNodeClipped SelectionOverlayNodeId(), True, mCore.NodeId, 1, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, False, Tx, Ty, 0, 0
    Surface.CloseNode
End Sub

' The form measured the whole text. Lay its lines out and give the pieces in view as text parts, which
' the form then measures too. False when the box has one line.
Public Function LayOutPieces() As Boolean
    Dim Parts As Collection, Line As Long, Last As Long, SelBegin As Long, SelEnd As Long, Text As String
    If Not mMultiLine Then Exit Function
    LayOutLinesAndBars
    mPieces = 0
    ReDim mPieceLine(0 To 3 * VisibleLines() + 5)
    ReDim mPieceX(0 To UBound(mPieceLine))
    ReDim mPieceSelected(0 To UBound(mPieceLine))
    Text = mCore.ShownText
    Set Parts = New Collection
    Parts.Add Text
    SelBegin = -1
    If SelectionLength() > 0 And ((mFocused And mCore.FocusShown) Or Not mHideSelection) Then
        SelBegin = SelectionStart()
        SelEnd = SelBegin + SelectionLength()
    End If
    Last = mTopLine + VisibleLines()
    If Last > mLines - 1 Then Last = mLines - 1
    For Line = mTopLine To Last
        If SelBegin < 0 Then
            AddPiece Parts, Text, Line, mLineStart(Line), mLineEnd(Line), False
        Else
            AddPiece Parts, Text, Line, mLineStart(Line), SelBegin, False
            AddPiece Parts, Text, Line, SelBegin, SelEnd, True
            AddPiece Parts, Text, Line, SelEnd, mLineEnd(Line), False
        End If
    Next Line
    mCore.SetTextParts Parts
    LayOutPieces = True
End Function

' The letters from First up to Last that lie on the line.
Private Sub AddPiece(ByVal Parts As Collection, ByVal Text As String, ByVal Line As Long, ByVal First As Long, ByVal Last As Long, ByVal Selected As Boolean)
    If First < mLineStart(Line) Then First = mLineStart(Line)
    If Last > mLineEnd(Line) Then Last = mLineEnd(Line)
    If Last <= First Then Exit Sub
    mPieceLine(mPieces) = Line
    mPieceX(mPieces) = LineX(Line, First)
    mPieceSelected(mPieces) = Selected
    mPieces = mPieces + 1
    Parts.Add Mid$(Text, First + 1, Last - First)
End Sub

' The lines, the bars that they need and the part of the text in view.
Private Sub LayOutLinesAndBars()
    Dim Line As Long, Wide As Single
    PlaceScroller
    LayOutLines
    ' The text's area starts and ends further in than the bars'.
    If Not mWordWrap And (mScroller.Bars And 1) <> 0 Then
        For Line = 0 To mLines - 1
            If CaretX(mLineEnd(Line)) - CaretX(mLineStart(Line)) > Wide Then Wide = CaretX(mLineEnd(Line)) - CaretX(mLineStart(Line))
        Next Line
        mScroller.ContentWidth = Wide + TextInsetLeft() + OX_TEXT_INSET_RIGHT - 2 * OX_EDGE + 1
    End If
    mScroller.ContentHeight = mLines * LineHeight() + 2 * (OX_TEXT_INSET_Y - OX_EDGE)
    If mWordWrap And mScroller.ShowsVertical Then
        LayOutLines
        mScroller.ContentHeight = mLines * LineHeight() + 2 * (OX_TEXT_INSET_Y - OX_EDGE)
    End If
    If mWordWrap Then mScrollX = 0
    If FollowsCaret() Then ScrollToCaret
    HoldTopLine
    mFollowCaret = False
    mScroller.LineStep = LineHeight()
    mScroller.MoveBy mScrollX - mScroller.Left, mTopLine * LineHeight() - mScroller.Top
    If (mScroller.Bars And 1) <> 0 Then mScrollX = mScroller.Left
End Sub

' A one-line box can have the bar along its bottom.
Private Sub PlaceBarOfOneLine()
    PlaceScroller
    If mScroller.Bars <> 0 Then
        mScroller.ContentWidth = mTextService.TextWidth(mCore, TextLength()) + TextInsetLeft() + OX_TEXT_INSET_RIGHT - 2 * OX_EDGE + 1
    End If
    If FollowsCaret() Then EnsureCaretVisible False
    mFollowCaret = False
    If mScroller.Bars <> 0 Then
        mScroller.MoveBy mScrollX - mScroller.Left, 0
        mScrollX = mScroller.Left
    End If
End Sub

' Nothing is known to need a bar yet. There is no bar along the bottom of a box that has no room for
' it below one line.
Private Sub PlaceScroller()
    Dim Bars As Long
    If mFocused Then mHadFocus = True
    If mHadFocus Then Bars = mScrollBars
    If Not mMultiLine Then Bars = Bars And 1
    If mCore.Height - 2 * OX_TEXT_INSET_Y - OX_BAR < LineHeight() Then Bars = Bars And 2
    mScroller.Bars = Bars
    mScroller.Place mCore.Width - 2 * OX_EDGE, mCore.Height - 2 * OX_EDGE
    mScroller.ContentWidth = 0
    mScroller.ContentHeight = 0
End Sub

Private Function FollowsCaret() As Boolean
    FollowsCaret = mFollowCaret Or mScrollBars = 0
End Function

Public Property Get PointerOnBar() As Boolean
    PointerOnBar = mPointerOnBar
End Property

Private Sub PaintBars(ByVal Surface As OxSceneBuilder)
    mScroller.Paint Surface, mCore.PaintLeft + OX_EDGE, mCore.PaintTop + OX_EDGE
End Sub

' Move to where the bar asked, to whole lines.
Private Sub DoScroll()
    mScroller.MoveBy mScroller.RequestX, mScroller.RequestY
    mScrollX = mScroller.Left
    If mMultiLine Then
        mTopLine = -Int(0.05 - mScroller.Top / LineHeight())
        HoldTopLine
    End If
    mFollowCaret = False
    mCore.MarkDirty
End Sub

' A line ends at a line break and, with WordWrap, before the word that does not fit.
Private Sub LayOutLines()
    Dim Text As String, Letter As String, Stops() As String, Wide As Long, At As Long, Start As Long, Space As Long
    Text = mCore.ShownText
    mLines = 0
    ReDim mLineStart(0 To 15)
    ReDim mLineEnd(0 To 15)
    Stops = Split(mCore.CaretStopsMilliPtCsv, ",")
    If mWordWrap And UBound(Stops) >= Len(Text) Then Wide = CLng(TextViewportWidth() * 1000)
    Space = -1
    At = 1
    Do While At <= Len(Text)
        Letter = Mid$(Text, At, 1)
        If Letter = vbCr Or Letter = vbLf Then
            AddLine Start, At - 1
            If Letter = vbCr And Mid$(Text, At + 1, 1) = vbLf Then At = At + 1
            Start = At
            Space = -1
        Else
            If Wide > 0 And Letter <> " " And At - 1 > Start Then
                If CLng(Stops(At)) - CLng(Stops(Start)) > Wide Then
                    If Space <= Start Then Space = At - 1
                    AddLine Start, Space
                    Start = Space
                    Space = -1
                End If
            End If
            If Letter = " " Or Letter = vbTab Then Space = At
        End If
        At = At + 1
    Loop
    AddLine Start, Len(Text)
End Sub

Private Sub AddLine(ByVal Start As Long, ByVal Finish As Long)
    If mLines > UBound(mLineStart) Then
        ReDim Preserve mLineStart(0 To mLines * 2)
        ReDim Preserve mLineEnd(0 To mLines * 2)
    End If
    mLineStart(mLines) = Start
    mLineEnd(mLines) = Finish
    mLines = mLines + 1
End Sub

Private Function LineOf(ByVal Index As Long) As Long
    LineOf = mLines - 1
    Do While LineOf > 0
        If mLineStart(LineOf) <= Index Then Exit Do
        LineOf = LineOf - 1
    Loop
End Function

' Where a letter of the line starts, from the left of the text's area.
Private Function LineX(ByVal Line As Long, ByVal Index As Long) As Single
    Dim Start As Single, Room As Single
    Start = CaretX(mLineStart(Line))
    LineX = CaretX(Index) - Start
    If mCore.AlignShare > 0 Then
        Room = TextViewportWidth() - (CaretX(mLineEnd(Line)) - Start)
        If Room > 0 Then LineX = LineX + Room * mCore.AlignShare
    End If
End Function

Private Function LineIndexFromX(ByVal Line As Long, ByVal X As Single) As Long
    Dim At As Long, Finish As Long
    Finish = mLineEnd(Line)
    ' The place after the space that a line was broken at belongs to the next line.
    If Line < mLines - 1 Then
        If mLineStart(Line + 1) = Finish And Finish > mLineStart(Line) Then Finish = Finish - 1
    End If
    For At = mLineStart(Line) To Finish - 1
        If X < (LineX(Line, At) + LineX(Line, At + 1)) / 2 Then Exit For
    Next At
    LineIndexFromX = At
End Function

Private Function LineHeight() As Single
    LineHeight = mCore.MeasuredHeight
    If LineHeight < 1 Then LineHeight = mCore.FontSize * 1.2
End Function

' Whole lines in the box, at least one.
Private Function VisibleLines() As Long
    VisibleLines = Int(TextViewportHeight() / LineHeight() + 0.05)
    If VisibleLines < 1 Then VisibleLines = 1
End Function

Private Sub ScrollToCaret()
    Dim Line As Long, X As Single
    Line = LineOf(mCaret)
    If mTopLine > Line Then mTopLine = Line
    If mTopLine < Line - VisibleLines() + 1 Then mTopLine = Line - VisibleLines() + 1
    If mWordWrap Then Exit Sub
    X = LineX(Line, mCaret)
    If X + 1 > mScrollX + TextViewportWidth() Then mScrollX = X + 1 - TextViewportWidth()
    If X < mScrollX Then mScrollX = X
End Sub

Private Sub HoldTopLine()
    If mTopLine > mLines - 1 Then mTopLine = mLines - 1
    If mTopLine < 0 Then mTopLine = 0
End Sub

Private Sub MoveCaretLines(ByVal Delta As Long, ByVal ExtendSelection As Boolean)
    Dim Line As Long, Goal As Single
    If Not mMultiLine Then Exit Sub
    If mLines = 0 Then LayOutLines
    Line = LineOf(mCaret)
    Goal = mGoalX
    If Goal < 0 Then Goal = LineX(Line, mCaret)
    Line = Line + Delta
    If Line < 0 Then Line = 0
    If Line > mLines - 1 Then Line = mLines - 1
    MoveCaretTo LineIndexFromX(Line, Goal), ExtendSelection
    mGoalX = Goal
End Sub

' How far text that is narrower than a one-line box moves for TextAlign.
Private Function AlignOffset() As Single
    If mCore.AlignShare = 0 Then Exit Function
    AlignOffset = (TextViewportWidth() - mTextService.TextWidth(mCore, TextLength())) * mCore.AlignShare
    If AlignOffset < 0 Then AlignOffset = 0
End Function

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = False
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = Nothing
End Property

' --- User-facing properties ---
' Programmatic edits notify the same WithEvents sink as user edits.
Public Property Get Text() As String
    mCore.FollowCells
    Text = mCore.DisplayText
End Property
Public Property Let Text(ByVal Value As String)
    Value = WithBreaks(Value)
    If mCore.DisplayText = Value Then Exit Property
    mCore.DisplayText = Value
    ClampSelectionToText
    EnsureCaretVisible
    mCore.KeepCell
    RaiseEvent Change
End Property

Public Property Get Value() As String
    mCore.FollowCells
    Value = mCore.DisplayText
End Property
Attribute Value.VB_UserMemId = 0
Public Property Let Value(ByVal NewValue As String)
    Text = NewValue
End Property

Public Property Get SelStart() As Long
    SelStart = Letters(mCore.DisplayText, SelectionStart())
End Property
Public Property Let SelStart(ByVal Value As Long)
    Dim Length As Long
    Length = SelLength
    SetSelection Place(mCore.DisplayText, Value), 0
    If Length > 0 Then SelLength = Length
End Property

Public Property Get SelLength() As Long
    Dim Text As String
    Text = mCore.DisplayText
    SelLength = Letters(Text, SelectionStart() + SelectionLength()) - Letters(Text, SelectionStart())
End Property
Public Property Let SelLength(ByVal Value As Long)
    Dim Rest As String
    Rest = Mid$(mCore.DisplayText, SelectionStart() + 1)
    SetSelection SelectionStart(), Place(Rest, Value)
End Property

Public Property Get SelText() As String
    SelText = Replace(ChosenText(), vbCrLf, vbCr)
End Property
Public Property Let SelText(ByVal Value As String)
    ReplaceSelection Value, False
End Property

Private Function ChosenText() As String
    ChosenText = Mid$(mCore.DisplayText, SelectionStart() + 1, SelectionLength())
End Function

' Excel counts a line break as one letter in SelStart, SelLength and MaxLength, though Text and TextLength have two for it.
' Letters is the count for the first Index characters of a text, Place the characters for a count.
Private Function Letters(ByVal Text As String, ByVal Index As Long) As Long
    Dim At As Long
    Letters = Index
    At = InStr(Text, vbCrLf)
    Do While At > 0 And At < Index
        Letters = Letters - 1
        At = InStr(At + 2, Text, vbCrLf)
    Loop
End Function

Private Function Place(ByVal Text As String, ByVal Count As Long) As Long
    Dim At As Long
    If Count > Len(Text) Then Count = Len(Text)
    At = InStr(Text, vbCrLf)
    Do While At > 0 And At <= Count
        Count = Count + 1
        At = InStr(At + 2, Text, vbCrLf)
    Loop
    If Count > Len(Text) Then Count = Len(Text)
    Place = Count
End Function

' With several lines each line break is CR LF, whatever it was before.
Private Function WithBreaks(ByVal Text As String) As String
    WithBreaks = Text
    If Not mMultiLine Then Exit Function
    If InStr(Text, vbCr) = 0 And InStr(Text, vbLf) = 0 Then Exit Function
    WithBreaks = Replace(Replace(Replace(Text, vbCrLf, vbLf), vbCr, vbLf), vbLf, vbCrLf)
End Function

Public Property Get HideSelection() As Boolean
    HideSelection = mHideSelection
End Property
Public Property Let HideSelection(ByVal Value As Boolean)
    If mHideSelection <> Value Then
        mHideSelection = Value
        mCore.MarkDirty
    End If
End Property

Public Property Get MultiLine() As Boolean
    MultiLine = mMultiLine
End Property
Public Property Let MultiLine(ByVal Value As Boolean)
    If mMultiLine <> Value Then
        mMultiLine = Value
        mCore.MarkDirty
        EnsureCaretVisible
    End If
End Property

Public Property Get CanUndo() As Boolean
    CanUndo = (mUndoStack.Count > 0)
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = (mRedoStack.Count > 0)
End Property

Public Sub Undo()
    If mUndoStack.Count = 0 Then Exit Sub
    ApplyHistoryState PopText(mUndoStack), mRedoStack
End Sub

Public Sub Redo()
    If mRedoStack.Count = 0 Then Exit Sub
    ApplyHistoryState PopText(mRedoStack), mUndoStack
End Sub

Public Property Get CompositionActive() As Boolean
    CompositionActive = mCompositionActive
End Property

Public Property Get CompositionText() As String
    CompositionText = mCompositionText
End Property

Public Sub BeginComposition()
    mCompositionActive = True
    mCompositionText = ""
    mCompositionStart = SelectionStart()
    mCompositionLength = SelectionLength()
    mCore.MarkDirty
End Sub

Public Sub UpdateComposition(ByVal PreeditText As String)
    If Not mCompositionActive Then BeginComposition
    mCompositionText = PreeditText
    mCore.MarkDirty
End Sub

Public Sub CommitComposition(Optional ByVal CommitText As String = "")
    Dim TextToCommit As String
    If Not mCompositionActive Then
        If Len(CommitText) > 0 Then InsertText CommitText
        Exit Sub
    End If
    TextToCommit = CommitText
    If Len(TextToCommit) = 0 Then TextToCommit = mCompositionText
    mCompositionActive = False
    mCompositionText = ""
    SetSelection mCompositionStart, mCompositionLength
    mCompositionLength = 0
    InsertText TextToCommit
End Sub

Public Sub CancelComposition()
    If Not mCompositionActive Then Exit Sub
    mCompositionActive = False
    mCompositionText = ""
    mCompositionLength = 0
    CollapseSelection mCompositionStart
End Sub

Public Property Get Name() As String
    Name = mCore.Name
End Property
Public Property Let Name(ByVal Value As String)
    mCore.Rename Value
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
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the Width property. Invalid property value"
    mCore.Width = mCore.Twips(Value)
End Property

Public Property Get Height() As Single
    Height = mCore.Height
End Property
Public Property Let Height(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the Height property. Invalid property value"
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

' --- Runtime-facing input surface (driven by the CalcForms runtime, not form code) ---
' User edit path: set the text from a real keystroke/paste and raise Change.
Public Sub ApplyUserText(ByVal NewText As String)
    If Not mEditDirty Then mEditOriginalText = mCore.DisplayText
    NewText = WithBreaks(NewText)
    mCore.DisplayText = NewText
    CollapseSelection Len(NewText)
    mEditDirty = True
    mCore.KeepCell
    RaiseEvent Change
End Sub

' Insert typed text at the current selection/caret and raise Change; marks the value dirty
' for two-stage focus-out validation.
Public Sub InsertText(ByVal NewText As String)
    Dim Room As Long
    If mMaxLength > 0 Then
        NewText = WithBreaks(NewText)
        Room = mMaxLength - (Letters(mCore.DisplayText, TextLength()) - SelLength)
        If Room < 0 Then Room = 0
        NewText = Left$(NewText, Place(NewText, Room))
    End If
    If Len(NewText) = 0 Then Exit Sub
    ReplaceSelection NewText, True
End Sub

Private Function ClampIndex(ByVal Value As Long) As Long
    If Value < 0 Then
        ClampIndex = 0
    ElseIf Value > TextLength() Then
        ClampIndex = TextLength()
    Else
        ClampIndex = Value
    End If
End Function

Private Function ClampLength(ByVal Start As Long, ByVal Value As Long) As Long
    If Value < 0 Then
        ClampLength = 0
    ElseIf Start + Value > TextLength() Then
        ClampLength = TextLength() - Start
    Else
        ClampLength = Value
    End If
End Function

Private Function SelectionStart() As Long
    If mAnchor < mCaret Then
        SelectionStart = mAnchor
    Else
        SelectionStart = mCaret
    End If
End Function

Private Function SelectionLength() As Long
    SelectionLength = Abs(mCaret - mAnchor)
End Function

Private Sub SetSelection(ByVal Start As Long, ByVal Length As Long)
    Dim NewStart As Long, NewLength As Long
    NewStart = ClampIndex(Start)
    NewLength = ClampLength(NewStart, Length)
    If mAnchor <> NewStart Or mCaret <> NewStart + NewLength Then
        mAnchor = NewStart
        mCaret = NewStart + NewLength
        mCore.MarkDirty
        EnsureCaretVisible
    End If
End Sub

Private Sub CollapseSelection(ByVal Index As Long)
    Dim NewIndex As Long
    NewIndex = ClampIndex(Index)
    If mAnchor <> NewIndex Or mCaret <> NewIndex Then
        mAnchor = NewIndex
        mCaret = NewIndex
        mCore.MarkDirty
        EnsureCaretVisible
    End If
End Sub

Private Sub ClampSelectionToText()
    Dim Start As Long, Length As Long
    Start = SelectionStart()
    Length = SelectionLength()
    If Start > TextLength() Then
        CollapseSelection TextLength()
    ElseIf Start + Length > TextLength() Then
        SetSelection Start, TextLength() - Start
    End If
End Sub

Private Sub ReplaceSelection(ByVal NewText As String, ByVal IsUserEdit As Boolean)
    Dim Start As Long, Length As Long
    Dim OldText As String, NextText As String
    If IsUserEdit And mCore.Locked Then Exit Sub
    NewText = WithBreaks(NewText)
    Start = SelectionStart()
    Length = SelectionLength()
    OldText = mCore.DisplayText
    NextText = Left$(OldText, Start) & NewText & Mid$(OldText, Start + Length + 1)
    If NextText = OldText And Length = 0 And Len(NewText) = 0 Then Exit Sub
    If IsUserEdit Then RecordUndoState OldText
    mCore.DisplayText = NextText
    CollapseSelection Start + Len(NewText)
    If IsUserEdit Then
        mEditDirty = True
    End If
    If NextText <> OldText Then mCore.KeepCell
    If NextText <> OldText Then RaiseEvent Change
End Sub

Private Sub DeleteBack()
    If SelectionLength() > 0 Then
        ReplaceSelection "", True
    ElseIf mCaret > 0 Then
        mAnchor = PreviousTextBoundary(mCaret)
        ReplaceSelection "", True
    End If
End Sub

Private Sub DeleteForward()
    If SelectionLength() > 0 Then
        ReplaceSelection "", True
    ElseIf mCaret < TextLength() Then
        mAnchor = NextTextBoundary(mCaret)
        ReplaceSelection "", True
    End If
End Sub

Private Sub MoveCaretTo(ByVal Index As Long, ByVal ExtendSelection As Boolean)
    Dim NewIndex As Long
    NewIndex = ClampIndex(Index)
    If ExtendSelection Then
        If mCaret <> NewIndex Then
            mCaret = NewIndex
            mCore.MarkDirty
            EnsureCaretVisible
        End If
    Else
        CollapseSelection NewIndex
    End If
End Sub

Private Sub SelectAll()
    SetSelection 0, TextLength()
End Sub

Private Function IndexFromPoint(ByVal X As Single, ByVal Y As Single) As Long
    Dim Line As Long
    If mMultiLine Then
        If mLines = 0 Then LayOutLines
        Line = mTopLine + Int((Y - OX_TEXT_INSET_Y) / LineHeight())
        If Line < 0 Then Line = 0
        If Line > mLines - 1 Then Line = mLines - 1
        IndexFromPoint = LineIndexFromX(Line, X - TextInsetLeft() + mScrollX)
        Exit Function
    End If
    IndexFromPoint = mTextService.IndexFromX(mCore, X - TextInsetLeft() - AlignOffset() + mScrollX, TextLength())
End Function

Private Function TextViewportWidth() As Single
    TextViewportWidth = mCore.Width - TextInsetLeft() - OX_TEXT_INSET_RIGHT - mScroller.RightMargin
    If TextViewportWidth < 1 Then TextViewportWidth = 1
End Function

Private Function TextViewportHeight() As Single
    TextViewportHeight = mCore.Height - 2 * OX_TEXT_INSET_Y - mScroller.BottomMargin
End Function

' How far down a line of text may be drawn: to the box's edge, but no more than 1.5 points below the line.
' A screen puts the line on whole pixels, which can be lower than its place, and the letters would lose their feet.
Private Function TextRoom() As Single
    Dim Most As Single
    TextRoom = mTextHeight + 1.5
    Most = TextViewportHeight() + OX_TEXT_INSET_Y - OX_EDGE
    If TextRoom > Most Then TextRoom = Most
    If TextRoom < mTextHeight Then TextRoom = mTextHeight
End Function

Private Function TextNodeId() As Long
    TextNodeId = (mCore.NodeId * 1000) + 900
End Function

Private Function SelectionOverlayNodeId() As Long
    SelectionOverlayNodeId = (mCore.NodeId * 1000) + 901
End Function

Private Function CaretX(ByVal Index As Long) As Single
    CaretX = mTextService.CaretX(mCore, Index, TextLength())
End Function

Private Function SelectionX() As Single
    SelectionX = mTextService.SelectionX(mCore, SelectionStart(), TextLength())
End Function

Private Function SelectionWidth() As Single
    SelectionWidth = mTextService.SelectionWidth(mCore, SelectionStart(), SelectionLength(), TextLength())
End Function

Private Sub EnsureCaretVisible(Optional ByVal MarkDirty As Boolean = True)
    Dim NewScroll As Single
    mFollowCaret = True
    If mMultiLine Then Exit Sub
    NewScroll = mTextService.ScrollForCaret( _
        mCore, mScrollX, TextViewportWidth(), mCaret, TextLength())
    If Abs(NewScroll - mScrollX) > 0.01 Then
        mScrollX = NewScroll
        If MarkDirty Then mCore.MarkDirty
    End If
End Sub

Private Sub RecordUndoState(ByVal OldText As String)
    If mHistoryApplying Then Exit Sub
    If Not mEditDirty Then mEditOriginalText = OldText
    mUndoStack.Add OldText
    Set mRedoStack = New Collection
End Sub

Private Function PopText(ByVal Stack As Collection) As String
    PopText = CStr(Stack.Item(Stack.Count))
    Stack.Remove Stack.Count
End Function

Private Sub ApplyHistoryState(ByVal TargetText As String, ByVal OppositeStack As Collection)
    If Not mEditDirty Then mEditOriginalText = mCore.DisplayText
    mHistoryApplying = True
    OppositeStack.Add mCore.DisplayText
    mCore.DisplayText = TargetText
    CollapseSelection Len(TargetText)
    mEditDirty = True
    mCompositionActive = False
    mCompositionText = ""
    mCompositionLength = 0
    mHistoryApplying = False
    mCore.KeepCell
    RaiseEvent Change
End Sub

Private Function PreviousTextBoundary(ByVal Index As Long) As Long
    Dim Pos As Long
    Pos = ClampIndex(Index)
    If Pos <= 0 Then
        PreviousTextBoundary = 0
        Exit Function
    End If

    Dim Text As String
    Text = mCore.DisplayText
    If Pos >= 2 Then
        If Mid$(Text, Pos - 1, 2) = vbCrLf Then
            PreviousTextBoundary = Pos - 2
            Exit Function
        End If
    End If

    Pos = Pos - 1
    Do While Pos > 0 And IsCombiningCodeUnit(CodeUnitAt(Text, Pos + 1))
        Pos = Pos - 1
    Loop
    If Pos > 0 Then
        If IsLowSurrogate(CodeUnitAt(Text, Pos + 1)) And IsHighSurrogate(CodeUnitAt(Text, Pos)) Then
            Pos = Pos - 1
        End If
    End If
    PreviousTextBoundary = Pos
End Function

Private Function NextTextBoundary(ByVal Index As Long) As Long
    Dim Pos As Long
    Pos = ClampIndex(Index)
    If Pos >= TextLength() Then
        NextTextBoundary = TextLength()
        Exit Function
    End If

    Dim Text As String
    Text = mCore.DisplayText
    If Pos + 1 < Len(Text) Then
        If Mid$(Text, Pos + 1, 2) = vbCrLf Then
            NextTextBoundary = Pos + 2
            Exit Function
        End If
    End If

    Pos = Pos + 1
    If Pos < Len(Text) Then
        If IsHighSurrogate(CodeUnitAt(Text, Pos)) And IsLowSurrogate(CodeUnitAt(Text, Pos + 1)) Then
            Pos = Pos + 1
        End If
    End If
    Do While Pos < Len(Text) And IsCombiningCodeUnit(CodeUnitAt(Text, Pos + 1))
        Pos = Pos + 1
    Loop
    NextTextBoundary = Pos
End Function

Private Function LineStartFor(ByVal Index As Long) As Long
    LayOutLines
    LineStartFor = mLineStart(LineOf(Index))
End Function

Private Function LineEndFor(ByVal Index As Long) As Long
    Dim Line As Long
    LayOutLines
    Line = LineOf(Index)
    LineEndFor = LineIndexFromX(Line, 1000000)
End Function

Private Function CodeUnitAt(ByVal Text As String, ByVal OneBasedIndex As Long) As Long
    If OneBasedIndex < 1 Or OneBasedIndex > Len(Text) Then
        CodeUnitAt = 0
        Exit Function
    End If
    CodeUnitAt = AscW(Mid$(Text, OneBasedIndex, 1))
    If CodeUnitAt < 0 Then CodeUnitAt = CodeUnitAt + 65536
End Function

Private Function IsHighSurrogate(ByVal CodeUnit As Long) As Boolean
    IsHighSurrogate = (CodeUnit >= &HD800& And CodeUnit <= &HDBFF&)
End Function

Private Function IsLowSurrogate(ByVal CodeUnit As Long) As Boolean
    IsLowSurrogate = (CodeUnit >= &HDC00& And CodeUnit <= &HDFFF&)
End Function

Private Function IsCombiningCodeUnit(ByVal CodeUnit As Long) As Boolean
    IsCombiningCodeUnit = _
        (CodeUnit >= &H300 And CodeUnit <= &H36F) Or _
        (CodeUnit >= &H1AB0 And CodeUnit <= &H1AFF) Or _
        (CodeUnit >= &H1DC0 And CodeUnit <= &H1DFF) Or _
        (CodeUnit >= &H20D0 And CodeUnit <= &H20FF) Or _
        (CodeUnit >= &HFE00& And CodeUnit <= &HFE0F&)
End Function

Public Sub PerformMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
End Sub

Public Sub PerformMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

Public Sub PerformMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseMove(Button, Shift, X, Y)
End Sub

Public Function PerformKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim helper As ReturnInteger
    Set helper = New ReturnInteger
    helper.Value = KeyCode
    RaiseEvent KeyDown(helper, Shift)
    PerformKeyDown = helper.Value
End Function

' Raises KeyUp with a mutable KeyCode helper and returns the post-handler key code.
Public Function PerformKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim helper As ReturnInteger
    Set helper = New ReturnInteger
    helper.Value = KeyCode
    RaiseEvent KeyUp(helper, Shift)
    PerformKeyUp = helper.Value
End Function

' Raises KeyPress with a mutable KeyAscii helper and returns the post-handler value
' (0 if the handler swallowed the character).
Public Function PerformKeyPress(ByVal KeyAscii As Integer) As Integer
    Dim helper As ReturnInteger
    Set helper = New ReturnInteger
    helper.Value = KeyAscii
    RaiseEvent KeyPress(helper)
    PerformKeyPress = helper.Value
End Function

Public Function PerformExit() As Boolean
    Dim cancel As ReturnBoolean
    Set cancel = New ReturnBoolean
    RaiseEvent [Exit](cancel)
    PerformExit = cancel.Value
End Function

' Raises the focus-enter event when the control gains focus (no readback).
Public Sub PerformEnter()
    RaiseEvent Enter
End Sub

' Raises BeforeUpdate with a mutable Cancel helper and returns whether the handler
' cancelled the update (True = veto).
Public Function PerformBeforeUpdate() As Boolean
    Dim cancel As ReturnBoolean
    Set cancel = New ReturnBoolean
    RaiseEvent BeforeUpdate(cancel)
    PerformBeforeUpdate = cancel.Value
End Function

' Raises AfterUpdate after a committed update (no args, no readback).
Public Sub PerformAfterUpdate()
    RaiseEvent AfterUpdate
End Sub

' Raises BeforeDropOrPaste with a mutable Cancel helper and returns whether the handler
' cancelled the paste (True = cancel). Action 2 = fmActionPaste; IOxControl_OnPaste
' honors the returned veto before inserting text.
Public Function PerformBeforeDropOrPaste(ByVal Action As Integer, ByVal Shift As Integer) As Boolean
    Dim cancel As ReturnBoolean
    Set cancel = New ReturnBoolean
    RaiseEvent BeforeDropOrPaste(cancel, Action, Shift)
    PerformBeforeDropOrPaste = cancel.Value
End Function

' --- IOxControl reducer input surface (delegates to the concrete Perform*) ---
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = OX_BUTTON_LEFT And mScroller.Holds(X - OX_EDGE, Y - OX_EDGE) Then
        mPressOnBar = True
        If mScroller.AskPress(X - OX_EDGE, Y - OX_EDGE) Then DoScroll
        Exit Sub
    End If
    If Button = OX_BUTTON_LEFT Then
        If (Shift And OX_SHIFT_MASK) <> 0 Then
            MoveCaretTo IndexFromPoint(X, Y), True
        Else
            CollapseSelection IndexFromPoint(X, Y)
        End If
        mGoalX = -1
    End If
    PerformMouseDown Button, Shift, X, Y
End Sub

Private Property Get IOxRepeat_RepeatDelay() As Long
    IOxRepeat_RepeatDelay = mScroller.RepeatDelay
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If mScroller.AskRepeat(X - OX_EDGE, Y - OX_EDGE) Then DoScroll
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mPressOnBar And Button = OX_BUTTON_LEFT Then
        mPressOnBar = False
        mScroller.Release
        Exit Sub
    End If
    PerformMouseUp Button, Shift, X, Y
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mPointerOnBar = mPressOnBar Or mScroller.Holds(X - OX_EDGE, Y - OX_EDGE)
    If mPressOnBar Then
        If mScroller.AskDrag(X - OX_EDGE, Y - OX_EDGE) Then DoScroll
        Exit Sub
    End If
    If (Button And OX_BUTTON_LEFT) <> 0 Then
        MoveCaretTo IndexFromPoint(X, Y), True
    End If
    PerformMouseMove Button, Shift, X, Y
End Sub

' A TextBox does not fire Click (only CheckBox/Label/CommandButton do); the reducer never
' calls OnClick on a TextBox, but the interface requires the member, so it is a no-op.
Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    ' The second of two quick presses on the bar is one more press.
    If mScroller.Holds(X - OX_EDGE, Y - OX_EDGE) Then
        IOxControl_OnMouseDown 1, 0, X, Y
        Exit Function
    End If
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent DblClick(Cancel)
    IOxControl_OnDblClick = Cancel.Value
End Function

Private Sub IOxControl_OnClick()
End Sub

' Keyboard + focus surface. A TextBox raises keys, inserts typed characters (KeyPress then
' Change), and runs the two-stage focus-out validation when a typed edit left it dirty.
Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Post As Integer
    Post = PerformKeyDown(KeyCode, Shift)
    IOxControl_OnKeyDown = Post
    If Post = 0 Then Exit Function

    Dim ExtendSelection As Boolean
    ExtendSelection = ((Shift And OX_SHIFT_MASK) <> 0)
    If Post <> OX_KEY_UP And Post <> OX_KEY_DOWN And Post <> OX_KEY_PAGE_UP And Post <> OX_KEY_PAGE_DOWN Then mGoalX = -1

    Select Case Post
        Case OX_KEY_UP
            MoveCaretLines -1, ExtendSelection
        Case OX_KEY_DOWN
            MoveCaretLines 1, ExtendSelection
        Case OX_KEY_PAGE_UP
            MoveCaretLines -VisibleLines(), ExtendSelection
        Case OX_KEY_PAGE_DOWN
            MoveCaretLines VisibleLines(), ExtendSelection
        Case OX_KEY_TAB
            If mMultiLine And mTabKeyBehavior And (Shift And Not OX_CTRL_MASK) = 0 Then
                InsertText vbTab
                mCore.TookKey = True
            End If
        Case OX_KEY_BACKSPACE
            DeleteBack
        Case OX_KEY_DELETE
            DeleteForward
        Case OX_KEY_LEFT
            If SelectionLength() > 0 And Not ExtendSelection Then
                MoveCaretTo SelectionStart(), False
            Else
                MoveCaretTo PreviousTextBoundary(mCaret), ExtendSelection
            End If
        Case OX_KEY_RIGHT
            If SelectionLength() > 0 And Not ExtendSelection Then
                MoveCaretTo SelectionStart() + SelectionLength(), False
            Else
                MoveCaretTo NextTextBoundary(mCaret), ExtendSelection
            End If
        Case OX_KEY_HOME
            If mMultiLine And (Shift And OX_CTRL_MASK) = 0 Then
                MoveCaretTo LineStartFor(mCaret), ExtendSelection
            Else
                MoveCaretTo 0, ExtendSelection
            End If
        Case OX_KEY_END
            If mMultiLine And (Shift And OX_CTRL_MASK) = 0 Then
                MoveCaretTo LineEndFor(mCaret), ExtendSelection
            Else
                MoveCaretTo TextLength(), ExtendSelection
            End If
        Case OX_KEY_ENTER
            ' Without EnterKeyBehavior the key is the form's, and Ctrl+Enter makes the new line.
            If mMultiLine And (mEnterKeyBehavior Or (Shift And OX_CTRL_MASK) <> 0) Then
                InsertText vbCrLf
                mCore.TookKey = True
            End If
        Case OX_KEY_ESCAPE
            CancelPendingEdit
        Case OX_KEY_A
            If (Shift And OX_CTRL_MASK) <> 0 Then SelectAll
        Case OX_KEY_Z
            If (Shift And OX_CTRL_MASK) <> 0 Then Undo
        Case OX_KEY_Y
            If (Shift And OX_CTRL_MASK) <> 0 Then Redo
    End Select
End Function

Private Sub CancelPendingEdit()
    If Not mEditDirty Then Exit Sub
    Dim Changed As Boolean
    Changed = (mCore.DisplayText <> mEditOriginalText)
    mEditDirty = False
    mCore.DisplayText = mEditOriginalText
    ClampSelectionToText
    EnsureCaretVisible
    If Changed Then mCore.KeepCell
    mCore.Changed = False
    If Changed Then RaiseEvent Change
End Sub

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    IOxControl_OnKeyUp = PerformKeyUp(KeyCode, Shift)
End Function

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
    ' KeyPress fires before the value changes. A handler may swallow the character by setting
    ' KeyAscii.Value = 0 (then nothing inserts, no Change) or remap it to another code; otherwise
    ' the character inserts and raises Change. (Multi-char input bypasses the per-char KeyPress
    ' remap and inserts verbatim -- KeyPress is a single-character event.)
    If Len(Text) = 0 Then Exit Sub
    Dim Post As Integer
    Post = PerformKeyPress(AscW(Left$(Text, 1)))
    If Post = 0 Then Exit Sub
    If Len(Text) = 1 Then
        InsertText ChrW$(Post)
    Else
        InsertText Text
    End If
End Sub

Private Sub IOxControl_OnEnter()
    If Not mFocused Then
        mFocused = True
        mCore.MarkDirty
    End If
    PerformEnter
End Sub

Private Function IOxControl_OnExit() As Boolean
    IOxControl_OnExit = PerformExit()
    If Not IOxControl_OnExit Then
        If mFocused Then
            mFocused = False
            mCore.MarkDirty
        End If
    End If
End Function

Private Function IOxControl_OnBeforeUpdate() As Boolean
    IOxControl_OnBeforeUpdate = PerformBeforeUpdate()
End Function

Private Sub IOxControl_OnAfterUpdate()
    PerformAfterUpdate
    mEditDirty = False
End Sub

Private Property Get IOxControl_IsDirty() As Boolean
    IOxControl_IsDirty = mEditDirty
End Property

Private Property Get IOxControl_IsDefault() As Boolean
    IOxControl_IsDefault = False
End Property

Private Property Get IOxControl_IsCancel() As Boolean
    IOxControl_IsCancel = False
End Property

Private Property Get IOxControl_AcceleratorKey() As String
    IOxControl_AcceleratorKey = ""
End Property

' A TextBox never self-activates on Space/Enter; Enter falls through to the form default button.
Private Function IOxControl_TryKeyboardActivate(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal HasDefaultButton As Boolean) As Boolean
    IOxControl_TryKeyboardActivate = False
End Function

' Clipboard / drag-drop paste: BeforeDropOrPaste fires before the value changes; a veto
' (Cancel=True) suppresses the insert + Change. Returns True (a TextBox is a text paste target).
Private Function IOxControl_OnPaste(ByVal Text As String, ByVal Action As Integer, ByVal Shift As Integer) As Boolean
    If Not mCore.AcceptsPaste Then
        IOxControl_OnPaste = False
        Exit Function
    End If
    If Not PerformBeforeDropOrPaste(Action, Shift) Then
        If Not mMultiLine Then Text = mCore.FirstLine(Text)
        InsertText Text
    End If
    IOxControl_OnPaste = True
End Function

Private Function IOxControl_OnCopy() As String
    If Len(mCore.MaskChar) = 0 Then IOxControl_OnCopy = ChosenText()
End Function

Private Function IOxControl_OnCut() As String
    If Len(mCore.MaskChar) > 0 Or mCore.Locked Then Exit Function
    IOxControl_OnCut = ChosenText()
    If Len(IOxControl_OnCut) > 0 Then ReplaceSelection "", True
End Function

' --- The clipboard in code. Copy and Cut take the selected text. ---
Public Sub Copy()
    Dim Text As String
    Text = IOxControl_OnCopy()
    If Len(Text) > 0 Then mCore.PutOnClipboard Text
End Sub

Public Sub Cut()
    Dim Text As String
    Text = IOxControl_OnCut()
    If Len(Text) > 0 Then mCore.PutOnClipboard Text
End Sub

Public Sub Paste()
    Dim Text As String
    If mCore.TakeFromClipboard(Text) Then IOxControl_OnPaste Text, fmActionPaste, 0
End Sub

Public Property Get CanPaste() As Boolean
    Dim Text As String
    If Not mCore.Locked Then CanPaste = mCore.TakeFromClipboard(Text)
End Property

' A TextBox neither fires Click nor shows a pressed visual (it takes capture + the caret).
Private Property Get IOxControl_SupportsClick() As Boolean
    IOxControl_SupportsClick = mCore.SupportsClick
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
    IOxControl_HasPressedVisual = mCore.HasPressedVisual
End Property

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "textbox"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = mCore.ShownText
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
    IOxControl_AccessibilitySelected = (SelectionLength() > 0)
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
    IOxControl_AccessibilitySelectionStart = SelectionStart()
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
    IOxControl_AccessibilitySelectionLength = SelectionLength()
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
    IOxControl_AccessibilitySelectionText = Mid$(mCore.ShownText, SelectionStart() + 1, SelectionLength())
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "text,value,selection"
    If mMultiLine Then IOxControl_AccessibilityPatterns = "text,value,selection,multiline"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = 0
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = 0
End Property

' --- IControl members common to every control (native, round 14) ---
Public Property Get Tag() As String
    Tag = mCore.Tag
End Property
Public Property Let Tag(ByVal Value As String)
    mCore.Tag = Value
End Property

Public Property Get ControlTipText() As String
    ControlTipText = mCore.ControlTipText
End Property
Public Property Let ControlTipText(ByVal Value As String)
    mCore.ControlTipText = Value
End Property

Public Property Get HelpContextID() As Long
    HelpContextID = mCore.HelpContextID
End Property
Public Property Let HelpContextID(ByVal Value As Long)
    mCore.HelpContextID = Value
End Property

Public Property Get TabStop() As Boolean
    TabStop = mCore.TabStop
End Property
Public Property Let TabStop(ByVal Value As Boolean)
    mCore.TabStop = Value
End Property

Public Property Get TabIndex() As Integer
    TabIndex = mCore.TabIndexValue
End Property
Public Property Let TabIndex(ByVal Value As Integer)
    mCore.TabIndexValue = Value
End Property

Public Property Get Font() As Font
    Set Font = mCore.FontObject()
End Property
Public Property Set Font(ByVal Value As Font)
    mCore.FontObject().Assign Value
End Property

Public Sub SetFocus()
    mCore.SetFocus
End Sub

Public Property Get BackColor() As Long
    BackColor = mCore.BackColorValue
End Property
Public Property Let BackColor(ByVal Value As Long)
    mCore.BackColor = Value
End Property

Public Property Get ForeColor() As Long
    ForeColor = mCore.ForeColorValue
End Property
Public Property Let ForeColor(ByVal Value As Long)
    mCore.ForeColor = Value
End Property

Public Property Get BorderColor() As Long
    BorderColor = mCore.BorderColorValue
End Property
Public Property Let BorderColor(ByVal Value As Long)
    mCore.BorderColor = Value
End Property

Public Property Get BorderStyle() As fmBorderStyle
    BorderStyle = mCore.BorderStyle
End Property
Public Property Let BorderStyle(ByVal Value As fmBorderStyle)
    mCore.BorderStyle = Value
End Property

Public Property Get SpecialEffect() As fmSpecialEffect
    SpecialEffect = mCore.SpecialEffect
End Property
Public Property Let SpecialEffect(ByVal Value As fmSpecialEffect)
    mCore.SpecialEffect = Value
End Property

Public Property Get ControlSource() As String
    ControlSource = mCore.ControlSource
End Property
Public Property Let ControlSource(ByVal Value As String)
    mCore.ControlSource = Value
End Property

Private Sub IOxCellBound_TakeRows(ByVal Value As Variant)
End Sub

Private Property Get IOxCellBound_CellValue() As Variant
    IOxCellBound_CellValue = mCore.DisplayText
End Property

Private Function IOxCellBound_TakeCell(ByVal Value As Variant) As Boolean
    If mCore.DisplayText = Value & "" Then Exit Function
    mCore.DisplayText = Value & ""
    ClampSelectionToText
    EnsureCaretVisible
    IOxCellBound_TakeCell = True
End Function

Private Sub IOxCellBound_RaiseChange()
    RaiseEvent Change
End Sub

' --- Members of IControl and of the control's own interface that need nothing of the class itself ---
Public Sub Move(Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant, Optional ByVal Layout As Variant)
    If Not IsMissing(Left) Then Me.Left = Left
    If Not IsMissing(Top) Then Me.Top = Top
    If Not IsMissing(Width) Then Me.Width = Width
    If Not IsMissing(Height) Then Me.Height = Height
End Sub

Public Sub ZOrder(Optional ByVal zPosition As Variant)
    mCore.SendTo zPosition
End Sub

Public Property Get Parent() As Object
    Set Parent = mCore.Container
End Property

' --- On a worksheet: what the sheet knows of the control ---
Public Property Get LinkedCell() As String
    LinkedCell = mCore.SheetValue("LinkedCell")
End Property
Public Property Let LinkedCell(ByVal Value As String)
    mCore.PutSheetValue "LinkedCell", Value
End Property
Public Property Get ListFillRange() As String
    ListFillRange = mCore.SheetValue("ListFillRange")
End Property
Public Property Let ListFillRange(ByVal Value As String)
    mCore.PutSheetValue "ListFillRange", Value
End Property
Public Property Get Placement() As Variant
    Placement = mCore.SheetValue("Placement")
End Property
Public Property Let Placement(ByVal Value As Variant)
    mCore.PutSheetValue "Placement", Value
End Property
Public Property Get PrintObject() As Boolean
    PrintObject = mCore.SheetValue("PrintObject")
End Property
Public Property Let PrintObject(ByVal Value As Boolean)
    mCore.PutSheetValue "PrintObject", Value
End Property
Public Property Get AutoLoad() As Boolean
    AutoLoad = mCore.SheetValue("AutoLoad")
End Property
Public Property Let AutoLoad(ByVal Value As Boolean)
    mCore.PutSheetValue "AutoLoad", Value
End Property
Public Property Get TopLeftCell() As Object
    Set TopLeftCell = mCore.SheetValue("TopLeftCell")
End Property
Public Property Get BottomRightCell() As Object
    Set BottomRightCell = mCore.SheetValue("BottomRightCell")
End Property
Public Sub BringToFront()
    mCore.CallSheet "BringToFront"
End Sub
Public Sub SendToBack()
    mCore.CallSheet "SendToBack"
End Sub
Public Sub Activate()
    mCore.CallSheet "Activate"
End Sub
Public Sub [Select]()
    mCore.CallSheet "Select"
End Sub
Public Sub Delete()
    mCore.CallSheet "Delete"
End Sub

Public Property Get Object() As Object
    Set Object = Me
End Property

Public Property Get FontName() As String
    FontName = mCore.FontObject().Name
End Property
Public Property Let FontName(ByVal Value As String)
    mCore.FontObject().Name = Value
End Property

Public Property Get FontSize() As Currency
    FontSize = mCore.FontObject().Size
End Property
Public Property Let FontSize(ByVal Value As Currency)
    mCore.FontObject().Size = Value
End Property

Public Property Get FontBold() As Boolean
    FontBold = mCore.FontObject().Bold
End Property
Public Property Let FontBold(ByVal Value As Boolean)
    mCore.FontObject().Bold = Value
End Property

Public Property Get FontItalic() As Boolean
    FontItalic = mCore.FontObject().Italic
End Property
Public Property Let FontItalic(ByVal Value As Boolean)
    mCore.FontObject().Italic = Value
End Property

Public Property Get FontUnderline() As Boolean
    FontUnderline = mCore.FontObject().Underline
End Property
Public Property Let FontUnderline(ByVal Value As Boolean)
    mCore.FontObject().Underline = Value
End Property

Public Property Get FontStrikethru() As Boolean
    FontStrikethru = mCore.FontObject().Strikethrough
End Property
Public Property Let FontStrikethru(ByVal Value As Boolean)
    mCore.FontObject().Strikethrough = Value
End Property

Public Property Get FontWeight() As Integer
    FontWeight = mCore.FontObject().Weight
End Property
Public Property Let FontWeight(ByVal Value As Integer)
    mCore.FontObject().Weight = Value
End Property

Public Property Get AutoSize() As Boolean
    AutoSize = mCore.AutoSize
End Property
Public Property Let AutoSize(ByVal Value As Boolean)
    mCore.AutoSize = Value
End Property

Public Property Get BackStyle() As Long
    BackStyle = mCore.BackStyle
End Property
Public Property Let BackStyle(ByVal Value As Long)
    mCore.BackStyle = Value
End Property

Public Property Get Locked() As Boolean
    Locked = mCore.Locked
End Property
Public Property Let Locked(ByVal Value As Boolean)
    mCore.Locked = Value
End Property

Public Property Get TextAlign() As Long
    TextAlign = mCore.TextAlign
End Property
Public Property Let TextAlign(ByVal Value As Long)
    mCore.TextAlign = Value
End Property

Public Property Get MousePointer() As Long
    MousePointer = mCore.PointerValue
End Property
Public Property Let MousePointer(ByVal Value As Long)
    mCore.MousePointer = Value
End Property

Public Property Get MouseIcon() As Variant
    Set MouseIcon = mCore.MouseIcon
End Property
Public Property Let MouseIcon(ByVal Value As Variant)
    mCore.SetMouseIcon Value
End Property
Public Property Set MouseIcon(ByVal Value As Variant)
    mCore.SetMouseIcon Value
End Property

' --- Kept, without an effect yet ---
Public Property Get IMEMode() As Long
    IMEMode = mIMEMode
End Property
Public Property Let IMEMode(ByVal Value As Long)
    mIMEMode = Value
End Property

Public Property Get AutoTab() As Boolean
    AutoTab = mAutoTab
End Property
Public Property Let AutoTab(ByVal Value As Boolean)
    mAutoTab = Value
End Property

Public Property Get AutoWordSelect() As Boolean
    AutoWordSelect = mAutoWordSelect
End Property
Public Property Let AutoWordSelect(ByVal Value As Boolean)
    mAutoWordSelect = Value
End Property

Public Property Get SelectionMargin() As Boolean
    SelectionMargin = mSelectionMargin
End Property
Public Property Let SelectionMargin(ByVal Value As Boolean)
    If mSelectionMargin = Value Then Exit Property
    mSelectionMargin = Value
    mCore.MarkDirty
End Property

Private Function TextInsetLeft() As Single
    TextInsetLeft = OX_TEXT_INSET
    If mSelectionMargin Then TextInsetLeft = TextInsetLeft + OX_SELECTION_MARGIN
End Function

Public Property Get DragBehavior() As Long
    DragBehavior = mDragBehavior
End Property
Public Property Let DragBehavior(ByVal Value As Long)
    mDragBehavior = Value
End Property

Public Property Get ScrollBars() As Long
    ScrollBars = mScrollBars
End Property
Public Property Let ScrollBars(ByVal Value As Long)
    If Value < 0 Or Value > 3 Then Err.Raise 380, "CalcForms", "Could not set the ScrollBars property. Invalid property value."
    mScrollBars = Value
    mCore.MarkDirty
End Property

Public Property Get IntegralHeight() As Boolean
    IntegralHeight = mIntegralHeight
End Property
Public Property Let IntegralHeight(ByVal Value As Boolean)
    mIntegralHeight = Value
End Property

Public Property Get WordWrap() As Boolean
    WordWrap = mWordWrap
End Property
Public Property Let WordWrap(ByVal Value As Boolean)
    mWordWrap = Value
    mCore.MarkDirty
End Property

Public Property Get MaxLength() As Long
    MaxLength = mMaxLength
End Property
Public Property Let MaxLength(ByVal Value As Long)
    mMaxLength = Value
End Property

Public Property Get PasswordChar() As String
    PasswordChar = mCore.MaskChar
End Property
Public Property Let PasswordChar(ByVal Value As String)
    mCore.MaskChar = Value
End Property

Public Property Get EnterKeyBehavior() As Boolean
    EnterKeyBehavior = mEnterKeyBehavior
End Property
Public Property Let EnterKeyBehavior(ByVal Value As Boolean)
    mEnterKeyBehavior = Value
End Property

Public Property Get TabKeyBehavior() As Boolean
    TabKeyBehavior = mTabKeyBehavior
End Property
Public Property Let TabKeyBehavior(ByVal Value As Boolean)
    mTabKeyBehavior = Value
End Property

Public Property Get EnterFieldBehavior() As Long
    EnterFieldBehavior = mEnterFieldBehavior
End Property
Public Property Let EnterFieldBehavior(ByVal Value As Long)
    mEnterFieldBehavior = Value
End Property

Public Property Get TextLength() As Long
    TextLength = Len(mCore.DisplayText)
End Property

Public Property Get LineCount() As Long
    LayOutLines
    LineCount = mLines
    If Not mMultiLine Then LineCount = 1
End Property

Public Property Get CurLine() As Long
    LayOutLines
    If mMultiLine Then CurLine = LineOf(mCaret)
End Property
Public Property Let CurLine(ByVal Value As Long)
    LayOutLines
    If Not mMultiLine Or Value < 0 Or Value >= mLines Then Err.Raise 440, "CalcForms", "Automation error"
    CollapseSelection mLineStart(Value)
End Property

' Where the caret is from the box's corner, in hundredths of a millimeter of whole pixels. As in Excel 16.0.20729, setting CurX
' puts the caret in the first line, wherever it was.
Public Property Get CurX() As Long
    If mMultiLine Then
        LayOutLines
        CurX = Himetric(TextInsetLeft() + LineX(LineOf(mCaret), mCaret) - mScrollX)
    Else
        CurX = Himetric(TextInsetLeft() + AlignOffset() + CaretX(mCaret) - mScrollX)
    End If
End Property
Public Property Let CurX(ByVal Value As Long)
    Dim X As Single
    X = Value * 72 / 2540 - TextInsetLeft() + mScrollX
    If mMultiLine Then
        LayOutLines
        CollapseSelection LineIndexFromX(0, X)
    Else
        CollapseSelection mTextService.IndexFromX(mCore, X - AlignOffset(), TextLength())
    End If
    mGoalX = -1
End Property

Public Property Get CurY() As Long
    Dim Line As Long
    If mMultiLine Then
        LayOutLines
        Line = LineOf(mCaret) - mTopLine
    End If
    CurY = Himetric(OX_TEXT_INSET_Y + Line * LineHeight())
End Property

' Where Up and Down keep the caret.
Public Property Get CurTargetX() As Long
    If mGoalX < 0 Or Not mMultiLine Then
        CurTargetX = CurX
    Else
        CurTargetX = Himetric(TextInsetLeft() + mGoalX - mScrollX)
    End If
End Property

Private Function Himetric(ByVal Points As Single) As Long
    Himetric = Int(CLng(Points * 96 / 72) * 2540 / 96)
End Function

' The Tab key entered the box.
Public Sub EnteredByTab()
    If mEnterFieldBehavior = 0 Then SelectAll
End Sub
