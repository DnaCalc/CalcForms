Option Explicit
Implements IOxControl
Implements IOxRepeat

' Pictures to choose from, side by side in lines of Columns items, with headings, lines and rows over
' the whole width between them. The control fills a window or a place that its owner opens; the owner
' closes it after Chosen or Leave.
'
' Everything that is added has a number from 0, headings and lines too.

Public Enum exCaptionPlace
    exCaptionNone = 0 ' the caption only names the picture, and is its tip unless it has another
    exCaptionOver = 1 ' in the middle of the picture
    exCaptionBelow = 2
End Enum

' The person chose the item or row with this key.
Public Event Chosen(ByVal Key As String)
' Another item is marked, by the pointer or a key: ListIndex says which. A preview follows this.
Public Event Change()
' Escape, or the Left key at the first item.
Public Event Leave(ByVal Way As exMenuWay)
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
Private Const KEY_UP As Integer = 38
Private Const KEY_RIGHT As Integer = 39
Private Const KEY_DOWN As Integer = 40

Private Const PAD As Single = 3
Private Const ROW_HIGH As Single = 16.5
Private Const LINE_HIGH As Single = 5.25
Private Const PICTURE_SIDE As Single = 12
Private Const TEXT_LEFT As Single = 21.75
Private Const CAPTION_HIGH As Single = 12
Private Const ITEM_PAD As Single = 2.25 ' around a picture, for the mark
Private Const BAR As Single = 12.75

Private Enum PartKind
    partItem = 0
    partRow = 1
    partHeading = 2
    partLine = 3
End Enum

Private Type GalleryPart
    Kind As PartKind
    Key As String
    Caption As String
    Tip As String
    Picture As OxPicture
    TextPart As Long ' the core's text part, 0 for none
    X As Single
    Y As Single
    Wide As Single
    High As Single
End Type

Private mCore As OxControlCore
Private mBars As OxScroller
Private mParts() As GalleryPart
Private mCount As Long
Private mTexts As Collection
Private mColumns As Long
Private mItemWidth As Single
Private mItemHeight As Single
Private mCaptions As exCaptionPlace
Private mHeight As Single ' of everything
Private mLaidOut As Boolean
Private mIndex As Long
Private mCurrent As Long
Private mByPointer As Boolean
Private mAcross As Single ' where Up and Down go along
Private mBarPress As Boolean
Private mFocused As Boolean
Private mSeek As Boolean ' the marked item is to be in view at the next drawing, whatever the size is then

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    mCore.TracksPointer = True
    Set mBars = New OxScroller
    mBars.Bars = 2
    mBars.Keep = 0
    mBars.LineStep = ROW_HIGH
    mColumns = 7
    mItemWidth = 48
    mItemHeight = 36
    Clear
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' --- What it holds ---
Public Sub Clear()
    mCount = 0
    ReDim mParts(0 To 31)
    Set mTexts = New Collection
    mTexts.Add ""
    mCore.SetTextParts mTexts
    mIndex = -1
    mCurrent = -1
    mBars.MoveBy 0, -mBars.Top
    Changed
End Sub

' Picture: what LoadPicture or an Image's Picture gives. Gives the item's number.
Public Function AddItem(ByVal Key As String, ByVal Caption As String, Optional ByVal Picture As Variant, _
        Optional ByVal Tip As String) As Long
    AddItem = NewPart(partItem, Key, Caption, Picture)
    mParts(AddItem).Tip = Tip
End Function

' A row over the whole width, such as "New Table Style...".
Public Function AddRow(ByVal Key As String, ByVal Caption As String, Optional ByVal Picture As Variant) As Long
    AddRow = NewPart(partRow, Key, Caption, Picture)
End Function

Public Function AddHeading(ByVal Caption As String) As Long
    AddHeading = NewPart(partHeading, "", Caption)
End Function

Public Function AddLine() As Long
    AddLine = NewPart(partLine, "", "")
End Function

Private Function NewPart(ByVal Kind As PartKind, ByVal Key As String, ByVal Caption As String, _
        Optional ByVal Picture As Variant) As Long
    Dim Fresh As GalleryPart, Reader As OxPicture
    If mCount > UBound(mParts) Then ReDim Preserve mParts(0 To mCount * 2 - 1)
    mParts(mCount) = Fresh
    With mParts(mCount)
        .Kind = Kind
        .Key = Key
        .Caption = Caption
        If Len(Caption) > 0 Then
            mTexts.Add Caption
            .TextPart = mTexts.Count - 1
        End If
        If Not IsMissing(Picture) Then
            Set Reader = New OxPicture
            Set .Picture = Reader.Read(Picture)
        End If
    End With
    NewPart = mCount
    mCount = mCount + 1
    mCore.SetTextParts mTexts
    Changed
End Function

Private Sub CheckItem(ByVal Index As Long)
    If Index < 0 Or Index >= mCount Then Err.Raise 9
End Sub

Public Property Get ItemCount() As Long
    ItemCount = mCount
End Property

Public Property Get ItemKey(ByVal Index As Long) As String
    CheckItem Index
    ItemKey = mParts(Index).Key
End Property

Public Property Get ItemCaption(ByVal Index As Long) As String
    CheckItem Index
    ItemCaption = mParts(Index).Caption
End Property

' The place of an item, in points of the control: for a window beside it, and for tests.
Public Property Get ItemLeft(ByVal Index As Long) As Single
    CheckItem Index
    LayOut
    ItemLeft = mParts(Index).X
End Property

Public Property Get ItemTop(ByVal Index As Long) As Single
    CheckItem Index
    LayOut
    ItemTop = mParts(Index).Y - mBars.Top
End Property

' The marked item, -1 for none.
Public Property Get ListIndex() As Long
    ListIndex = mIndex
End Property
Public Property Let ListIndex(ByVal Value As Long)
    CheckChoice Value, "ListIndex"
    If Value < 0 Then MarkItem Value Else GoToItem Value, True
End Property

' The item in use now, which keeps a frame of its own; -1 for none.
Public Property Get Current() As Long
    Current = mCurrent
End Property
Public Property Let Current(ByVal Value As Long)
    CheckChoice Value, "Current"
    mCurrent = Value
    mCore.MarkDirty
End Property

Private Sub CheckChoice(ByVal Value As Long, ByVal Name As String)
    If Value >= 0 And Value < mCount Then
        If CanChoose(Value) Then Exit Sub
    ElseIf Value = -1 Then
        Exit Sub
    End If
    Err.Raise 380, "CalcFormsExtra", "Could not set the " & Name & " property. Invalid property value"
End Sub

' --- How it lies ---
Public Property Get Columns() As Long
    Columns = mColumns
End Property
Public Property Let Columns(ByVal Value As Long)
    If Value < 1 Then Err.Raise 380, "CalcFormsExtra", "Could not set the Columns property. Invalid property value"
    mColumns = Value
    Changed
End Property

' The room of an item, with the mark around its picture and, with exCaptionBelow, its caption.
Public Property Get ItemWidth() As Single
    ItemWidth = mItemWidth
End Property
Public Property Let ItemWidth(ByVal Value As Single)
    If Value <= 0 Then Err.Raise 380, "CalcFormsExtra", "Could not set the ItemWidth property. Invalid property value"
    mItemWidth = Value
    Changed
End Property

Public Property Get ItemHeight() As Single
    ItemHeight = mItemHeight
End Property
Public Property Let ItemHeight(ByVal Value As Single)
    If Value <= 0 Then Err.Raise 380, "CalcFormsExtra", "Could not set the ItemHeight property. Invalid property value"
    mItemHeight = Value
    Changed
End Property

Public Property Get Captions() As exCaptionPlace
    Captions = mCaptions
End Property
Public Property Let Captions(ByVal Value As exCaptionPlace)
    If Value < exCaptionNone Or Value > exCaptionBelow Then
        Err.Raise 380, "CalcFormsExtra", "Could not set the Captions property. Invalid property value"
    End If
    mCaptions = Value
    Changed
End Property

Private Sub Changed()
    mLaidOut = False
    mCore.MarkDirty
End Sub

Private Sub LayOut()
    Dim I As Long, Column As Long, Y As Single, Wide As Single
    If mLaidOut Then Exit Sub
    mLaidOut = True
    Wide = mColumns * mItemWidth
    Y = PAD
    For I = 0 To mCount - 1
        With mParts(I)
            If .Kind = partItem Then
                If Column = mColumns Then
                    Column = 0
                    Y = Y + mItemHeight
                End If
                .X = PAD + Column * mItemWidth
                .Wide = mItemWidth
                .High = mItemHeight
                .Y = Y
                Column = Column + 1
            Else
                If Column > 0 Then Y = Y + mItemHeight
                Column = 0
                .X = PAD
                .Wide = Wide
                .High = IIf(.Kind = partLine, LINE_HIGH, ROW_HIGH)
                .Y = Y
                Y = Y + .High
            End If
        End With
    Next I
    If Column > 0 Then Y = Y + mItemHeight
    mHeight = Y + PAD
End Sub

' The size that shows everything. A lower control scrolls, and needs BarWidth more beside the items.
Public Property Get BestWidth() As Single
    BestWidth = mColumns * mItemWidth + PAD * 2
End Property

Public Property Get BestHeight() As Single
    LayOut
    BestHeight = mHeight
End Property

Public Property Get BarWidth() As Single
    BarWidth = BAR
End Property

Private Sub PlaceBars()
    LayOut
    mBars.Place mCore.Width, mCore.Height
    mBars.ContentHeight = mHeight
    mBars.MoveBy 0, 0
    If mSeek And mIndex >= 0 Then ShowItem mIndex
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

' With the heading right above the item, where there is one.
Private Sub ShowItem(ByVal Index As Long)
    Dim Y As Single
    Y = mParts(Index).Y
    If FirstOfLine(Index) > 0 Then
        If mParts(FirstOfLine(Index) - 1).Kind = partHeading Then Y = Y - ROW_HIGH
    End If
    If Y <= PAD Then Y = 0
    If mBars.AskView(0, Y, 1, mParts(Index).Y + mParts(Index).High - Y + PAD) Then mBars.MoveBy 0, mBars.PossibleY
End Sub

Private Function FirstOfLine(ByVal Index As Long) As Long
    FirstOfLine = Index
    Do While FirstOfLine > 0
        If mParts(FirstOfLine - 1).Y <> mParts(Index).Y Then Exit Do
        FirstOfLine = FirstOfLine - 1
    Loop
End Function

' --- Painting ---
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, I As Long, PartY As Single
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    PlaceBars
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    Surface.FillRect X, Y, W, H, Face(), 255
    For I = 0 To mCount - 1
        PartY = Y + mParts(I).Y - mBars.Top
        If PartY >= Y + H Then Exit For
        If PartY + mParts(I).High > Y Then PaintPart Surface, I, X + mParts(I).X, PartY
    Next I
    mBars.Paint Surface, X, Y
    mSeek = False
    Surface.StrokeRect X, Y, W, H, OxThemeBorderColor(), 255, 0.75
    Surface.CloseNode
End Sub

Private Function Face() As Long
    Face = OxThemeFaceColor(oxControlTextBox, False, True)
End Function

Private Function IsMarked(ByVal Index As Long) As Boolean
    If Index = mIndex Then IsMarked = Not mByPointer Or mCore.PointerInside
End Function

Private Sub PaintPart(ByVal Surface As OxSceneBuilder, ByVal Index As Long, ByVal X As Single, ByVal Y As Single)
    Dim Ink As Long
    With mParts(Index)
        Ink = OxThemeTextColor(oxControlLabel, True)
        Select Case .Kind
            Case partItem
                PaintItem Surface, Index, X, Y
            Case partLine
                Surface.FillRect X, Y + LINE_HIGH / 2 - 0.375, .Wide, 0.75, ExLineColor(), 255
            Case partHeading
                Surface.FillRect X, Y + 0.75, .Wide, .High - 1.5, ExQuietColor(), 255
                PaintText Surface, .TextPart, X + PAD, Y, .Wide - PAD, .High, "left", Ink
            Case partRow
                If IsMarked(Index) Then
                    Surface.FillRect X, Y, .Wide, .High, OxThemeSelectionBackColor(), 255
                    Ink = OxThemeSelectionTextColor()
                End If
                If Not .Picture Is Nothing Then
                    OxPaintPicture Surface, .Picture, X + 2.25, Y + (.High - PICTURE_SIDE) / 2, PICTURE_SIDE, PICTURE_SIDE, 3, 2, False
                End If
                PaintText Surface, .TextPart, X + TEXT_LEFT - PAD, Y, .Wide - TEXT_LEFT, .High, "left", Ink
        End Select
    End With
End Sub

' The mark stands around the picture, so that the picture's own colors stay as they are.
Private Sub PaintItem(ByVal Surface As OxSceneBuilder, ByVal Index As Long, ByVal X As Single, ByVal Y As Single)
    Dim W As Single, H As Single, Ink As Long, PictureHigh As Single
    With mParts(Index)
        W = .Wide
        H = .High
        If IsMarked(Index) Then Surface.FillRect X, Y, W, H, OxThemeSelectionBackColor(), 255
        If Index = mCurrent Then Surface.StrokeRect X + 0.375, Y + 0.375, W - 0.75, H - 0.75, OxThemeFocusAdornerColor(), 255, 1.5
        PictureHigh = H - ITEM_PAD * 2
        If mCaptions = exCaptionBelow Then PictureHigh = PictureHigh - CAPTION_HIGH
        If .Picture Is Nothing Then
            If mCaptions = exCaptionOver Then Surface.FillRect X + ITEM_PAD, Y + ITEM_PAD, W - ITEM_PAD * 2, PictureHigh, Face(), 255
        Else
            OxPaintPicture Surface, .Picture, X + ITEM_PAD, Y + ITEM_PAD, W - ITEM_PAD * 2, PictureHigh, 3, 2, False
        End If
        Ink = OxThemeTextColor(oxControlLabel, True)
        If mCaptions = exCaptionOver Then
            PaintText Surface, .TextPart, X + ITEM_PAD, Y, W - ITEM_PAD * 2, H, "center", Ink
        ElseIf mCaptions = exCaptionBelow Then
            If IsMarked(Index) Then Ink = OxThemeSelectionTextColor()
            PaintText Surface, .TextPart, X + ITEM_PAD, Y + H - CAPTION_HIGH - ITEM_PAD / 2, W - ITEM_PAD * 2, CAPTION_HIGH, "center", Ink
        End If
    End With
End Sub

' A text that is too long for its room starts at the left and is cut off.
Private Sub PaintText(ByVal Surface As OxSceneBuilder, ByVal Part As Long, ByVal X As Single, ByVal Y As Single, _
        ByVal W As Single, ByVal H As Single, ByVal Align As String, ByVal Ink As Long)
    Dim High As Single
    If Len(mCore.TextPartRunId(Part)) = 0 Then Exit Sub
    High = mCore.TextPartHeight(Part)
    If mCore.TextPartWidth(Part) > W Then Align = "left"
    Surface.DrawText X, Y + (H - High) / 2, W, High, mCore.TextPartRunId(Part), Align, False, True, Ink, 255, False, False
End Sub

' --- The pointer ---
Private Function CanChoose(ByVal Index As Long) As Boolean
    CanChoose = mParts(Index).Kind <= partRow
End Function

Private Function ItemAt(ByVal X As Single, ByVal Y As Single) As Long
    Dim I As Long
    ItemAt = -1
    If X < 0 Or Y < 0 Or X >= mCore.Width Or Y >= mCore.Height Then Exit Function
    PlaceBars
    If mBars.Holds(X, Y) Then Exit Function
    Y = Y + mBars.Top
    For I = 0 To mCount - 1
        With mParts(I)
            If .Y > Y Then Exit Function
            If CanChoose(I) And Y < .Y + .High And X >= .X And X < .X + .Wide Then
                ItemAt = I
                Exit Function
            End If
        End With
    Next I
End Function

Private Sub PointAt(ByVal X As Single, ByVal Y As Single)
    Dim Index As Long
    Index = ItemAt(X, Y)
    If Index < 0 Then Exit Sub
    If Index = mIndex And mByPointer Then Exit Sub
    mByPointer = True
    mSeek = False
    MarkItem Index
    mAcross = mParts(Index).X + mParts(Index).Wide / 2
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mBars.Dragging Then
        If mBars.AskDrag(X, Y) Then Follow
    ElseIf Not mBarPress Then
        PointAt X, Y
    End If
End Sub

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    PlaceBars
    mBarPress = mBars.Holds(X, Y)
    If mBarPress Then
        If mBars.AskPress(X, Y) Then Follow
    Else
        PointAt X, Y
    End If
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    If mBarPress Then
        mBarPress = False
        mBars.Release
    ElseIf ItemAt(X, Y) >= 0 Then
        PointAt X, Y
        Act
    End If
End Sub

Private Property Get IOxRepeat_RepeatDelay() As Long
    If mBarPress Then IOxRepeat_RepeatDelay = mBars.RepeatDelay
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If mBars.AskRepeat(X, Y) Then Follow
End Sub

' --- The keys ---
Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    IOxControl_OnKeyDown = Key.Value
    Select Case Key.Value
        Case KEY_LEFT
            If mIndex >= 0 And NextItem(mIndex, -1) < 0 Then
                RaiseEvent Leave(exMenuLeft)
            Else
                GoToItem NextItem(IIf(mIndex < 0, mCount, mIndex), -1), True
            End If
        Case KEY_RIGHT: GoToItem NextItem(mIndex, 1), True
        Case KEY_UP: GoToItem NextLine(-1), False
        Case KEY_DOWN: GoToItem NextLine(1), False
        Case KEY_HOME: GoToItem NextItem(-1, 1), True
        Case KEY_END: GoToItem NextItem(mCount, -1), True
        Case KEY_ESCAPE
            mCore.TookKey = True
            RaiseEvent Leave(exMenuEscape)
        Case KEY_ENTER, KEY_SPACE
            mCore.TookKey = True
            Act
    End Select
End Function

' The next one that can be chosen, or -1.
Private Function NextItem(ByVal Index As Long, ByVal Way As Long) As Long
    NextItem = -1
    Index = Index + Way
    Do While Index >= 0 And Index < mCount
        If CanChoose(Index) Then
            NextItem = Index
            Exit Function
        End If
        Index = Index + Way
    Loop
End Function

' On the line above or below, the item nearest to the one where the way up or down began.
Private Function NextLine(ByVal Way As Long) As Long
    Dim At As Long, Y As Single, Distance As Single, Least As Single
    LayOut
    NextLine = NextItem(IIf(Way < 0 And mIndex < 0, mCount, mIndex), Way)
    If mIndex < 0 Then Exit Function
    Do While NextLine >= 0
        If mParts(NextLine).Y <> mParts(mIndex).Y Then Exit Do
        NextLine = NextItem(NextLine, Way)
    Loop
    If NextLine < 0 Then Exit Function
    Y = mParts(NextLine).Y
    Least = 1000000
    At = NextLine
    Do While At >= 0
        If mParts(At).Y <> Y Then Exit Do
        Distance = Abs(mParts(At).X + mParts(At).Wide / 2 - mAcross)
        If Distance < Least Then
            Least = Distance
            NextLine = At
        End If
        At = NextItem(At, Way)
    Loop
End Function

' The keys stop at both ends. Aims: Up and Down go on from this item's middle.
Private Sub GoToItem(ByVal Index As Long, ByVal Aims As Boolean)
    If Index < 0 Then Exit Sub
    LayOut
    mByPointer = False
    If Aims Then mAcross = mParts(Index).X + mParts(Index).Wide / 2
    MarkItem Index
    mSeek = True
End Sub

Private Sub MarkItem(ByVal Index As Long)
    mCore.MarkDirty
    If Index = mIndex Then Exit Sub
    mIndex = Index
    If Index >= 0 Then
        mCore.ControlTipText = mParts(Index).Tip
        If Len(mParts(Index).Tip) = 0 And mCaptions = exCaptionNone Then mCore.ControlTipText = mParts(Index).Caption
    End If
    RaiseEvent Change
End Sub

Private Sub Act()
    If mIndex >= 0 Then RaiseEvent Chosen(mParts(mIndex).Key)
End Sub

Private Property Get IOxControl_AccessibilityValue() As String
    If mIndex >= 0 Then IOxControl_AccessibilityValue = mParts(mIndex).Caption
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
    IOxControl_AccessibilityRole = "listbox"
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

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    IOxControl_OnMouseDown 1, 0, X, Y
End Function

Private Property Get IOxControl_SupportsClick() As Boolean
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
End Property

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
End Sub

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
    IOxControl_AccessibilityRowCount = mCount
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
