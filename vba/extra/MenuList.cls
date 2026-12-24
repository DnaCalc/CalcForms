Option Explicit
Implements IOxControl
Implements IOxRepeat

' The rows of a menu: a picture or a check mark, a caption with an access key, a shortcut text and an
' arrow for a submenu, with lines and headings between them. The control fills a window or a place that
' its owner opens; the owner also opens the submenus and closes everything after Chosen or Leave.
'
' Rows have numbers from 0, and lines and headings count too. Like Excel's menus the keys also stop on
' rows that are off, where Enter does nothing.

Public Enum exMenuWay
    exMenuLeft = 0 ' the Left key: back to the menu that opened this one
    exMenuEscape = 1
End Enum

' The person chose the row with this key.
Public Event Chosen(ByVal Key As String)
' The row wants its submenu, which belongs beside Top. ByPointer: the pointer has only come over the
' row, so the owner waits a moment and opens it if ListIndex is still the same.
Public Event Submenu(ByVal Key As String, ByVal Top As Single, ByVal ByPointer As Boolean)
' The mark went to another row while a submenu was open (SubmenuRow).
Public Event SubmenuLeft()
Public Event Leave(ByVal Way As exMenuWay)
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event Enter()
Public Event [Exit](ByVal Cancel As ReturnBoolean)

Private Const KEY_ENTER As Integer = 13
Private Const KEY_ESCAPE As Integer = 27
Private Const KEY_END As Integer = 35
Private Const KEY_HOME As Integer = 36
Private Const KEY_LEFT As Integer = 37
Private Const KEY_UP As Integer = 38
Private Const KEY_RIGHT As Integer = 39
Private Const KEY_DOWN As Integer = 40

Private Const ROW_HIGH As Single = 16.5
Private Const LINE_HIGH As Single = 5.25
Private Const PAD As Single = 2.25
Private Const PICTURE_SIDE As Single = 12
Private Const TEXT_LEFT As Single = 21.75
Private Const SHORTCUT_GAP As Single = 18
Private Const ARROW_WIDTH As Single = 12
Private Const STRIP_HIGH As Single = 9 ' the arrows above and below rows that do not all fit
Private Const REPEAT_EVERY As Long = 50

Private Enum RowKind
    rowPlain = 0
    rowHeading = 1
    rowLine = 2
End Enum

Private Type MenuRow
    Kind As RowKind
    Key As String
    Caption As String
    Access As String ' the access key, a small letter
    Picture As OxPicture
    Off As Boolean
    Checked As Boolean
    Submenu As Boolean
    Y As Single
    High As Single
    ' The core's text parts, 0 for none.
    TextPart As Long
    ShortcutPart As Long
    BeforePart As Long ' what stands before the access key
    AccessPart As Long
End Type

Private mCore As OxControlCore
Private mRows() As MenuRow
Private mCount As Long
Private mTexts As Collection
Private mHeight As Single ' of all rows
Private mIndex As Long
Private mByPointer As Boolean
Private mSubmenu As Long
Private mTop As Single
Private mStrip As Long ' -1 or 1 while an arrow is held
Private mPressed As Long

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    mCore.TracksPointer = True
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
    ReDim mRows(0 To 15)
    Set mTexts = New Collection
    mTexts.Add ""
    mCore.SetTextParts mTexts
    mHeight = PAD * 2
    mIndex = -1
    mSubmenu = -1
    mTop = 0
    mCore.MarkDirty
End Sub

' The access key stands after an & in the caption; && is an & itself. Gives the row's number.
Public Function AddRow(ByVal Key As String, ByVal Caption As String, Optional ByVal Shortcut As String, _
        Optional ByVal Picture As Variant) As Long
    Dim At As Long, Shown As String, Before As Long, Reader As OxPicture
    AddRow = NewRow(rowPlain, ROW_HIGH)
    At = 1
    Do While At <= Len(Caption)
        If Mid$(Caption, At, 1) = "&" And At < Len(Caption) Then
            At = At + 1
            If Mid$(Caption, At, 1) <> "&" And Before = 0 Then Before = Len(Shown) + 1
        End If
        Shown = Shown & Mid$(Caption, At, 1)
        At = At + 1
    Loop
    With mRows(AddRow)
        .Key = Key
        .Caption = Shown
        .TextPart = AddText(Shown)
        .ShortcutPart = AddText(Shortcut)
        If Before > 0 Then
            .Access = LCase$(Mid$(Shown, Before, 1))
            .BeforePart = AddText(Left$(Shown, Before - 1))
            .AccessPart = AddText(Mid$(Shown, Before, 1))
        End If
        If Not IsMissing(Picture) Then
            Set Reader = New OxPicture
            Set .Picture = Reader.Read(Picture)
        End If
    End With
    mCore.SetTextParts mTexts
End Function

Public Function AddHeading(ByVal Caption As String) As Long
    AddHeading = NewRow(rowHeading, ROW_HIGH)
    mRows(AddHeading).Caption = Caption
    mRows(AddHeading).TextPart = AddText(Caption)
    mCore.SetTextParts mTexts
End Function

Public Function AddLine() As Long
    AddLine = NewRow(rowLine, LINE_HIGH)
End Function

Private Function NewRow(ByVal Kind As RowKind, ByVal High As Single) As Long
    Dim Fresh As MenuRow
    If mCount > UBound(mRows) Then ReDim Preserve mRows(0 To mCount * 2 - 1)
    mRows(mCount) = Fresh
    With mRows(mCount)
        .Kind = Kind
        .Y = mHeight - PAD
        .High = High
    End With
    mHeight = mHeight + High
    NewRow = mCount
    mCount = mCount + 1
    mCore.MarkDirty
End Function

Private Function AddText(ByVal Text As String) As Long
    If Len(Text) = 0 Then Exit Function
    mTexts.Add Text
    AddText = mTexts.Count - 1
End Function

Private Sub CheckRow(ByVal Row As Long)
    If Row < 0 Or Row >= mCount Then Err.Raise 9
End Sub

Public Property Get RowCount() As Long
    RowCount = mCount
End Property

Public Property Get RowKey(ByVal Row As Long) As String
    CheckRow Row
    RowKey = mRows(Row).Key
End Property

Public Property Get RowCaption(ByVal Row As Long) As String
    CheckRow Row
    RowCaption = mRows(Row).Caption
End Property

Public Property Get RowEnabled(ByVal Row As Long) As Boolean
    CheckRow Row
    RowEnabled = mRows(Row).Kind = rowPlain And Not mRows(Row).Off
End Property
Public Property Let RowEnabled(ByVal Row As Long, ByVal Value As Boolean)
    CheckRow Row
    mRows(Row).Off = Not Value
    mCore.MarkDirty
End Property

Public Property Get RowChecked(ByVal Row As Long) As Boolean
    CheckRow Row
    RowChecked = mRows(Row).Checked
End Property
Public Property Let RowChecked(ByVal Row As Long, ByVal Value As Boolean)
    CheckRow Row
    mRows(Row).Checked = Value
    mCore.MarkDirty
End Property

Public Property Get HasSubmenu(ByVal Row As Long) As Boolean
    CheckRow Row
    HasSubmenu = mRows(Row).Submenu
End Property
Public Property Let HasSubmenu(ByVal Row As Long, ByVal Value As Boolean)
    CheckRow Row
    mRows(Row).Submenu = Value
    mCore.MarkDirty
End Property

' The marked row, -1 for none.
Public Property Get ListIndex() As Long
    ListIndex = mIndex
End Property
Public Property Let ListIndex(ByVal Value As Long)
    If Value < -1 Or Value >= mCount Then Err.Raise 380, "CalcFormsExtra", "Could not set the ListIndex property. Invalid property value"
    GoToRow Value
End Property

' The row whose submenu the owner has open, -1 for none: it stays marked while the pointer is there.
Public Property Get SubmenuRow() As Long
    SubmenuRow = mSubmenu
End Property
Public Property Let SubmenuRow(ByVal Value As Long)
    If Value < -1 Or Value >= mCount Then Err.Raise 380, "CalcFormsExtra", "Could not set the SubmenuRow property. Invalid property value"
    mSubmenu = Value
    mCore.MarkDirty
End Property

' --- Size ---
' The width that holds every row. The texts count once the form has been drawn, which measures them.
Public Property Get BestWidth() As Single
    Dim I As Long, Own As Single, Shortcut As Single, Shortcuts As Single
    For I = 0 To mCount - 1
        With mRows(I)
            If mCore.TextPartWidth(.TextPart) > Own Then Own = mCore.TextPartWidth(.TextPart)
            If .ShortcutPart > 0 Then Shortcut = mCore.TextPartWidth(.ShortcutPart)
            If Shortcut > Shortcuts Then Shortcuts = Shortcut
        End With
    Next I
    BestWidth = TEXT_LEFT + Own + ARROW_WIDTH + PAD
    If Shortcuts > 0 Then BestWidth = BestWidth + SHORTCUT_GAP + Shortcuts
End Property

Public Property Get BestHeight() As Single
    BestHeight = mHeight
End Property

' How far the rows are scrolled, in points; a wheel changes it too.
Public Property Get ScrollTop() As Single
    ScrollTop = mTop
End Property
Public Property Let ScrollTop(ByVal Value As Single)
    If Value > mHeight - mCore.Height Then Value = mHeight - mCore.Height
    If Value < 0 Then Value = 0
    If Value = mTop Then Exit Property
    mTop = Value
    mCore.MarkDirty
End Property

Private Function Scrolls() As Boolean
    Scrolls = mHeight > mCore.Height + 0.01
End Function

Private Sub ShowRow(ByVal Row As Long)
    Dim Above As Single, Below As Single
    If Not Scrolls() Then Exit Sub
    Above = mRows(Row).Y
    Below = Above + mRows(Row).High
    If Above - STRIP_HIGH < mTop Then
        ScrollTop = Above - STRIP_HIGH
    ElseIf Below + STRIP_HIGH > mTop + mCore.Height Then
        ScrollTop = Below + STRIP_HIGH - mCore.Height
    End If
    ' No arrow stands over the first and the last row.
    If Row = NextPlain(-1, 1) Then ScrollTop = 0
    If Row = NextPlain(mCount, -1) Then ScrollTop = mHeight
End Sub

' --- Painting ---
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, I As Long, RowY As Single
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    If Not Scrolls() Then mTop = 0
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    Surface.FillRect X, Y, W, H, Face(), 255
    For I = 0 To mCount - 1
        RowY = Y + mRows(I).Y - mTop
        If RowY + mRows(I).High > Y And RowY < Y + H Then PaintRow Surface, I, X, RowY, W
    Next I
    If Scrolls() Then
        If mTop > 0 Then PaintStrip Surface, X, Y, W, -1
        If mTop < mHeight - H Then PaintStrip Surface, X, Y + H - STRIP_HIGH, W, 1
    End If
    Surface.StrokeRect X, Y, W, H, OxThemeBorderColor(), 255, 0.75
    Surface.CloseNode
End Sub

Private Function Face() As Long
    Face = OxThemeFaceColor(oxControlTextBox, False, True)
End Function

Private Function IsMarked(ByVal Row As Long) As Boolean
    If Row = mSubmenu Then IsMarked = True
    If Row = mIndex Then IsMarked = Not mByPointer Or mCore.PointerInside
End Function

Private Sub PaintRow(ByVal Surface As OxSceneBuilder, ByVal Row As Long, ByVal X As Single, ByVal Y As Single, ByVal W As Single)
    Dim Ink As Long, TextY As Single, Right As Single
    With mRows(Row)
        If .Kind = rowLine Then
            Surface.FillRect X + TEXT_LEFT, Y + LINE_HIGH / 2 - 0.375, W - TEXT_LEFT - PAD, 0.75, ExLineColor(), 255
            Exit Sub
        End If
        Ink = OxThemeTextColor(oxControlLabel, True)
        If .Kind = rowHeading Then
            Ink = OxThemeTextColor(oxControlLabel, False)
        ElseIf .Off Then
            Ink = OxThemeTextColor(oxControlLabel, False)
            If IsMarked(Row) Then Surface.StrokeRect X + PAD, Y + 0.375, W - PAD * 2, .High - 0.75, ExLineColor(), 255, 0.75
        ElseIf IsMarked(Row) Then
            Surface.FillRect X + PAD, Y, W - PAD * 2, .High, OxThemeSelectionBackColor(), 255
            Ink = OxThemeSelectionTextColor()
        End If
        If Not .Picture Is Nothing Then
            If .Checked Then Surface.StrokeRect X + PAD + 0.75, Y + 0.75, PICTURE_SIDE + 3, .High - 1.5, OxThemeFocusAdornerColor(), 255, 0.75
            OxPaintPicture Surface, .Picture, X + PAD + 2.25, Y + (.High - PICTURE_SIDE) / 2, PICTURE_SIDE, PICTURE_SIDE, 3, 2, False
            If .Off Then Surface.FillRect X + PAD + 2.25, Y + (.High - PICTURE_SIDE) / 2, PICTURE_SIDE, PICTURE_SIDE, Face(), 150
        ElseIf .Checked Then
            Surface.Polygon Ink, 255, X + 6.75, Y + 8.25, X + 9, Y + 10.5, X + 13.5, Y + 5.25, _
                X + 13.5, Y + 7.125, X + 9, Y + 12.375, X + 6.75, Y + 10.125
        End If
        Right = X + W - PAD - ARROW_WIDTH
        PaintText Surface, .TextPart, X + TEXT_LEFT, Y, Right - X - TEXT_LEFT, .High, "left", Ink
        If .AccessPart > 0 Then
            TextY = Y + (.High + mCore.TextPartHeight(.TextPart)) / 2 - 1.5
            Surface.FillRect X + TEXT_LEFT + mCore.TextPartWidth(.BeforePart), TextY, mCore.TextPartWidth(.AccessPart), 0.75, Ink, 255
        End If
        If .ShortcutPart > 0 Then PaintText Surface, .ShortcutPart, X + TEXT_LEFT, Y, Right - X - TEXT_LEFT, .High, "right", Ink
        If .Submenu Then
            Surface.Polygon Ink, 255, Right + 4.5, Y + .High / 2 - 3, Right + 7.5, Y + .High / 2, Right + 4.5, Y + .High / 2 + 3
        End If
    End With
End Sub

Private Sub PaintText(ByVal Surface As OxSceneBuilder, ByVal Part As Long, ByVal X As Single, ByVal Y As Single, _
        ByVal W As Single, ByVal H As Single, ByVal Align As String, ByVal Ink As Long)
    Dim High As Single
    If Len(mCore.TextPartRunId(Part)) = 0 Then Exit Sub
    High = mCore.TextPartHeight(Part)
    Surface.DrawText X, Y + (H - High) / 2, W, High, mCore.TextPartRunId(Part), Align, False, True, Ink, 255, False, False
End Sub

Private Sub PaintStrip(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal Way As Long)
    Dim MidX As Single, MidY As Single
    MidX = X + W / 2
    MidY = Y + STRIP_HIGH / 2
    Surface.FillRect X, Y, W, STRIP_HIGH, IIf(mStrip = Way, OxThemeFaceColor(oxControlCommandButton, True, True), Face()), 255
    Surface.Polygon OxThemeTextColor(oxControlLabel, True), 255, _
        MidX - 3, MidY - 1.5 * Way, MidX + 3, MidY - 1.5 * Way, MidX, MidY + 1.5 * Way
End Sub

' --- The pointer ---
Private Function StripAt(ByVal X As Single, ByVal Y As Single) As Long
    If Not Scrolls() Or X < 0 Or X >= mCore.Width Then Exit Function
    If Y >= 0 And Y < STRIP_HIGH And mTop > 0 Then StripAt = -1
    If Y >= mCore.Height - STRIP_HIGH And Y < mCore.Height And mTop < mHeight - mCore.Height Then StripAt = 1
End Function

Private Function RowAt(ByVal X As Single, ByVal Y As Single) As Long
    Dim I As Long
    RowAt = -1
    If X < 0 Or Y < 0 Or X >= mCore.Width Or Y >= mCore.Height Or StripAt(X, Y) <> 0 Then Exit Function
    For I = 0 To mCount - 1
        If mRows(I).Kind = rowPlain And Y + mTop >= mRows(I).Y And Y + mTop < mRows(I).Y + mRows(I).High Then
            RowAt = I
            Exit Function
        End If
    Next I
End Function

Private Sub PointAt(ByVal X As Single, ByVal Y As Single)
    Dim Row As Long
    Row = RowAt(X, Y)
    If Row < 0 Then Exit Sub
    If Row = mIndex Then
        If mByPointer Then Exit Sub
        mByPointer = True
    Else
        mByPointer = True
        MarkRow Row
    End If
    If WantsSubmenu(Row) And Row <> mSubmenu Then AskSubmenu True
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mStrip = 0 Then PointAt X, Y
End Sub

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    mStrip = StripAt(X, Y)
    mPressed = -1
    If mStrip <> 0 Then
        mCore.MarkDirty
        ScrollTop = mTop + mStrip * ROW_HIGH
        Exit Sub
    End If
    mPressed = RowAt(X, Y)
    If mPressed < 0 Then Exit Sub
    mByPointer = True
    MarkRow mPressed
    If WantsSubmenu(mPressed) Then AskSubmenu False
End Sub

' A submenu opens at the press. Other rows act at the release, also when the press was elsewhere in the menu.
Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    If mStrip <> 0 Then
        mStrip = 0
        mCore.MarkDirty
        Exit Sub
    End If
    If RowAt(X, Y) < 0 Then Exit Sub
    PointAt X, Y
    If mIndex <> mPressed Or Not mRows(mIndex).Submenu Then Act
End Sub

Private Property Get IOxRepeat_RepeatDelay() As Long
    If mStrip <> 0 Then IOxRepeat_RepeatDelay = REPEAT_EVERY
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If mStrip <> 0 And StripAt(X, Y) = mStrip Then ScrollTop = mTop + mStrip * ROW_HIGH
End Sub

' --- The keys ---
Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    IOxControl_OnKeyDown = Key.Value
    Select Case Key.Value
        Case KEY_UP: GoToRow NextRound(mIndex, -1)
        Case KEY_DOWN: GoToRow NextRound(mIndex, 1)
        Case KEY_HOME: GoToRow NextPlain(-1, 1)
        Case KEY_END: GoToRow NextPlain(mCount, -1)
        Case KEY_RIGHT
            If mIndex >= 0 Then
                If WantsSubmenu(mIndex) Then AskSubmenu False
            End If
        Case KEY_LEFT: RaiseEvent Leave(exMenuLeft)
        Case KEY_ESCAPE
            mCore.TookKey = True
            RaiseEvent Leave(exMenuEscape)
        Case KEY_ENTER
            mCore.TookKey = True
            Act
    End Select
End Function

' The next row up or down from Row; -1 past the last one.
Private Function NextPlain(ByVal Row As Long, ByVal Way As Long) As Long
    NextPlain = -1
    Row = Row + Way
    Do While Row >= 0 And Row < mCount
        If mRows(Row).Kind = rowPlain Then
            NextPlain = Row
            Exit Function
        End If
        Row = Row + Way
    Loop
End Function

' After the last row comes the first.
Private Function NextRound(ByVal Row As Long, ByVal Way As Long) As Long
    If Row < 0 And Way < 0 Then Row = mCount
    NextRound = NextPlain(Row, Way)
    If NextRound < 0 Then NextRound = NextPlain(IIf(Way > 0, -1, mCount), Way)
End Function

' An access key that one row has chooses it. Otherwise the letter goes to the next row with it, or, where
' no row has it as its access key, to the next caption that begins with it.
Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
    Dim I As Long, Row As Long, Found As Long, Matches As Long, ByCaption As Boolean
    If Len(Text) <> 1 Or Text < " " Then Exit Sub
    Text = LCase$(Text)
    For I = 0 To mCount - 1
        If mRows(I).Access = Text Then Matches = Matches + 1
    Next I
    ByCaption = Matches = 0
    Found = -1
    Row = mIndex
    For I = 1 To mCount
        Row = Row + 1
        If Row >= mCount Then Row = 0
        If mRows(Row).Kind = rowPlain And Found < 0 Then
            If ByCaption Then
                If LCase$(Left$(mRows(Row).Caption, 1)) = Text Then Found = Row
            ElseIf mRows(Row).Access = Text Then
                Found = Row
            End If
        End If
    Next I
    If Found < 0 Then
        If Text = " " Then Act
        Exit Sub
    End If
    GoToRow Found
    If Matches = 1 Then Act
End Sub

' --- What rows do ---
Private Function WantsSubmenu(ByVal Row As Long) As Boolean
    WantsSubmenu = mRows(Row).Submenu And Not mRows(Row).Off
End Function

Private Sub AskSubmenu(ByVal ByPointer As Boolean)
    RaiseEvent Submenu(mRows(mIndex).Key, mRows(mIndex).Y - mTop, ByPointer)
End Sub

Private Sub GoToRow(ByVal Row As Long)
    mByPointer = False
    MarkRow Row
    If Row >= 0 Then ShowRow Row
End Sub

Private Sub MarkRow(ByVal Row As Long)
    Dim LeavesSubmenu As Boolean
    mCore.MarkDirty
    If Row = mIndex Then Exit Sub
    LeavesSubmenu = mSubmenu >= 0 And mSubmenu = mIndex
    mIndex = Row
    If LeavesSubmenu Then RaiseEvent SubmenuLeft
End Sub

Private Sub Act()
    If mIndex < 0 Then Exit Sub
    If Not RowEnabled(mIndex) Then Exit Sub
    If mRows(mIndex).Submenu Then AskSubmenu False Else RaiseEvent Chosen(mRows(mIndex).Key)
End Sub

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyUp(Key, Shift)
    IOxControl_OnKeyUp = Key.Value
End Function

Private Sub IOxControl_OnEnter()
    RaiseEvent Enter
End Sub

Private Function IOxControl_OnExit() As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent [Exit](Cancel)
    IOxControl_OnExit = Cancel.Value
End Function

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "listbox"
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    If mIndex >= 0 Then IOxControl_AccessibilityValue = mRows(mIndex).Caption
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
