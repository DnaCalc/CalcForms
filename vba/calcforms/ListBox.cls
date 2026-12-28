Option Explicit
Implements IOxControl
Implements IOxRepeat
Implements IOxCellBound

' Representative MSForms-shaped ListBox. The list data and selected row live in the VBA
' object model; the reducer only routes input to this control and asks it to paint itself.
' MultiSelect and simple tab-separated columns are kept in VBA state; the renderer only
' receives row-selection rectangles and text.

Public Event Click()
Public Event Change()
Public Event DblClick(ByVal Cancel As ReturnBoolean)
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyPress(ByVal KeyAscii As ReturnInteger)
Public Event [Exit](ByVal Cancel As ReturnBoolean)
Public Event Enter()
Public Event BeforeUpdate(ByVal Cancel As ReturnBoolean)
Public Event AfterUpdate()

Private Const OX_KEY_UP As Integer = 38
Private Const OX_KEY_DOWN As Integer = 40
Private Const OX_KEY_HOME As Integer = 36
Private Const OX_KEY_END As Integer = 35
Private Const OX_KEY_PAGE_UP As Integer = 33
Private Const OX_KEY_PAGE_DOWN As Integer = 34
Private Const OX_KEY_SPACE As Integer = 32
Private Const SHIFT_MASK As Integer = 1
Private Const CTRL_MASK As Integer = 2
Private Const ROW_INSET As Single = 1.5

Private mCore As OxControlCore
Private mRows As OxListRows
Private mTextsStale As Boolean ' the rows changed since their texts were made
Private mListIndex As Long
Private mTopIndex As Long
Private mViewportHeight As Single
Private mViewportSourceHeight As Single
Private mHasShown As Boolean
Private mIntegralHeight As Boolean
Private mLastRowWhole As Boolean
' Two heights (native, round 13): the public Height is mCore.Height; the layout height is what the
' control last snapped to, and the first Show puts it back as the public height.
Private mLayoutHeight As Single
Private mHasLayoutHeight As Boolean
Private mLayoutDpi As Single ' the dpi whose row metrics produced the layout height
Private mDesigner As Boolean ' created from a persisted form (the FRM materializer), not by Controls.Add
Private mSelectedCsv As String
Private mMultiSelect As fmMultiSelect
Private mColumnCount As Long
Private mBoundColumn As Long
Private mTextColumn As Long
Private mAnchorIndex As Long
Private mFocused As Boolean
' A key or the mouse has picked another row, and its Click is still to come.
Private mRowPicked As Boolean
Private mEditDirty As Boolean

Private mListStyle As Long
Private mView As OxListView
Private mPressOnBar As Boolean
' ListStyle or ColumnHeads was set before the first Show, which then snaps the height.
Private mRestyled As Boolean

' Kept for code that reads them back; they change nothing yet.
Private mMatchEntry As Long
Private mIMEMode As Long

Private Sub Class_Initialize()
    Set mCore = Nothing
    Set mRows = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlListBox
    mCore.FontSize = 8.25
    mViewportHeight = mCore.Height
    mViewportSourceHeight = mCore.Height
    mHasShown = False
    mIntegralHeight = True
    mLayoutHeight = 0
    mHasLayoutHeight = False
    mLayoutDpi = 96
    mDesigner = False
    Set mRows = New OxListRows
    mListIndex = -1
    mTopIndex = -1
    mSelectedCsv = ""
    mMultiSelect = fmMultiSelectSingle
    mColumnCount = 1
    mBoundColumn = 1
    mTextColumn = -1
    mAnchorIndex = -1
    mFocused = False
    mEditDirty = False
    mListStyle = fmListStylePlain
    Set mView = New OxListView
    mView.Attach mCore, mRows
    mMatchEntry = 0
    mIMEMode = 0
End Sub

' --- IOxControl ---
Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim FocusRow As Long, First As Long, High As Single, Current As Long
    High = EffectiveViewportHeight()
    PlaceView
    FocusRow = -1
    If mFocused And mCore.FocusShown And mCore.Enabled Then FocusRow = IIf(mListIndex < 0, 0, mListIndex)
    If mTopIndex > 0 Then First = mTopIndex
    ' Only where one row is chosen is the current row the chosen one.
    Current = IIf(mMultiSelect = fmMultiSelectSingle, mListIndex, -1)
    OxThemePaintListBox mCore, Surface, mView, High, mTopIndex, mSelectedCsv, Current, FocusRow, _
        First * mColumnCount, mRows.Count * mColumnCount
End Sub

Private Sub PlaceView()
    mView.Place ClientWidth(), mCore.Height - 2 * ROW_INSET, mRows.Count - MaximumTopIndex(), mTopIndex
End Sub

Private Function ClientWidth() As Single
    ClientWidth = mCore.Width - 2 * ROW_INSET
End Function

Private Sub SetMarks()
    mView.Marks = 0
    If mListStyle = fmListStyleOption Then mView.Marks = IIf(mMultiSelect = fmMultiSelectSingle, 1, 2)
End Sub

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = False
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = Nothing
End Property

' --- User-facing properties and methods ---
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
    Value = mCore.Twips(Value)
    If mCore.Height <> Value Then
        mCore.Height = Value
        mViewportHeight = Value
        mViewportSourceHeight = Value
    End If
    ClampTopIndex
End Property

Public Property Get IntegralHeight() As Boolean
    IntegralHeight = mIntegralHeight
End Property
Public Property Let IntegralHeight(ByVal Value As Boolean)
    If mIntegralHeight = Value Then Exit Property
    mIntegralHeight = Value
    If mIntegralHeight Then SnapToWholeRows False, mCore.BorderStyle
    mViewportHeight = mCore.Height
    mViewportSourceHeight = mCore.Height
    If mHasShown And mIntegralHeight Then
        mViewportHeight = IntegralViewportHeight(mViewportHeight)
    End If
    If mRows.Count > 0 Then
        mTopIndex = 0
    Else
        mTopIndex = -1
    End If
    ClampTopIndex
    mCore.MarkDirty
End Property

' For a host's own windows; Excel has no such property and its default is Excel's behavior. In a list of any height
' (IntegralHeight False) Excel counts a last row that is cut off as shown: no bar comes for it alone, and it never
' scrolls into view whole. True counts whole rows only.
Public Property Get LastRowWhole() As Boolean
    LastRowWhole = mLastRowWhole
End Property
Public Property Let LastRowWhole(ByVal Value As Boolean)
    mLastRowWhole = Value
    ClampTopIndex
    mCore.MarkDirty
End Property

' How high a row is, in points: for a host that places something of its own over the rows. Not in Excel.
Public Property Get RowHeight() As Single
    RowHeight = mView.RowHeight()
End Property

' The default IntegralHeight viewport is established when the workbook first
' shows the control. Keep its effective rows separate from the public Height:
' native dynamic controls report 72 while exposing seven complete 9.75pt rows.
' A later explicit size change refreshes the viewport without changing that
' public property to a rounded value. Native public Height normalization on
' IntegralHeight transitions and device font metrics remain open in .118.
Friend Sub PrepareFirstShow()
    If mHasShown Then Exit Sub
    mHasShown = True
    If mHasLayoutHeight Then mCore.Height = mLayoutHeight
    mViewportHeight = mCore.Height
    mViewportSourceHeight = mCore.Height
    If mIntegralHeight Then
        If mRestyled Or HasBottomBar(ZoomDpi()) Then SnapToStyle
        mViewportHeight = IntegralViewportHeight(mViewportHeight)
    End If
    ClampTopIndex
    mCore.MarkDirty
End Sub

' ListStyle, ColumnHeads and a bar along the bottom change what one row or all rows take. The height
' goes to the nearest one with whole rows (Excel 16.0.20625: 72 gives 71.25 plain and with heads, 66.75
' with marks, then 76.5 with both, 74.25 with the bar).
Private Sub Restyled()
    mRestyled = True
    If mHasShown And mIntegralHeight Then SnapToStyle
    ClampTopIndex
    mCore.MarkDirty
End Sub

Private Sub SnapToStyle()
    Dim Dpi As Single, Fixed As Long, Rows As Long, RowPx As Long, Snapped As Single
    Dpi = ZoomDpi()
    RowPx = mView.RowPixels(Dpi)
    Fixed = FixedPixels(mCore.BorderStyle, Dpi)
    Rows = Int((mCore.Height * Dpi / 72 - Fixed) / RowPx + 0.5)
    If Rows < 1 Then Rows = 1
    Snapped = (Fixed + Rows * RowPx) * 72 / Dpi
    mCore.Height = Snapped
    If mHasLayoutHeight Then
        mLayoutHeight = Snapped
        mLayoutDpi = Dpi
    End If
    mViewportHeight = Snapped
    mViewportSourceHeight = Snapped
End Sub

Private Function IntegralViewportHeight(ByVal Value As Single) As Single
    Dim Fixed As Single
    IntegralViewportHeight = Value
    Fixed = ROW_INSET * 2 + mView.ExtraPixels(ZoomDpi(), ClientWidth(), HasOverflow(ZoomDpi())) * 72! / ZoomDpi()
    If Value > Fixed Then
        IntegralViewportHeight = Fixed + Int((Value - Fixed) / mView.RowHeight() + 0.001) * mView.RowHeight()
    End If
End Function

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

Public Property Get ListCount() As Long
    mCore.FollowCells
    ListCount = mRows.Count
End Property

Public Property Get ListIndex() As Long
    mCore.FollowCells
    ListIndex = mListIndex
End Property
Public Property Let ListIndex(ByVal Value As Long)
    SetListIndex Value, False
End Property

Public Property Get TopIndex() As Long
    TopIndex = mTopIndex
End Property
Public Property Let TopIndex(ByVal Value As Long)
    If mRows.Count = 0 Then
        If Value >= 0 Then Err.Raise -2147467259, "ListBox", "No rows to scroll"
        Exit Property
    End If
    If Value < 0 Then Value = 0
    If Value > MaximumTopIndex() Then Value = MaximumTopIndex()
    If mTopIndex = Value Then Exit Property
    mTopIndex = Value
    mCore.MarkDirty
End Property

Public Property Get MultiSelect() As fmMultiSelect
    MultiSelect = mMultiSelect
End Property
Public Property Let MultiSelect(ByVal Value As fmMultiSelect)
    If Value < fmMultiSelectSingle Or Value > fmMultiSelectExtended Then Value = fmMultiSelectSingle
    If mMultiSelect <> Value Then
        mMultiSelect = Value
        SetMarks
        If mMultiSelect = fmMultiSelectSingle Then
            SelectOnly mListIndex
        End If
        mCore.MarkDirty
    End If
End Property

Public Property Get ColumnCount() As Long
    ColumnCount = mColumnCount
End Property
Public Property Let ColumnCount(ByVal Value As Long)
    If Value < 1 Then Value = 1
    If mColumnCount <> Value Then
        mColumnCount = Value
        mView.Columns = Value
        If mBoundColumn > mColumnCount Then mBoundColumn = mColumnCount
        RowsChanged
    End If
End Property

Public Property Get BoundColumn() As Long
    BoundColumn = mBoundColumn
End Property
Public Property Let BoundColumn(ByVal Value As Long)
    If Value < 1 Then Value = 1
    If Value > mColumnCount Then Value = mColumnCount
    mBoundColumn = Value
End Property

' Null while no row is selected.
Public Property Get Value() As Variant
    mCore.FollowCells
    Value = mRows.Given(mListIndex, mBoundColumn - 1)
End Property
Attribute Value.VB_UserMemId = 0
Public Property Let Value(ByVal NewValue As Variant)
    Dim Row As Long
    Row = -1
    If Not IsNull(NewValue) Then
        Row = mRows.Find(CStr(NewValue), mBoundColumn - 1, vbTextCompare)
        If Row < 0 Then Err.Raise 380, "CalcForms", "Could not set the Value property. Invalid property value."
    End If
    SetListIndex Row, False
End Property

Public Property Get Text() As String
    mCore.FollowCells
    Text = mRows.Text(mListIndex, ShownColumn())
End Property
Public Property Let Text(ByVal NewText As String)
    Value = NewText
End Property

Public Property Get List(Optional ByVal Row As Variant, Optional ByVal Column As Variant) As Variant
    mCore.FollowCells
    If IsMissing(Row) Then
        List = mRows.ToArray(mColumnCount)
        Exit Property
    End If
    If IsMissing(Column) Then Column = 0
    If CLng(Row) < 0 Or CLng(Row) >= mRows.Count Or CLng(Column) < 0 Then
        Err.Raise 381, "CalcForms", "Could not get the List property. Invalid property array index."
    End If
    List = mRows.Given(CLng(Row), CLng(Column))
End Property
Public Property Let List(Optional ByVal Row As Variant, Optional ByVal Column As Variant, ByVal Value As Variant)
    RefuseBoundRows
    If IsMissing(Row) Then
        mRows.Assign Value
        mListIndex = -1
        mSelectedCsv = ""
        mAnchorIndex = -1
    Else
        If IsMissing(Column) Then Column = 0
        mRows.SetCell CLng(Row), CLng(Column), CStr(Value)
    End If
    RowsChanged
End Property

' Without a row this is the selected row, without either the whole list, columns by rows. Null where there is no cell.
Public Property Get Column(Optional ByVal ColumnIndex As Variant, Optional ByVal Row As Variant) As Variant
    mCore.FollowCells
    If IsMissing(ColumnIndex) And IsMissing(Row) Then
        Column = mRows.Turned(mRows.ToArray(mColumnCount))
        Exit Property
    End If
    If IsMissing(Row) Then Row = mListIndex
    Column = mRows.Given(CLng(Row), CLng(ColumnIndex))
End Property
Public Property Let Column(Optional ByVal ColumnIndex As Variant, Optional ByVal Row As Variant, ByVal Value As Variant)
    If IsMissing(ColumnIndex) And IsMissing(Row) Then
        List = mRows.Turned(Value)
    Else
        If IsMissing(Row) Then Row = mListIndex
        List(Row, ColumnIndex) = Value
    End If
End Property

Public Property Get TextColumn() As Long
    TextColumn = mTextColumn
End Property
Public Property Let TextColumn(ByVal Value As Long)
    If Value < -1 Then Err.Raise 380, "CalcForms", "Could not set the TextColumn property. Invalid property value."
    mTextColumn = Value
End Property

Public Property Get RowSource() As String
    RowSource = mCore.RowSource
End Property
Public Property Let RowSource(ByVal Value As String)
    mCore.RowSource = Value
End Property

Public Sub AddItem(Optional ByVal Item As Variant, Optional ByVal Index As Variant)
    Dim At As Long
    RefuseBoundRows
    At = mRows.Add(Item, Index, mColumnCount)
    If mListIndex >= At And At < mRows.Count - 1 Then mListIndex = mListIndex + 1
    If At < mRows.Count - 1 Then ShiftSelected At, 1
    RowsChanged
End Sub

Public Sub RemoveItem(ByVal Index As Long)
    If Len(mCore.RowSource) > 0 Then Err.Raise -2147467259, "CalcForms", "Unspecified error"
    mRows.Remove Index
    ShiftSelected Index, -1
    If mListIndex = Index Then
        mListIndex = -1
    ElseIf mListIndex > Index Then
        mListIndex = mListIndex - 1
    End If
    RowsChanged
End Sub

' Code cannot change rows that come from a RowSource.
Private Sub RefuseBoundRows()
    If Len(mCore.RowSource) > 0 Then Err.Raise 70, "CalcForms", "Permission denied"
End Sub

Private Function ShownColumn() As Long
    If mTextColumn > 0 Then ShownColumn = mTextColumn - 1
End Function

Public Property Get Selected(ByVal Index As Long) As Boolean
    Selected = IsSelected(Index)
End Property
Public Property Let Selected(ByVal Index As Long, ByVal Value As Boolean)
    If Index < 0 Or Index >= mRows.Count Then Exit Property
    If mMultiSelect = fmMultiSelectSingle Then
        If Value Then
            SetListIndex Index, False
        ElseIf mListIndex = Index Then
            SetListIndex -1, False
        End If
    Else
        SetSelected Index, Value
        If Value Then
            mListIndex = Index
            mAnchorIndex = Index
        ElseIf mListIndex = Index Then
            mListIndex = FirstSelectedIndex()
        End If
        mCore.MarkDirty
    End If
End Property

Public Sub AddRow(ByVal FirstColumn As String, ByVal SecondColumn As String)
    mRows.Add FirstColumn, mRows.Count, 2
    mRows.SetCell mRows.Count - 1, 1, SecondColumn
    RowsChanged
End Sub

Public Sub Clear()
    If Len(mCore.RowSource) > 0 Then Err.Raise -2147467259, "CalcForms", "Unspecified error"
    Dim Changed As Boolean
    Changed = (mListIndex >= 0)
    mRows.Clear
    mListIndex = -1
    mTopIndex = -1
    mSelectedCsv = ""
    mAnchorIndex = -1
    RowsChanged
    If Changed Then mCore.KeepCell
    If Changed Then RaiseEvent Change
End Sub

Public Function Diagnostics() As String
    Diagnostics = _
        "count=" & CStr(mRows.Count) & _
        ";index=" & CStr(mListIndex) & _
        ";value=" & Value & _
        ";multiselect=" & CStr(mMultiSelect) & _
        ";selected=" & SelectedSummary() & _
        ";columns=" & CStr(mColumnCount) & _
        ";bound_column=" & CStr(mBoundColumn) & _
        ";rows=" & mRows.Joined("|", vbTab) & _
        ";capabilities=" & mCore.CapabilityDescriptor
End Function

' --- IOxControl reducer input surface ---
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PlaceView
    mPressOnBar = False
    If Button = 1 Then mPressOnBar = mView.Press(X - ROW_INSET, Y - ROW_INSET, mTopIndex)
    If mPressOnBar Then Exit Sub
    PerformMouseDown Button, Shift, X, Y
    If Button = 1 Then SelectRowAt X, Y, Shift
End Sub

Private Property Get IOxRepeat_RepeatDelay() As Long
    IOxRepeat_RepeatDelay = mView.Bars.RepeatDelay
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    PlaceView
    mView.Repeat X - ROW_INSET, Y - ROW_INSET, mTopIndex
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mView.Release() Then Exit Sub
    PerformMouseUp Button, Shift, X, Y
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mView.Drag(X - ROW_INSET, Y - ROW_INSET, mTopIndex) Then Exit Sub
    RaiseEvent MouseMove(Button, Shift, X, Y)
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    ' The second of two quick presses on the bar is one more press.
    If mView.Bars.Holds(X - ROW_INSET, Y - ROW_INSET) Then
        IOxControl_OnMouseDown 1, 0, X, Y
        Exit Function
    End If
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent DblClick(Cancel)
    IOxControl_OnDblClick = Cancel.Value
End Function

' A click that picks the row that has the selection already is no Click (Excel 16.0).
Private Sub IOxControl_OnClick()
    If mPressOnBar Then
        mPressOnBar = False
        Exit Sub
    End If
    If mMultiSelect = fmMultiSelectSingle And Not mRowPicked Then Exit Sub
    mRowPicked = False
    RaiseEvent Click
End Sub

Private Property Get IOxControl_SupportsClick() As Boolean
    IOxControl_SupportsClick = mCore.SupportsClick
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
    IOxControl_HasPressedVisual = mCore.HasPressedVisual
End Property

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Post As Integer
    Post = PerformKeyDown(KeyCode, Shift)
    mRowPicked = False
    If Post <> 0 Then
        Select Case Post
            Case OX_KEY_UP
                MoveSelection -1, Shift
            Case OX_KEY_DOWN
                MoveSelection 1, Shift
            Case OX_KEY_PAGE_UP
                MoveSelection -PageStep(), Shift
            Case OX_KEY_PAGE_DOWN
                MoveSelection PageStep(), Shift
            Case OX_KEY_HOME
                If mRows.Count > 0 Then SelectIndexFromUser 0, Shift
            Case OX_KEY_END
                If mRows.Count > 0 Then SelectIndexFromUser mRows.Count - 1, Shift
            Case OX_KEY_SPACE
                If mListIndex >= 0 And Not mCore.Locked Then ToggleCurrentFromKeyboard Shift
        End Select
        If mRowPicked Then IOxControl_OnClick
    End If
    IOxControl_OnKeyDown = Post
End Function

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    IOxControl_OnKeyUp = PerformKeyUp(KeyCode, Shift)
End Function

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
    If Len(Text) > 0 Then PerformKeyPress AscW(Left$(Text, 1))
End Sub

Private Sub IOxControl_OnEnter()
    If Not mFocused Then
        mFocused = True
        mCore.MarkDirty
    End If
    RaiseEvent Enter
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
    RaiseEvent AfterUpdate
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

Private Function IOxControl_TryKeyboardActivate(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal HasDefaultButton As Boolean) As Boolean
    IOxControl_TryKeyboardActivate = False
End Function

Private Function IOxControl_OnPaste(ByVal Text As String, ByVal Action As Integer, ByVal Shift As Integer) As Boolean
    IOxControl_OnPaste = False
End Function

Private Function IOxControl_OnCopy() As String
    IOxControl_OnCopy = ""
End Function

Private Function IOxControl_OnCut() As String
    IOxControl_OnCut = ""
End Function

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "listbox"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = Value & ""
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
    IOxControl_AccessibilitySelected = (mListIndex >= 0)
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
    IOxControl_AccessibilitySelectionStart = mListIndex
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
    IOxControl_AccessibilitySelectionLength = SelectedCount()
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
    IOxControl_AccessibilitySelectionText = SelectedText()
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "selection,value"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = mRows.Count
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = mColumnCount
End Property

' --- Runtime-facing event helpers ---
Public Sub PerformMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
End Sub

Public Sub PerformMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

Public Function PerformKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim helper As ReturnInteger
    Set helper = New ReturnInteger
    helper.Value = KeyCode
    RaiseEvent KeyDown(helper, Shift)
    PerformKeyDown = helper.Value
End Function

Public Function PerformKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim helper As ReturnInteger
    Set helper = New ReturnInteger
    helper.Value = KeyCode
    RaiseEvent KeyUp(helper, Shift)
    PerformKeyUp = helper.Value
End Function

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

Public Function PerformBeforeUpdate() As Boolean
    Dim cancel As ReturnBoolean
    Set cancel = New ReturnBoolean
    RaiseEvent BeforeUpdate(cancel)
    PerformBeforeUpdate = cancel.Value
End Function

' Font (FM20 Font object). A write that changes the name or size snaps the height to whole rows
' while IntegralHeight is True; the core calls FontChanged after it has taken the new values.
Public Property Get Font() As Font
    Set Font = mCore.FontObject()
End Property
Public Property Set Font(ByVal Value As Font)
    mCore.FontObject().Assign Value
End Property

Public Property Get BorderStyle() As fmBorderStyle
    BorderStyle = mCore.BorderStyle
End Property
Public Property Let BorderStyle(ByVal Value As fmBorderStyle)
    Dim Previous As fmBorderStyle
    Previous = mCore.BorderStyle
    If Previous = Value Then Exit Property
    mCore.BorderStyle = Value
    If mIntegralHeight Then SnapToWholeRows True, Previous
    ClampTopIndex
End Property

' A ListBox loaded from a persisted form scrolls Height 72 as 8 rows (native run 8); one created by
' Controls.Add scrolls it as 7 (native round 14, native-round14.json).
Public Sub MarkFromDesigner()
    mDesigner = True
End Sub

Friend Sub FontChanged()
    If mIntegralHeight Then SnapToWholeRows False, mCore.BorderStyle
    ClampTopIndex
End Sub

' Snap the public height down to whole rows (native, round 13, .118). The input is the layout height
' when there is one, otherwise the written Height; the result becomes both heights and is never above
' the input. A written Height that is an exact multiple of the row loses a row; a snapped one keeps
' it (stored heights carry up to 0.3px of rounding). A BorderStyle change measures at 96 dpi and
' reads the available height with the old chrome; Font and IntegralHeight changes measure at the
' form's zoom.
Private Sub SnapToWholeRows(ByVal BorderChange As Boolean, ByVal PreviousBorder As fmBorderStyle)
    Dim Source As Single, Dpi As Single, RowPx As Long, ChromePx As Long, AvailablePx As Long
    Dim Rows As Double, Whole As Long, Snapped As Single, Written As Boolean
    If mHasLayoutHeight Then
        Source = mLayoutHeight
    Else
        Source = mCore.Height
        Written = True
    End If
    If BorderChange Then Dpi = 96 Else Dpi = ZoomDpi()
    RowPx = mView.RowPixels(Dpi)
    ChromePx = FixedPixels(mCore.BorderStyle, Dpi)
    If BorderChange Then AvailablePx = FixedPixels(PreviousBorder, Dpi) Else AvailablePx = ChromePx
    Rows = (Source * Dpi / 72 - AvailablePx) / RowPx
    If Written Then
        Whole = -Int(-(Rows - 0.000001)) - 1
    Else
        Whole = Int(Rows + 0.3 / RowPx)
    End If
    If Whole < 0 Then Whole = 0
    Snapped = (ChromePx + Whole * RowPx) * 72 / Dpi
    If Snapped > Source Then Snapped = Source
    mCore.Height = Snapped
    mLayoutHeight = Snapped
    mLayoutDpi = Dpi
    mHasLayoutHeight = True
    mViewportHeight = Snapped
    mViewportSourceHeight = Snapped
    mCore.MarkDirty
End Sub

Private Function ZoomDpi() As Single
    ZoomDpi = 96! * mCore.HostZoom() / 100!
End Function

' Border thickness in device pixels, both sides together: a single-line border is 2px at any dpi, the
' default sunken edge is 4px at 96 dpi and scales with the dpi.
Private Function ChromePixels(ByVal Style As fmBorderStyle, ByVal Dpi As Single) As Long
    If Style = fmBorderStyleSingle Then
        ChromePixels = 2
    Else
        ChromePixels = Int(4 * Dpi / 96 + 0.5)
    End If
End Function

' What the rows don't have of the height: the border, the heads and the bar along the bottom.
Private Function FixedPixels(ByVal Style As fmBorderStyle, ByVal Dpi As Single) As Long
    FixedPixels = ChromePixels(Style, Dpi) + mView.ExtraPixels(Dpi, ClientWidth(), HasOverflow(Dpi))
End Function

' Whether there are more rows than fit without a bar along the bottom.
Private Function HasOverflow(ByVal Dpi As Single) As Boolean
    Dim Room As Single
    Room = mCore.Height * Dpi / 72 - ChromePixels(mCore.BorderStyle, Dpi) - mView.ExtraPixels(Dpi, 100000, False)
    HasOverflow = mRows.Count * mView.RowPixels(Dpi) > Room + 0.5
End Function

Private Function HasBottomBar(ByVal Dpi As Single) As Boolean
    HasBottomBar = mView.BottomBar(ClientWidth(), HasOverflow(Dpi))
End Function

Private Sub SelectRowAt(ByVal X As Single, ByVal Y As Single, ByVal Shift As Integer)
    Dim Row As Long
    If Y >= EffectiveViewportHeight() - ROW_INSET Then Exit Sub
    Row = mView.RowAt(X - ROW_INSET, Y - ROW_INSET, mTopIndex)
    If Row < 0 Then Exit Sub
    If mMultiSelect = fmMultiSelectExtended And (Shift And (SHIFT_MASK Or CTRL_MASK)) = CTRL_MASK Then
        ' Ctrl with an arrow key only moves the focus, Ctrl with a click also chooses the row or gives it up.
        If Not mCore.Locked Then ToggleSelected Row, True
    Else
        SelectIndexFromUser Row, Shift
    End If
End Sub

' Full rows determine keyboard travel; a partially visible last row still limits
' the public TopIndex. Keep these separate, as observed at Height=72.
'
' Native scroll range (round 13): once the control has a layout height, its rows are whole and follow
' that height at the dpi it was snapped at (a border snap measures at 96 dpi, a font or IntegralHeight
' snap at the form's zoom). Before that, with IntegralHeight True, a written height scrolls at 96 dpi
' row metrics (a 150% form behaves like 100%) and a leftover under a tenth of a row is not a row
' (Height 72 holds 7 rows, 73 holds 8); with IntegralHeight False the partial row counts at the
' form's zoom. A ListBox loaded from a persisted form counts any leftover as a row (Height 72 holds
' 8 rows: native run 8, a designer ListBox).
Private Function VisibleRows(ByVal IncludePartial As Boolean) As Long
    Dim Rows As Double, Dpi As Single, Tolerance As Double, RowPoints As Single, ChromePoints As Single
    If mHasLayoutHeight Then
        Dpi = mLayoutDpi
    ElseIf mIntegralHeight Then
        Dpi = 96
        If Not mDesigner Then Tolerance = 0.1
    Else
        Dpi = ZoomDpi()
    End If
    RowPoints = mView.RowPixels(Dpi) * 72! / Dpi
    ChromePoints = FixedPixels(mCore.BorderStyle, Dpi) * 72! / Dpi
    If mHasLayoutHeight Then
        Rows = (mLayoutHeight - ChromePoints) / RowPoints
        VisibleRows = CLng(Int(Rows + 0.5))
    Else
        Rows = (mCore.Height - ChromePoints) / RowPoints
        If IncludePartial Then
            VisibleRows = -CLng(Int(-(Rows - Tolerance - 0.0001)))
        Else
            VisibleRows = CLng(Int(Rows + 0.0001))
        End If
    End If
    If VisibleRows < 1 Then VisibleRows = 1
End Function

Private Function EffectiveViewportHeight() As Single
    If Not mHasShown Then
        EffectiveViewportHeight = mCore.Height
        Exit Function
    End If
    ' The FRM materializer and internal layout code can resize through Core.
    If mViewportSourceHeight <> mCore.Height Then
        mViewportHeight = mCore.Height
        mViewportSourceHeight = mCore.Height
        ClampTopIndex
    End If
    EffectiveViewportHeight = mViewportHeight
End Function

Private Function PageStep() As Long
    PageStep = VisibleRows(False) - 1
    If PageStep < 1 Then PageStep = 1
End Function

Private Function MaximumTopIndex() As Long
    MaximumTopIndex = mRows.Count - VisibleRows(Not mLastRowWhole)
    If MaximumTopIndex < 0 Then MaximumTopIndex = 0
End Function

Private Sub ClampTopIndex()
    If mRows.Count = 0 Then
        mTopIndex = -1
    Else
        If mTopIndex < 0 Then mTopIndex = 0
        If mTopIndex > MaximumTopIndex() Then mTopIndex = MaximumTopIndex()
    End If
End Sub

Private Sub EnsureRowVisible(ByVal Index As Long, ByVal FromUser As Boolean)
    If Index < 0 Then Exit Sub
    Dim Rows As Long
    Rows = VisibleRows(Not (FromUser Or mLastRowWhole))
    If Index < mTopIndex Then mTopIndex = Index
    If Index >= mTopIndex + Rows Then mTopIndex = Index - Rows + 1
    ClampTopIndex
End Sub

Private Sub MoveSelection(ByVal Delta As Long, ByVal Shift As Integer)
    If mRows.Count = 0 Then Exit Sub

    Dim NextIndex As Long
    If mListIndex < 0 Then
        If Delta < 0 Then
            NextIndex = mRows.Count - 1
        Else
            NextIndex = 0
        End If
    Else
        NextIndex = mListIndex + Delta
        If NextIndex < 0 Then NextIndex = 0
        If NextIndex >= mRows.Count Then NextIndex = mRows.Count - 1
    End If

    SelectIndexFromUser NextIndex, Shift
End Sub

Private Sub SelectIndexFromUser(ByVal NewIndex As Long, ByVal Shift As Integer)
    If mCore.Locked Then Exit Sub
    EnsureRowVisible NewIndex, True
    If mMultiSelect = fmMultiSelectSingle Then
        SetListIndex NewIndex, True
    ElseIf mMultiSelect = fmMultiSelectMulti Then
        ToggleSelected NewIndex, True
    Else
        If (Shift And SHIFT_MASK) <> 0 Then
            SelectRange NewIndex, True
        ElseIf (Shift And CTRL_MASK) <> 0 Then
            mListIndex = NewIndex
            mCore.MarkDirty
        Else
            SelectOnlyFromUser NewIndex
        End If
    End If
End Sub

Private Sub ToggleCurrentFromKeyboard(ByVal Shift As Integer)
    If mMultiSelect = fmMultiSelectSingle Then Exit Sub
    If mMultiSelect = fmMultiSelectExtended And (Shift And CTRL_MASK) = 0 Then Exit Sub
    ToggleSelected mListIndex, True
End Sub

Private Sub SetListIndex(ByVal NewIndex As Long, ByVal FromUser As Boolean)
    If NewIndex < -1 Or NewIndex >= mRows.Count Then Err.Raise 380, "ListBox", "Invalid ListIndex"
    If mListIndex = NewIndex Then Exit Sub

    mListIndex = NewIndex
    EnsureRowVisible NewIndex, FromUser
    SelectOnly NewIndex
    If FromUser Then
        mEditDirty = True
        mRowPicked = True
    End If
    mCore.KeepCell
    RaiseEvent Change
    If Not FromUser And NewIndex >= 0 Then RaiseEvent Click
    mCore.MarkDirty
End Sub

Private Sub RowsChanged()
    mTextsStale = True
    If mListIndex >= mRows.Count Then mListIndex = -1
    ' Where several rows can be selected, ListIndex is the row with the focus, and there is always one.
    If mMultiSelect <> fmMultiSelectSingle And mListIndex < 0 And mRows.Count > 0 Then mListIndex = 0
    TrimSelectedToCount
    ClampTopIndex
    mCore.MarkDirty
End Sub

' The texts of the rows, made once before they are drawn: code may add the rows one by one.
Friend Sub PrepareText()
    If Not mTextsStale Then Exit Sub
    mTextsStale = False
    mCore.DisplayText = JoinedDisplayText()
    Dim Parts As Collection, I As Long, Column As Long
    Set Parts = New Collection
    For I = 0 To mRows.Count - 1
        For Column = 0 To mColumnCount - 1
            Parts.Add mRows.Text(I, Column)
        Next Column
    Next I
    If mView.Heads Then
        For Column = 0 To mColumnCount - 1
            Parts.Add mRows.HeadText(Column)
        Next Column
    End If
    mCore.SetTextParts Parts
End Sub

Private Function JoinedDisplayText() As String
    Dim Row As Long
    For Row = 0 To mRows.Count - 1
        If Row > 0 Then JoinedDisplayText = JoinedDisplayText & vbLf
        JoinedDisplayText = JoinedDisplayText & RowDisplayText(Row)
    Next Row
End Function

Private Function RowDisplayText(ByVal Row As Long) As String
    Dim I As Long
    For I = 0 To mColumnCount - 1
        If I > 0 Then RowDisplayText = RowDisplayText & "  "
        RowDisplayText = RowDisplayText & mRows.Text(Row, I)
    Next I
End Function

Private Sub SelectOnly(ByVal Index As Long)
    mSelectedCsv = ""
    If Index >= 0 And Index < mRows.Count Then SetSelected Index, True
    mAnchorIndex = Index
End Sub

Private Sub SelectOnlyFromUser(ByVal Index As Long)
    If IsOnlySelected(Index) And mListIndex = Index Then Exit Sub
    mListIndex = Index
    SelectOnly Index
    mEditDirty = True
    mCore.MarkDirty
    mCore.KeepCell
    RaiseEvent Change
End Sub

Private Sub ToggleSelected(ByVal Index As Long, ByVal FromUser As Boolean)
    If Index < 0 Or Index >= mRows.Count Then Exit Sub
    SetSelected Index, Not IsSelected(Index)
    mListIndex = Index
    mAnchorIndex = Index
    If FromUser Then
        mEditDirty = True
        mCore.KeepCell
        RaiseEvent Change
    End If
    mCore.MarkDirty
End Sub

Private Sub SelectRange(ByVal Index As Long, ByVal FromUser As Boolean)
    If Index < 0 Or Index >= mRows.Count Then Exit Sub
    If mAnchorIndex < 0 Then mAnchorIndex = mListIndex
    If mAnchorIndex < 0 Then mAnchorIndex = Index
    Dim StartIndex As Long, EndIndex As Long
    If mAnchorIndex < Index Then
        StartIndex = mAnchorIndex
        EndIndex = Index
    Else
        StartIndex = Index
        EndIndex = mAnchorIndex
    End If
    mSelectedCsv = ""
    Dim I As Long
    For I = StartIndex To EndIndex
        SetSelected I, True
    Next I
    mListIndex = Index
    If FromUser Then
        mEditDirty = True
        mCore.KeepCell
        RaiseEvent Change
    End If
    mCore.MarkDirty
End Sub

Private Function IsSelected(ByVal Index As Long) As Boolean
    IsSelected = (InStr(1, mSelectedCsv, "," & CStr(Index) & ",", vbBinaryCompare) > 0)
End Function

Private Sub SetSelected(ByVal Index As Long, ByVal Value As Boolean)
    Dim Token As String
    Token = "," & CStr(Index) & ","
    If Value Then
        If Not IsSelected(Index) Then mSelectedCsv = mSelectedCsv & Token
    ElseIf IsSelected(Index) Then
        mSelectedCsv = Replace(mSelectedCsv, Token, "")
    End If
End Sub

' Rows from From on have moved by one, down (1) or up (-1).
Private Sub ShiftSelected(ByVal From As Long, ByVal By As Long)
    Dim Old As String, I As Long
    Old = mSelectedCsv
    mSelectedCsv = ""
    For I = 0 To mRows.Count
        If InStr(1, Old, "," & CStr(I) & ",", vbBinaryCompare) > 0 Then
            If I < From Then
                SetSelected I, True
            ElseIf By > 0 Or I > From Then
                SetSelected I + By, True
            End If
        End If
    Next I
End Sub

Private Function IsOnlySelected(ByVal Index As Long) As Boolean
    IsOnlySelected = IsSelected(Index) And SelectedCount() = 1
End Function

Private Function FirstSelectedIndex() As Long
    Dim I As Long
    For I = 0 To mRows.Count - 1
        If IsSelected(I) Then
            FirstSelectedIndex = I
            Exit Function
        End If
    Next I
    FirstSelectedIndex = -1
End Function

Private Function SelectedCount() As Long
    Dim Count As Long
    Dim I As Long
    For I = 0 To mRows.Count - 1
        If IsSelected(I) Then Count = Count + 1
    Next I
    SelectedCount = Count
End Function

Private Function SelectedSummary() As String
    Dim Text As String
    Dim I As Long
    For I = 0 To mRows.Count - 1
        If IsSelected(I) Then
            If Len(Text) > 0 Then Text = Text & ","
            Text = Text & CStr(I)
        End If
    Next I
    SelectedSummary = Text
End Function

Private Function SelectedText() As String
    Dim Text As String
    Dim I As Long
    For I = 0 To mRows.Count - 1
        If IsSelected(I) Then
            If Len(Text) > 0 Then Text = Text & "|"
            Text = Text & mRows.Text(I, mBoundColumn - 1)
        End If
    Next I
    SelectedText = Text
End Function

Private Sub TrimSelectedToCount()
    Dim OldCsv As String
    If Len(mSelectedCsv) = 0 Then Exit Sub
    OldCsv = mSelectedCsv
    mSelectedCsv = ""
    Dim I As Long
    For I = 0 To mRows.Count - 1
        If InStr(1, OldCsv, "," & CStr(I) & ",", vbBinaryCompare) > 0 Then SetSelected I, True
    Next I
End Sub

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
    Dim NewHeads As Boolean
    If mView.Heads Then NewHeads = mRows.TakeHeads(mCore.HeadCells())
    If IsEmpty(Value) Then
        mRows.Clear
        mListIndex = -1
    ElseIf Not mRows.AssignRange(Value, mCore.CellAtOnce) And Not NewHeads Then
        Exit Sub
    End If
    If mListIndex >= mRows.Count Then mListIndex = -1
    RowsChanged
End Sub

Private Property Get IOxCellBound_CellValue() As Variant
    IOxCellBound_CellValue = mRows.Given(mListIndex, mBoundColumn - 1)
End Property

Private Function IOxCellBound_TakeCell(ByVal Value As Variant) As Boolean
    Dim Row As Long
    If mCore.CellAtOnce Then Value = mRows.Plain(Value)
    Row = mRows.Find(CStr(Value & ""), mBoundColumn - 1, vbBinaryCompare)
    If Row = mListIndex Then Exit Function
    mListIndex = Row
    SelectOnly Row
    mCore.MarkDirty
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

Public Property Get ColumnHeads() As Boolean
    ColumnHeads = mView.Heads
End Property
Public Property Let ColumnHeads(ByVal Value As Boolean)
    mView.Heads = Value
    If Value Then mRows.TakeHeads mCore.HeadCells()
    RowsChanged
    Restyled
End Property

Public Property Get ListStyle() As Long
    ListStyle = mListStyle
End Property
Public Property Let ListStyle(ByVal Value As Long)
    If Value < 0 Or Value > 1 Then Err.Raise 380, "CalcForms", "Could not set the ListStyle property. Invalid property value."
    mListStyle = Value
    SetMarks
    Restyled
End Property

' --- Kept, without an effect yet ---
Public Property Get MatchEntry() As Long
    MatchEntry = mMatchEntry
End Property
Public Property Let MatchEntry(ByVal Value As Long)
    mMatchEntry = Value
End Property

Public Property Get IMEMode() As Long
    IMEMode = mIMEMode
End Property
Public Property Let IMEMode(ByVal Value As Long)
    mIMEMode = Value
End Property

Public Property Get ColumnWidths() As String
    ColumnWidths = mRows.ColumnWidths
End Property
Public Property Let ColumnWidths(ByVal Value As String)
    Dim Before As Boolean
    Before = HasBottomBar(ZoomDpi())
    mRows.ColumnWidths = Value
    If mHasShown And mIntegralHeight And HasBottomBar(ZoomDpi()) <> Before Then SnapToStyle
    ClampTopIndex
    mCore.MarkDirty
End Property
