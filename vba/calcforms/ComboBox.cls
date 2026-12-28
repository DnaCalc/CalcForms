Option Explicit
Implements IOxControl
Implements IOxRepeat
Implements IOxCellBound
Implements IOxDropDown

' Representative MSForms-shaped ComboBox. The editable text, list collection,
' selected row, and dropdown state live in VBA. The renderer draws the edit field,
' drop button, and a representative popup surface; exact native popup behavior
' remains oracle-gated.

Public Event DropButtonClick()
Public Event Change()
Public Event Click()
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
Public Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As Integer, ByVal Shift As Integer)

Private Const OX_KEY_ENTER As Integer = 13
Private Const OX_KEY_ESCAPE As Integer = 27
Private Const OX_KEY_UP As Integer = 38
Private Const OX_KEY_DOWN As Integer = 40
Private Const OX_KEY_F4 As Integer = 115
Private Const OX_SHIFT_ALT As Integer = 4
Private Const OX_KEY_PAGE_UP As Integer = 33
Private Const OX_KEY_PAGE_DOWN As Integer = 34
Private Const OX_KEY_END As Integer = 35
Private Const OX_KEY_HOME As Integer = 36
Private Const BUTTON_WIDTH As Single = 14.5
Private Const LIST_INSET As Single = 0.75

Private mCore As OxControlCore
Private mRows As OxListRows
Private mColumnCount As Long
Private mBoundColumn As Long
Private mTextColumn As Long
Private mListIndex As Long
Private mDropDownOpen As Boolean
Private mFocused As Boolean
Private mEditDirty As Boolean
' The text's caret, selection and editing are a TextBox's. It is on no form and its events reach nobody.
Private mEditor As TextBox
Private mStyle As Long ' 0 drop-down combo, 2 drop-down list: the text is always a row
Private mSelected As Boolean ' code chose letters in a drop-down list, which otherwise has its whole text selected
Private mMatchEntry As Long ' 0 first letter, 1 complete, 2 none
Private mTyped As String ' the letters that a drop-down list matched so far
Private mListRows As Long
Private mListWidth As Single
Private mEnterFieldBehavior As Long
' The open list, from the control's own corner, and its rows in view.
Private mListTop As Single
Private mListHeight As Single
Private mView As OxListView
Private mTopRow As Long
Private mViewRows As Long
Private mHotRow As Long

' Kept for code that reads them back; they change nothing yet.
Private mMatchRequired As Boolean
Private mIMEMode As Long
Private mAutoTab As Boolean
Private mAutoWordSelect As Boolean
Private mDragBehavior As Long
Private mDropButtonStyle As Long
Private mShowDropButtonWhen As Long

Private Sub Class_Initialize()
    Set mCore = Nothing
    Set mRows = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlComboBox
    Set mEditor = New TextBox
    mStyle = 0
    mMatchEntry = 1
    mListRows = 8
    mEnterFieldBehavior = 0
    mTopRow = 0
    mHotRow = -1
    Set mRows = New OxListRows
    mColumnCount = 1
    mBoundColumn = 1
    mTextColumn = -1
    mListIndex = -1
    mDropDownOpen = False
    mFocused = False
    mEditDirty = False
    Set mView = New OxListView
    mView.Attach mCore, mRows
    mMatchRequired = False
    mIMEMode = 0
    mAutoTab = False
    mAutoWordSelect = True
    mDragBehavior = 0
    mDropButtonStyle = 1
    mShowDropButtonWhen = 2
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    PlaceEditor
    OxThemePaintComboBox mCore, Surface, mEditor, (mFocused And mCore.FocusShown), BUTTON_WIDTH
End Sub

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = False
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = Nothing
End Property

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

Public Property Get Text() As String
    mCore.FollowCells
    Text = mCore.DisplayText
End Property
' Text that is a row, in any case, selects the row and takes its text: Change, then Click. Other
' text raises Change only (Excel 16.0.20625).
Public Property Let Text(ByVal Value As String)
    TakeText Value, "Text"
End Property

' A drop-down list takes only the text of a row. Its Value may also become empty, its Text may not.
Private Sub TakeText(ByVal Value As String, ByVal Member As String)
    Dim Row As Long
    Row = mRows.Find(Value, ShownColumn(), vbTextCompare)
    If Row >= 0 Then Value = mRows.Text(Row, ShownColumn())
    If mStyle = 2 And Row < 0 And (Len(Value) > 0 Or Member = "Text") Then
        Err.Raise 380, "CalcForms", "Could not set the " & Member & " property. Invalid property value."
    End If
    mListIndex = Row
    If mCore.DisplayText = Value Then Exit Property
    mCore.DisplayText = Value
    mCore.MarkDirty
    mCore.KeepCell
    RaiseEvent Change
    If Row >= 0 Then RaiseEvent Click
End Sub

' The selected row's BoundColumn, its number when BoundColumn is 0, or the text without a row.
Public Property Get Value() As Variant
    mCore.FollowCells
    Value = mCore.DisplayText
    If mListIndex < 0 Then Exit Property
    If mBoundColumn = 0 Then
        Value = mListIndex
    ElseIf mBoundColumn - 1 <> ShownColumn() Then
        Value = mRows.Cell(mListIndex, mBoundColumn - 1)
    End If
End Property
Attribute Value.VB_UserMemId = 0
Public Property Let Value(ByVal NewValue As Variant)
    Dim Row As Long
    If mBoundColumn - 1 <> ShownColumn() And Not IsNull(NewValue) Then
        If mBoundColumn = 0 Then
            Row = CLng(NewValue)
        Else
            Row = mRows.Find(CStr(NewValue), mBoundColumn - 1, vbTextCompare)
        End If
        If Row >= 0 Then
            SetListIndex Row, False
            Exit Property
        End If
    End If
    TakeText NewValue & "", "Value"
End Property

Public Property Get ColumnCount() As Long
    ColumnCount = mColumnCount
End Property
Public Property Let ColumnCount(ByVal Value As Long)
    If Value < 1 Then Value = 1
    mColumnCount = Value
    mView.Columns = Value
    mCore.MarkDirty
End Property

Public Property Get BoundColumn() As Long
    BoundColumn = mBoundColumn
End Property
Public Property Let BoundColumn(ByVal Value As Long)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the BoundColumn property. Invalid property value."
    mBoundColumn = Value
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
    RowsChanged
End Sub

Public Sub RemoveItem(ByVal Index As Long)
    If Len(mCore.RowSource) > 0 Then Err.Raise -2147467259, "CalcForms", "Unspecified error"
    mRows.Remove Index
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

Private Sub RowsChanged()
    mCore.MarkDirty
End Sub

Public Property Get DropDownOpen() As Boolean
    DropDownOpen = mDropDownOpen
End Property

Public Sub Clear()
    If Len(mCore.RowSource) > 0 Then Err.Raise -2147467259, "CalcForms", "Unspecified error"
    Dim Changed As Boolean
    Changed = (mListIndex >= 0 Or Len(mCore.DisplayText) > 0)
    mRows.Clear
    mListIndex = -1
    mCore.DisplayText = ""
    mCore.MarkDirty
    If Changed Then mCore.KeepCell
    If Changed Then RaiseEvent Change
End Sub

Public Sub DropDown()
    SetDropDownOpen True, True
End Sub

Public Sub CloseDropDown()
    SetDropDownOpen False, True
End Sub

Public Function Diagnostics() As String
    Diagnostics = _
        "count=" & CStr(mRows.Count) & _
        ";index=" & CStr(mListIndex) & _
        ";text=" & Text & _
        ";value=" & Value & _
        ";dropdown=" & CStr(mDropDownOpen) & _
        ";rows=" & mRows.Joined("|", vbTab) & _
        ";capabilities=" & mCore.CapabilityDescriptor
End Function

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Editor As IOxControl
    If mDropDownOpen And ListHolds(X + mCore.PaintLeft, Y + mCore.PaintTop) Then
        PressList X, Y
        Exit Sub
    End If
    RaiseEvent MouseDown(Button, Shift, X, Y)
    If Button <> 1 Then Exit Sub
    If X >= mCore.Width - BUTTON_WIDTH Or mStyle = 2 Then
        ToggleDropDown True
    Else
        CloseDropDown
        PlaceEditor
        Set Editor = mEditor
        Editor.OnMouseDown Button, Shift, X, Y
        mCore.MarkDirty
    End If
End Sub

Private Property Get IOxRepeat_RepeatDelay() As Long
    IOxRepeat_RepeatDelay = mView.Bars.RepeatDelay
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    PlaceView
    mView.Repeat X - LIST_INSET, Y - mListTop - LIST_INSET, mTopRow
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mView.Release() Then Exit Sub
    If mDropDownOpen And ListHolds(X + mCore.PaintLeft, Y + mCore.PaintTop) Then
        If RowAt(X, Y) >= 0 Then PickRow RowAt(X, Y)
        Exit Sub
    End If
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Row As Long, Editor As IOxControl
    If mView.Drag(X - LIST_INSET, Y - mListTop - LIST_INSET, mTopRow) Then Exit Sub
    If mDropDownOpen And ListHolds(X + mCore.PaintLeft, Y + mCore.PaintTop) Then
        Row = RowAt(X, Y)
        If Row < 0 Or Row = mHotRow Then Exit Sub
        mHotRow = Row
        mCore.MarkDirty
        Exit Sub
    End If
    RaiseEvent MouseMove(Button, Shift, X, Y)
    If (Button And 1) <> 0 And mStyle <> 2 And X < mCore.Width - BUTTON_WIDTH Then
        PlaceEditor
        Set Editor = mEditor
        Editor.OnMouseMove Button, Shift, X, Y
        mCore.MarkDirty
    End If
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Cancel As ReturnBoolean
    ' The second of two quick presses on the open list is one more press.
    If mDropDownOpen And ListHolds(X + mCore.PaintLeft, Y + mCore.PaintTop) Then
        PressList X, Y
        Exit Function
    End If
    Set Cancel = New ReturnBoolean
    RaiseEvent DblClick(Cancel)
    IOxControl_OnDblClick = Cancel.Value
End Function

' Click is a row's: PickRow raises it.
Private Sub IOxControl_OnClick()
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
    If Post <> 0 Then
        Select Case Post
            Case OX_KEY_F4
                ToggleDropDown True
            Case OX_KEY_DOWN
                If (Shift And OX_SHIFT_ALT) <> 0 Then
                    SetDropDownOpen True, True
                Else
                    MoveSelection 1
                End If
            Case OX_KEY_UP
                MoveSelection -1
            Case OX_KEY_PAGE_DOWN
                MoveSelection mListRows
            Case OX_KEY_PAGE_UP
                MoveSelection -mListRows
            Case OX_KEY_ENTER, OX_KEY_ESCAPE
                If mDropDownOpen Then
                    SetDropDownOpen False, True
                    mCore.TookKey = True
                End If
            Case Else
                If mStyle = 2 Then
                    If Post = OX_KEY_HOME Then MoveSelection -mRows.Count
                    If Post = OX_KEY_END Then MoveSelection mRows.Count
                Else
                    EditKey Post, Shift
                End If
        End Select
    End If
    IOxControl_OnKeyDown = Post
End Function

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    IOxControl_OnKeyUp = PerformKeyUp(KeyCode, Shift)
End Function

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
    If Len(Text) = 0 Then Exit Sub
    Dim KeyAscii As Integer
    KeyAscii = AscW(Left$(Text, 1))
    KeyAscii = PerformKeyPress(KeyAscii)
    If KeyAscii = 0 Or mCore.Locked Then Exit Sub
    If mStyle = 2 Then
        MatchRow ChrW$(KeyAscii)
        Exit Sub
    End If
    EnterText ChrW$(KeyAscii)
    CompleteText
End Sub

' Typed or pasted text, where the caret is.
Private Sub EnterText(ByVal Text As String)
    PlaceEditor
    mEditor.InsertText Text
    TakeEdit
End Sub

Private Sub EditKey(ByVal KeyCode As Integer, ByVal Shift As Integer)
    Dim Editor As IOxControl, Ignored As Integer
    PlaceEditor
    Set Editor = mEditor
    Ignored = Editor.OnKeyDown(KeyCode, Shift)
    TakeEdit
    If mEditor.Core.Dirty Then mCore.MarkDirty
    mEditor.Core.ClearDirty
End Sub

Private Sub TakeEdit()
    If mEditor.Text <> mCore.DisplayText Then ApplyUserText mEditor.Text
End Sub

' MatchEntry's extended matching: the first row that starts with the text completes it, and the
' letters that the person did not type are selected.
Private Sub CompleteText()
    Dim Row As Long, Typed As Long
    Typed = Len(mCore.DisplayText)
    If mMatchEntry <> 1 Or Typed = 0 Or mEditor.SelStart < Typed Then Exit Sub
    Row = mRows.FindStart(mCore.DisplayText, ShownColumn(), 0)
    If Row < 0 Then Exit Sub
    ApplyUserText mRows.Text(Row, ShownColumn())
    PlaceEditor
    mEditor.SelStart = Typed
    mEditor.SelLength = Len(mCore.DisplayText) - Typed
End Sub

' A letter typed in a drop-down list goes to the row that starts with the letters so far, or with it.
Private Sub MatchRow(ByVal Letter As String)
    Dim Row As Long
    Row = -1
    If mMatchEntry = 2 Then Exit Sub
    If mMatchEntry = 1 Then Row = mRows.FindStart(mTyped & Letter, ShownColumn(), 0)
    If Row >= 0 Then
        mTyped = mTyped & Letter
    Else
        mTyped = Letter
        Row = mRows.FindStart(Letter, ShownColumn(), mListIndex + 1)
    End If
    If Row >= 0 Then SetListIndex Row, True
End Sub

' The editor has the place, the look and the text of the box.
Private Sub PlaceEditor()
    Dim Edit As OxControlCore
    Set Edit = mEditor.Core
    Edit.NodeId = mCore.NodeId
    Edit.Left = mCore.PaintLeft
    Edit.Top = mCore.PaintTop
    Edit.Width = mCore.Width - BUTTON_WIDTH
    Edit.Height = mCore.Height
    Edit.Enabled = mCore.Enabled
    Edit.Locked = mCore.Locked
    Edit.ForeColor = mCore.ForeColor
    Edit.TextAlign = mCore.TextAlign
    Edit.FontSize = mCore.FontSize
    Edit.FocusShown = mCore.FocusShown
    If mEditor.Text <> mCore.DisplayText Then
        mEditor.Text = mCore.DisplayText
        mSelected = False
        mEditor.SelStart = 0
        mEditor.SelLength = 0
        If mFocused Then mEditor.SelLength = Len(mCore.DisplayText)
    End If
    If mStyle = 2 And Not mSelected Then
        mEditor.SelStart = 0
        mEditor.SelLength = Len(mCore.DisplayText)
    End If
    Edit.RunId = mCore.RunId
    Edit.MeasuredWidth = mCore.MeasuredWidth
    Edit.MeasuredHeight = mCore.MeasuredHeight
    Edit.CaretStopsMilliPtCsv = mCore.CaretStopsMilliPtCsv
End Sub

' --- The open list ---
Public Property Get ListNodeId() As Long
    ListNodeId = mCore.NodeId * 1000 + 910
End Property

' The form is about to measure its text: the open list's cells in view come after the box's text.
Public Sub PrepareText(ByVal FormHeight As Single)
    Dim Parts As Collection, Row As Long, Column As Long, Above As Single, Below As Single
    If Not mDropDownOpen Then
        mCore.DropTextParts
        Exit Sub
    End If
    mViewRows = mRows.Count
    If mViewRows > mListRows Then mViewRows = mListRows
    If mViewRows < 1 Then mViewRows = 1
    Above = mCore.PaintTop
    Below = FormHeight - Above - mCore.Height
    mListHeight = HeightOfRows()
    mListTop = mCore.Height
    If mListHeight > Below Then
        If Above > Below Then Below = Above
        mListTop = 0
        If mListHeight > Below Then
            mViewRows = Int((Below - HeightOfRows()) / mView.RowHeight() + mViewRows)
            If mViewRows < 1 Then mViewRows = 1
            mListHeight = HeightOfRows()
        End If
        mListTop = -mListHeight
        If Above < Below Then mListTop = mCore.Height
    End If
    If mTopRow > mRows.Count - mViewRows Then mTopRow = mRows.Count - mViewRows
    If mTopRow < 0 Then mTopRow = 0
    Set Parts = New Collection
    Parts.Add mCore.DisplayText
    For Row = mTopRow To mTopRow + mViewRows - 1
        For Column = 0 To mColumnCount - 1
            Parts.Add mRows.Text(Row, Column)
        Next Column
    Next Row
    If mView.Heads Then
        For Column = 0 To mColumnCount - 1
            Parts.Add mRows.HeadText(Column)
        Next Column
    End If
    mCore.SetTextParts Parts
End Sub

' The open list's height with mViewRows rows.
Private Function HeightOfRows() As Single
    HeightOfRows = mViewRows * mView.RowHeight() + mView.HeadHeight() + LIST_INSET * 2
    If mView.BottomBar(ListClientWidth(), mRows.Count > mViewRows) Then HeightOfRows = HeightOfRows + 12.75
End Function

Private Function ListClientWidth() As Single
    ListClientWidth = OpenWidth() - LIST_INSET * 2
End Function

Private Sub PlaceView()
    mView.Place ListClientWidth(), mListHeight - LIST_INSET * 2, mViewRows, mTopRow
End Sub

Public Sub PaintList(ByVal Surface As OxSceneBuilder, ByVal FormWidth As Single, ByVal FormHeight As Single)
    PlaceView
    OxThemePaintDropList mCore, Surface, mView, ListNodeId, mCore.PaintLeft, mCore.PaintTop + mListTop, OpenWidth(), mListHeight, _
        mTopRow, mHotRow, 1 + mViewRows * mColumnCount
End Sub

Private Function OpenWidth() As Single
    OpenWidth = mListWidth
    If OpenWidth <= 0 Then OpenWidth = mCore.Width
End Function

' Whether a point of the form lies on the open list.
Public Function ListHolds(ByVal X As Single, ByVal Y As Single) As Boolean
    If Not mDropDownOpen Or mListHeight = 0 Then Exit Function
    X = X - mCore.PaintLeft
    Y = Y - mCore.PaintTop - mListTop
    ListHolds = X >= 0 And X < OpenWidth() And Y >= 0 And Y < mListHeight
End Function

Private Function RowAt(ByVal X As Single, ByVal Y As Single) As Long
    PlaceView
    RowAt = mView.RowAt(X - LIST_INSET, Y - mListTop - LIST_INSET, mTopRow)
    If RowAt >= mTopRow + mViewRows Then RowAt = mTopRow + mViewRows - 1
End Function

Private Sub PressList(ByVal X As Single, ByVal Y As Single)
    PlaceView
    If mView.Press(X - LIST_INSET, Y - mListTop - LIST_INSET, mTopRow) Then Exit Sub
    If RowAt(X, Y) >= 0 Then mHotRow = RowAt(X, Y)
    mCore.MarkDirty
End Sub

Private Sub PickRow(ByVal Row As Long)
    SetDropDownOpen False, True
    If mCore.Locked Or Row = mListIndex Then Exit Sub
    SetListIndex Row, True
End Sub

Private Sub IOxControl_OnEnter()
    If Not mFocused Then
        mFocused = True
        mTyped = ""
        TellEditorFocus True
        mCore.MarkDirty
    End If
    RaiseEvent Enter
End Sub

Private Function IOxControl_OnExit() As Boolean
    IOxControl_OnExit = PerformExit()
    If Not IOxControl_OnExit Then
        If mDropDownOpen Then SetDropDownOpen False, True
        If mFocused Then
            mFocused = False
            TellEditorFocus False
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
    IOxControl_OnPaste = True
    If PerformBeforeDropOrPaste(Action, Shift) Or mStyle = 2 Then Exit Function
    EnterText mCore.FirstLine(Text)
End Function

Private Function IOxControl_OnCopy() As String
    PlaceEditor
    IOxControl_OnCopy = mEditor.SelText
End Function

Private Function IOxControl_OnCut() As String
    Dim Editor As IOxControl
    PlaceEditor
    If mStyle = 2 Then Exit Function
    Set Editor = mEditor
    IOxControl_OnCut = Editor.OnCut()
    TakeEdit
End Function

' --- The clipboard in code. Copy and Cut take the selected text. ---
Public Sub Copy()
    Dim Text As String
    Text = IOxControl_OnCopy()
    If Len(Text) > 0 Then mCore.PutOnClipboard Text
End Sub

Public Sub Cut()
    Dim Text As String
    If mStyle = 2 Then
        Text = IOxControl_OnCopy()
        If Len(Text) > 0 And Not mCore.Locked Then WriteOverList ""
    Else
        Text = IOxControl_OnCut()
    End If
    If Len(Text) > 0 Then mCore.PutOnClipboard Text
End Sub

Public Sub Paste()
    Dim Text As String
    If Not mCore.TakeFromClipboard(Text) Then Exit Sub
    If mStyle <> 2 Then
        IOxControl_OnPaste Text, fmActionPaste, 0
    ElseIf Not PerformBeforeDropOrPaste(fmActionPaste, 0) And Not mCore.Locked Then
        WriteOverList mCore.FirstLine(Text)
    End If
End Sub

' In Excel code can cut from and paste into a drop-down list. The row stays chosen, whatever its text is then, and no Change
' is raised.
Private Sub WriteOverList(ByVal Text As String)
    Dim Editor As IOxControl
    PlaceEditor
    Set Editor = mEditor
    If Len(Text) = 0 Then Text = Editor.OnCut() Else mEditor.InsertText Text
    mSelected = True
    mCore.DisplayText = mEditor.Text
    mCore.MarkDirty
    mCore.KeepCell
End Sub

Public Property Get CurX() As Long
    PlaceEditor
    CurX = mEditor.CurX
End Property
Public Property Let CurX(ByVal Value As Long)
    PlaceEditor
    mEditor.CurX = Value
    mCore.MarkDirty
End Property

Public Property Get CanPaste() As Boolean
    Dim Text As String
    If Not mCore.Locked Then CanPaste = mCore.TakeFromClipboard(Text)
End Property

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "combobox"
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
    If mListIndex >= 0 Then IOxControl_AccessibilitySelectionLength = 1
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
    If mListIndex >= 0 Then IOxControl_AccessibilitySelectionText = mRows.Text(mListIndex, ShownColumn())
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "textbox/list/value,expand-collapse,selection"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = mRows.Count
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = 1
End Property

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

Public Function PerformBeforeDropOrPaste(ByVal Action As Integer, ByVal Shift As Integer) As Boolean
    Dim cancel As ReturnBoolean
    Set cancel = New ReturnBoolean
    RaiseEvent BeforeDropOrPaste(cancel, Action, Shift)
    PerformBeforeDropOrPaste = cancel.Value
End Function

Private Sub ApplyUserText(ByVal NewText As String)
    If mCore.DisplayText = NewText Then Exit Sub
    mCore.DisplayText = NewText
    mListIndex = FindItem(NewText)
    mEditDirty = True
    mCore.MarkDirty
    mCore.KeepCell
    RaiseEvent Change
End Sub

Private Sub MoveSelection(ByVal Delta As Long)
    If mRows.Count = 0 Or mCore.Locked Then Exit Sub
    Dim NextIndex As Long
    mTyped = ""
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
    SetListIndex NextIndex, True
End Sub

Private Sub SetListIndex(ByVal NewIndex As Long, ByVal FromUser As Boolean)
    If NewIndex < -1 Then NewIndex = -1
    If NewIndex >= mRows.Count Then NewIndex = -1
    If mListIndex = NewIndex Then Exit Sub
    mListIndex = NewIndex
    mCore.DisplayText = mRows.Text(mListIndex, ShownColumn())
    If FromUser Then
        mEditDirty = True
    End If
    ShowRow mListIndex
    mCore.KeepCell
    RaiseEvent Change
    mCore.MarkDirty
    If NewIndex >= 0 Then RaiseEvent Click
End Sub

Private Sub ToggleDropDown(ByVal RaiseDropEvent As Boolean)
    SetDropDownOpen Not mDropDownOpen, RaiseDropEvent
End Sub

Private Sub SetDropDownOpen(ByVal Value As Boolean, ByVal RaiseDropEvent As Boolean)
    If mDropDownOpen = Value Then Exit Sub
    mDropDownOpen = Value
    mTopRow = 0
    mListHeight = 0
    If Value Then
        mViewRows = mListRows
        ShowRow mListIndex
    End If
    mCore.MarkDirty
    mCore.NoteList Me
    If RaiseDropEvent Then RaiseEvent DropButtonClick
End Sub

' The row is the marked one of the open list, and in view.
Private Sub ShowRow(ByVal Row As Long)
    mHotRow = Row
    If Row < 0 Then Exit Sub
    If Row < mTopRow Then mTopRow = Row
    If Row >= mTopRow + mViewRows Then mTopRow = Row - mViewRows + 1
End Sub

Private Property Get IOxDropDown_DropDownOpen() As Boolean
    IOxDropDown_DropDownOpen = mDropDownOpen
End Property

Private Property Get IOxDropDown_ListNodeId() As Long
    IOxDropDown_ListNodeId = ListNodeId
End Property

Private Sub IOxDropDown_PrepareText(ByVal FormHeight As Single)
    PrepareText FormHeight
End Sub

Private Sub IOxDropDown_PaintList(ByVal Surface As OxSceneBuilder, ByVal FormWidth As Single, ByVal FormHeight As Single)
    PaintList Surface, FormWidth, FormHeight
End Sub

Private Function IOxDropDown_ListHolds(ByVal X As Single, ByVal Y As Single) As Boolean
    IOxDropDown_ListHolds = ListHolds(X, Y)
End Function

Private Sub IOxDropDown_CloseDropDown()
    CloseDropDown
End Sub

Private Sub TellEditorFocus(ByVal Focused As Boolean)
    Dim Editor As IOxControl, Ignored As Boolean
    Set Editor = mEditor
    If Focused Then
        Editor.OnEnter
    Else
        Ignored = Editor.OnExit()
    End If
End Sub

Private Function FindItem(ByVal Value As String) As Long
    FindItem = mRows.Find(Value, ShownColumn(), vbBinaryCompare)
End Function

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
    IOxCellBound_CellValue = Value
End Property

Private Function IOxCellBound_TakeCell(ByVal Value As Variant) As Boolean
    If mCore.DisplayText = Value & "" Then Exit Function
    mCore.DisplayText = Value & ""
    mListIndex = FindItem(mCore.DisplayText)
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
Public Property Get ColumnHeads() As Boolean
    ColumnHeads = mView.Heads
End Property
Public Property Let ColumnHeads(ByVal Value As Boolean)
    mView.Heads = Value
    If Value Then mRows.TakeHeads mCore.HeadCells()
    mCore.MarkDirty
End Property

Public Property Get ListStyle() As Long
    ListStyle = mView.Marks
End Property
Public Property Let ListStyle(ByVal Value As Long)
    If Value < 0 Or Value > 1 Then Err.Raise 380, "CalcForms", "Could not set the ListStyle property. Invalid property value."
    mView.Marks = Value
    mCore.MarkDirty
End Property

Public Property Get MatchRequired() As Boolean
    MatchRequired = mMatchRequired
End Property
Public Property Let MatchRequired(ByVal Value As Boolean)
    mMatchRequired = Value
End Property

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
    SelectionMargin = mEditor.SelectionMargin
End Property
Public Property Let SelectionMargin(ByVal Value As Boolean)
    mEditor.SelectionMargin = Value
    mCore.MarkDirty
End Property

Public Property Get DragBehavior() As Long
    DragBehavior = mDragBehavior
End Property
Public Property Let DragBehavior(ByVal Value As Long)
    mDragBehavior = Value
End Property

Public Property Get DropButtonStyle() As Long
    DropButtonStyle = mDropButtonStyle
End Property
Public Property Let DropButtonStyle(ByVal Value As Long)
    mDropButtonStyle = Value
End Property

Public Property Get ShowDropButtonWhen() As Long
    ShowDropButtonWhen = mShowDropButtonWhen
End Property
Public Property Let ShowDropButtonWhen(ByVal Value As Long)
    mShowDropButtonWhen = Value
End Property

' The Tab key entered the box.
Public Sub EnteredByTab()
    If mEnterFieldBehavior <> 0 Then Exit Sub
    PlaceEditor
    mEditor.SelStart = 0
    mEditor.SelLength = Len(mCore.DisplayText)
    mCore.MarkDirty
End Sub

Public Property Get Style() As Long
    Style = mStyle
End Property
Public Property Let Style(ByVal Value As Long)
    mStyle = Value
    mCore.MarkDirty
End Property

Public Property Get MatchEntry() As Long
    MatchEntry = mMatchEntry
End Property
Public Property Let MatchEntry(ByVal Value As Long)
    mMatchEntry = Value
End Property

Public Property Get ListRows() As Long
    ListRows = mListRows
End Property
Public Property Let ListRows(ByVal Value As Long)
    mListRows = Value
End Property

Public Property Get ListWidth() As Single
    ListWidth = mListWidth
End Property
Public Property Let ListWidth(ByVal Value As Single)
    mListWidth = Value
End Property

Public Property Get ColumnWidths() As String
    ColumnWidths = mRows.ColumnWidths
End Property
Public Property Let ColumnWidths(ByVal Value As String)
    mRows.ColumnWidths = Value
    mCore.MarkDirty
End Property

Public Property Get EnterFieldBehavior() As Long
    EnterFieldBehavior = mEnterFieldBehavior
End Property
Public Property Let EnterFieldBehavior(ByVal Value As Long)
    mEnterFieldBehavior = Value
End Property

Public Property Get MaxLength() As Long
    MaxLength = mEditor.MaxLength
End Property
Public Property Let MaxLength(ByVal Value As Long)
    mEditor.MaxLength = Value
End Property

Public Property Get HideSelection() As Boolean
    HideSelection = mEditor.HideSelection
End Property
Public Property Let HideSelection(ByVal Value As Boolean)
    mEditor.HideSelection = Value
    mCore.MarkDirty
End Property

Public Property Get MatchFound() As Boolean
    MatchFound = (mListIndex >= 0)
End Property

Public Property Get TextLength() As Long
    TextLength = Len(mCore.DisplayText)
End Property

Public Property Get LineCount() As Long
    LineCount = 1
End Property

Public Property Get TopIndex() As Long
    TopIndex = mTopRow
    If mRows.Count = 0 Then TopIndex = -1
End Property
Public Property Let TopIndex(ByVal Value As Long)
    mTopRow = Value
    mCore.MarkDirty
End Property

Public Property Get SelStart() As Long
    PlaceEditor
    SelStart = mEditor.SelStart
End Property
Public Property Let SelStart(ByVal Value As Long)
    PlaceEditor
    mEditor.SelStart = Value
    mSelected = True
    mCore.MarkDirty
End Property

Public Property Get SelLength() As Long
    PlaceEditor
    SelLength = mEditor.SelLength
End Property
Public Property Let SelLength(ByVal Value As Long)
    PlaceEditor
    mEditor.SelLength = Value
    mSelected = True
    mCore.MarkDirty
End Property

Public Property Get SelText() As String
    PlaceEditor
    SelText = mEditor.SelText
End Property
Public Property Let SelText(ByVal Value As String)
    PlaceEditor
    mEditor.SelText = Value
    Text = mEditor.Text
End Property
