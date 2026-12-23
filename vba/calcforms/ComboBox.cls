Option Explicit
Implements IOxControl
Implements IOxCellBound

' Representative MSForms-shaped ComboBox. The editable text, list collection,
' selected row, and dropdown state live in VBA. The renderer draws the edit field,
' drop button, and a representative popup surface; exact native popup behavior
' remains oracle-gated.

Public Event DropButtonClick()
Public Event Change()
Public Event Click()
Public Event DblClick(ByVal Cancel As ReturnBoolean)
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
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
Private Const BUTTON_WIDTH As Single = 14.5

Private mCore As OxControlCore
Private mRows As OxListRows
Private mColumnCount As Long
Private mBoundColumn As Long
Private mTextColumn As Long
Private mListIndex As Long
Private mDropDownOpen As Boolean
Private mFocused As Boolean
Private mEditDirty As Boolean

Private Sub Class_Initialize()
    Set mCore = Nothing
    Set mRows = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlComboBox
    Set mRows = New OxListRows
    mColumnCount = 1
    mBoundColumn = 1
    mTextColumn = -1
    mListIndex = -1
    mDropDownOpen = False
    mFocused = False
    mEditDirty = False
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    OxThemePaintComboBox mCore, Surface, mListIndex, (mFocused And mCore.FocusShown), mDropDownOpen, mRows.Count, BUTTON_WIDTH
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
    Dim Row As Long
    Row = mRows.Find(Value, ShownColumn(), vbTextCompare)
    If Row >= 0 Then Value = mRows.Text(Row, ShownColumn())
    mListIndex = Row
    If mCore.DisplayText = Value Then Exit Property
    mCore.DisplayText = Value
    mCore.MarkDirty
    RaiseEvent Change
    If Row >= 0 Then RaiseEvent Click
End Property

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
    Text = NewValue & ""
End Property

Public Property Get ColumnCount() As Long
    ColumnCount = mColumnCount
End Property
Public Property Let ColumnCount(ByVal Value As Long)
    If Value < 1 Then Value = 1
    mColumnCount = Value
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
    List = mRows.Cell(CLng(Row), CLng(Column))
End Property
Public Property Let List(Optional ByVal Row As Variant, Optional ByVal Column As Variant, ByVal Value As Variant)
    RefuseBoundRows
    If IsMissing(Row) Then
        mRows.Assign Value
        mListIndex = -1
    Else
        If IsMissing(Column) Then Column = 0
        mRows.SetCell CLng(Row), CLng(Column), CStr(Value), mColumnCount
    End If
    RowsChanged
End Property

' Without a row this is the selected row. Null where there is no cell.
Public Property Get Column(Optional ByVal ColumnIndex As Variant, Optional ByVal Row As Variant) As Variant
    mCore.FollowCells
    If IsMissing(Row) Then Row = mListIndex
    Column = mRows.Cell(CLng(Row), CLng(ColumnIndex))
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
    Set mRows = New OxListRows
    mListIndex = -1
    mCore.DisplayText = ""
    mCore.MarkDirty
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
    RaiseEvent MouseDown(Button, Shift, X, Y)
    If X >= mCore.Width - BUTTON_WIDTH Then
        ToggleDropDown True
    Else
        CloseDropDown
    End If
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent DblClick(Cancel)
    IOxControl_OnDblClick = Cancel.Value
End Function

Private Sub IOxControl_OnClick()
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
            Case OX_KEY_ENTER
                If mDropDownOpen Then SetDropDownOpen False, True
            Case OX_KEY_ESCAPE
                If mDropDownOpen Then SetDropDownOpen False, True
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
    If KeyAscii = 0 Then Exit Sub
    ApplyUserText mCore.DisplayText & ChrW$(KeyAscii)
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
        If mDropDownOpen Then SetDropDownOpen False, True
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
    IOxControl_OnPaste = True
    If PerformBeforeDropOrPaste(Action, Shift) Then Exit Function
    ApplyUserText mCore.DisplayText & Text
End Function

Private Function IOxControl_OnCopy() As String
    IOxControl_OnCopy = mCore.DisplayText
End Function

Private Function IOxControl_OnCut() As String
    IOxControl_OnCut = mCore.DisplayText
    ApplyUserText ""
End Function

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
    RaiseEvent Change
End Sub

Private Sub MoveSelection(ByVal Delta As Long)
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
    RaiseEvent Change
    mCore.MarkDirty
    If Not FromUser And NewIndex >= 0 Then RaiseEvent Click
End Sub

Private Sub ToggleDropDown(ByVal RaiseDropEvent As Boolean)
    SetDropDownOpen Not mDropDownOpen, RaiseDropEvent
End Sub

Private Sub SetDropDownOpen(ByVal Value As Boolean, ByVal RaiseDropEvent As Boolean)
    If mDropDownOpen = Value Then Exit Sub
    mDropDownOpen = Value
    mCore.MarkDirty
    If RaiseDropEvent Then RaiseEvent DropButtonClick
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
    If IsEmpty(Value) Then
        mRows.Clear
        mListIndex = -1
    ElseIf Not mRows.AssignRange(Value) Then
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
