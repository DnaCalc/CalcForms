Option Explicit
Implements IOxControl
Implements IOxCellBound

' MSForms-shaped Forms.OptionButton.1 control. Value is a Boolean radio selection owned by VBA object
' state; selecting True clears peer OptionButtons in the same Controls collection with
' the same GroupName. Exact FM20 event ordering for peer deselection is still oracle-gated.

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

Private mCore As OxControlCore
Private mValue As Variant
Private mGroupName As String
Private mEditDirty As Boolean
Private mFocused As Boolean

' Kept for code that reads them back; they change nothing yet.
Private mAlignment As Long

Private Sub Class_Initialize()
    Set mCore = Nothing
    EnsureCore
    mAlignment = 1
End Sub

Private Sub EnsureCore()
    If Not mCore Is Nothing Then Exit Sub
    Set mCore = New OxControlCore
    mCore.Init oxControlOptionButton
    mValue = False
    mGroupName = ""
    mEditDirty = False
    mFocused = False
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    EnsureCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    EnsureCore
    Set Core = mCore
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    EnsureCore
    OxThemePaintOptionButton mCore, Surface, IsOn(), (mFocused And mCore.FocusShown)
End Sub

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = False
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = Nothing
End Property

Public Property Get Value() As Variant
    mCore.FollowCells
    Value = mValue
End Property
Attribute Value.VB_UserMemId = 0
Public Property Let Value(ByVal NewValue As Variant)
    Dim Coerced As Variant
    Coerced = CoerceValue(NewValue)
    If IsNull(Coerced) Then
        If Not IsNull(mValue) Then
            mValue = Null
            mCore.MarkDirty
            mCore.KeepCell
            RaiseEvent Change
        End If
    Else
        SetValue CBool(Coerced), False, True
    End If
End Property

' Native FM20 Value is a Variant holding Boolean or Null (measured in Excel 16.0.20527, see
' docs/evidence/.../oxforms-jbjp.128): Null and Empty give Null; Boolean passes through; Integer and
' Long give False for 0, True for 1, otherwise Null; Byte, Single, Double, Currency, Decimal and Date
' give False for zero and True otherwise; strings are True/False by name or by numeric text rounded
' to 0 or 1, otherwise Null.
Private Function CoerceValue(ByVal V As Variant) As Variant
    Dim Text As String
    Dim Number As Double
    Select Case VarType(V)
        Case vbBoolean
            CoerceValue = V
        Case vbInteger, vbLong
            If V = 0 Then
                CoerceValue = False
            ElseIf V = 1 Then
                CoerceValue = True
            Else
                CoerceValue = Null
            End If
        Case vbByte, vbSingle, vbDouble, vbCurrency, vbDecimal, vbDate
            CoerceValue = (V <> 0)
        Case vbString
            Text = LCase$(Trim$(V))
            If Text = "true" Then
                CoerceValue = True
            ElseIf Text = "false" Then
                CoerceValue = False
            ElseIf IsNumeric(Text) Then
                Number = CDbl(Text)
                If Abs(Number) > 1000000# Then
                    CoerceValue = Null
                ElseIf CLng(Number) = 0 Then
                    CoerceValue = False
                ElseIf CLng(Number) = 1 Then
                    CoerceValue = True
                Else
                    CoerceValue = Null
                End If
            Else
                CoerceValue = Null
            End If
        Case Else
            CoerceValue = Null
    End Select
End Function

Private Function IsOn() As Boolean
    If IsNull(mValue) Then
        IsOn = False
    Else
        IsOn = CBool(mValue)
    End If
End Function

Public Property Get SpecialEffect() As fmButtonEffect
    SpecialEffect = mCore.SpecialEffect
End Property
Public Property Let SpecialEffect(ByVal Value As fmButtonEffect)
    If Value <> fmButtonEffectFlat And Value <> fmButtonEffectSunken Then Err.Raise 380, "CalcForms", "Could not set the SpecialEffect property. Invalid property value"
    mCore.SpecialEffect = Value
End Property

Public Property Get GroupName() As String
    GroupName = mGroupName
End Property
Public Property Let GroupName(ByVal NewValue As String)
    If mGroupName <> NewValue Then
        mGroupName = NewValue
        If IsOn() Then ClearGroupPeers False
        mCore.MarkDirty
    End If
End Property

Public Property Get Caption() As String
    Caption = mCore.DisplayText
End Property
Public Property Let Caption(ByVal NewCaption As String)
    mCore.DisplayText = NewCaption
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
Public Property Let Left(ByVal NewValue As Single)
    mCore.Left = mCore.Twips(NewValue)
End Property

Public Property Get Top() As Single
    Top = mCore.Top
End Property
Public Property Let Top(ByVal NewValue As Single)
    mCore.Top = mCore.Twips(NewValue)
End Property

Public Property Get Width() As Single
    Width = mCore.Width
End Property
Public Property Let Width(ByVal NewValue As Single)
    If NewValue < 0 Then Err.Raise 380, "CalcForms", "Could not set the Width property. Invalid property value"
    mCore.Width = mCore.Twips(NewValue)
End Property

Public Property Get Height() As Single
    Height = mCore.Height
End Property
Public Property Let Height(ByVal NewValue As Single)
    If NewValue < 0 Then Err.Raise 380, "CalcForms", "Could not set the Height property. Invalid property value"
    mCore.Height = mCore.Twips(NewValue)
End Property

Public Property Get Visible() As Boolean
    Visible = mCore.Visible
End Property
Public Property Let Visible(ByVal NewValue As Boolean)
    mCore.Visible = NewValue
End Property

Public Property Get Enabled() As Boolean
    Enabled = mCore.Enabled
End Property
Public Property Let Enabled(ByVal NewValue As Boolean)
    mCore.Enabled = NewValue
End Property

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PerformMouseDown Button, Shift, X, Y
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PerformMouseUp Button, Shift, X, Y
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseMove(Button, Shift, X, Y)
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent DblClick(Cancel)
    IOxControl_OnDblClick = Cancel.Value
End Function

Private Sub IOxControl_OnClick()
    SelectForUser
End Sub

Private Property Get IOxControl_SupportsClick() As Boolean
    IOxControl_SupportsClick = mCore.SupportsClick
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
    IOxControl_HasPressedVisual = mCore.HasPressedVisual
End Property

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    IOxControl_OnKeyDown = PerformKeyDown(KeyCode, Shift)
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

Public Property Get Accelerator() As String
    EnsureCore
    Accelerator = mCore.Accelerator
End Property
Public Property Let Accelerator(ByVal Value As String)
    EnsureCore
    mCore.Accelerator = Value
End Property

Private Property Get IOxControl_AcceleratorKey() As String
    IOxControl_AcceleratorKey = UCase$(mCore.Accelerator)
End Property

Private Function IOxControl_TryKeyboardActivate(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal HasDefaultButton As Boolean) As Boolean
    If Not mCore.Toggleable Then Exit Function
    If Shift <> 0 Then Exit Function
    If KeyCode = 32 Then
        SelectForUser
        IOxControl_TryKeyboardActivate = True
    End If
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
    IOxControl_AccessibilityRole = "radio"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    If IsNull(mValue) Then
        IOxControl_AccessibilityValue = ""
    Else
        IOxControl_AccessibilityValue = CStr(mValue)
    End If
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
    IOxControl_AccessibilitySelected = IsOn()
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
    IOxControl_AccessibilitySelectionStart = 0
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
    IOxControl_AccessibilitySelectionLength = 0
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
    IOxControl_AccessibilitySelectionText = ""
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "selection,value"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = 0
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = 0
End Property

Public Sub PerformSelect()
    SelectForUser
End Sub

Public Sub SetValueFromGroup(ByVal NewValue As Boolean, ByVal RaiseChange As Boolean)
    SetValue NewValue, False, RaiseChange
End Sub

Private Sub SelectForUser()
    If mCore.Locked Then Exit Sub
    If Not IsOn() Then
        SetValue True, True, True
    Else
        RaiseEvent Click
    End If
End Sub

Private Sub SetValue(ByVal NewValue As Boolean, ByVal UserEdit As Boolean, ByVal RaiseChange As Boolean)
    Dim Changed As Boolean
    If NewValue And Not IsOn() Then ClearGroupPeers RaiseChange
    If IsNull(mValue) Then
        Changed = True
    Else
        Changed = (mValue <> NewValue)
    End If
    If Changed Then
        mValue = NewValue
        If UserEdit Then mEditDirty = True
        mCore.MarkDirty
        If RaiseChange Then
            mCore.KeepCell
            RaiseEvent Change
            If NewValue And Not UserEdit Then RaiseEvent Click
        End If
    End If
    If UserEdit Then RaiseEvent Click
End Sub

Private Sub ClearGroupPeers(ByVal RaiseChange As Boolean)
    Dim Peers As Controls
    Set Peers = mCore.PeerControls
    If Peers Is Nothing Then Exit Sub
    Dim I As Long
    Dim Control As IOxControl
    For I = 1 To Peers.Members.Count
        Set Control = Peers.Members.Item(I)
        If Control.Core.Kind = oxControlOptionButton Then
            If Control.Core.NodeId <> mCore.NodeId Then
                Dim Peer As OptionButton
                Set Peer = Control
                If StrComp(Peer.GroupName, mGroupName, vbTextCompare) = 0 Then
                    Peer.SetValueFromGroup False, RaiseChange
                End If
            End If
        End If
    Next I
End Sub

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

Public Sub PerformEnter()
    RaiseEvent Enter
End Sub

Public Function PerformBeforeUpdate() As Boolean
    Dim cancel As ReturnBoolean
    Set cancel = New ReturnBoolean
    RaiseEvent BeforeUpdate(cancel)
    PerformBeforeUpdate = cancel.Value
End Function

Public Sub PerformAfterUpdate()
    RaiseEvent AfterUpdate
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

Public Property Get ControlSource() As String
    ControlSource = mCore.ControlSource
End Property
Public Property Let ControlSource(ByVal Value As String)
    mCore.ControlSource = Value
End Property

Private Sub IOxCellBound_TakeRows(ByVal Value As Variant)
End Sub

Private Property Get IOxCellBound_CellValue() As Variant
    IOxCellBound_CellValue = mValue
End Property

Private Function IOxCellBound_TakeCell(ByVal Value As Variant) As Boolean
    Dim Taken As Variant
    If Len(Value & "") = 0 Then Taken = False Else Taken = CoerceValue(Value)
    If IsNull(Taken) And IsNull(mValue) Then Exit Function
    If Not IsNull(Taken) And Not IsNull(mValue) Then
        If CBool(Taken) = CBool(mValue) Then Exit Function
    End If
    mValue = Taken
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
Public Property Get WordWrap() As Boolean
    WordWrap = mCore.WordWrap
End Property
Public Property Let WordWrap(ByVal Value As Boolean)
    mCore.WordWrap = Value
End Property

' --- Kept, without an effect yet ---
Public Property Get Alignment() As Long
    Alignment = mAlignment
End Property
Public Property Let Alignment(ByVal Value As Long)
    mAlignment = Value
End Property

Public Property Get Picture() As Variant
    Set Picture = SomePicture(mCore.Picture)
End Property
Public Property Let Picture(ByVal Value As Variant)
    mCore.SetPicture Value
End Property
Public Property Set Picture(ByVal Value As Variant)
    mCore.SetPicture Value
End Property

Public Property Get PicturePosition() As Long
    PicturePosition = mCore.PicturePosition
End Property
Public Property Let PicturePosition(ByVal Value As Long)
    mCore.PicturePosition = Value
End Property
