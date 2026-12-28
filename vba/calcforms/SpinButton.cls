Option Explicit
Implements IOxControl
Implements IOxRepeat
Implements IOxCellBound

' It owns value, range, pressed half and event order. The host owns the clock of a held press
' (IOxRepeat); form fixtures call PerformRepeatTick instead.

Public Event Change()
Public Event SpinUp()
Public Event SpinDown()
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event [Exit](ByVal Cancel As ReturnBoolean)
Public Event Enter()

Private Const OX_BUTTON_LEFT As Integer = 1
Private Const OX_KEY_UP As Integer = 38
Private Const OX_KEY_DOWN As Integer = 40

Private mCore As OxControlCore
Private mValue As Long
Private mMin As Long
Private mMax As Long
Private mSmallChange As Long
Private mPressedDirection As Long
Private mOrientation As fmOrientation
Private mFocused As Boolean
Private mEditDirty As Boolean

' Kept for code that reads them back; they change nothing yet.
Private mDelay As Long

Private Sub Class_Initialize()
    Set mCore = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlSpinButton
    mValue = 0
    mMin = 0
    mMax = 100
    mSmallChange = 1
    mPressedDirection = 0
    mOrientation = fmOrientationAuto
    mFocused = False
    mEditDirty = False
    mDelay = 50
End Sub

' --- IOxControl ---
Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Surface.OpenNode mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, mCore.Visible

    OxThemePaintControlFrame mCore, Surface

    Dim Middle As Single
    If IsVertical() Then
        Middle = mCore.PaintTop + (mCore.Height / 2)
        Surface.Line mCore.PaintLeft, Middle, mCore.PaintLeft + mCore.Width, Middle, _
            OxThemeEdgeShadow(), 255, 1
    Else
        Middle = mCore.PaintLeft + (mCore.Width / 2)
        Surface.Line Middle, mCore.PaintTop, Middle, mCore.PaintTop + mCore.Height, _
            OxThemeEdgeShadow(), 255, 1
    End If

    PaintArrow Surface, 1
    PaintArrow Surface, -1

    If (mFocused And mCore.FocusShown) And mCore.Enabled Then
        Surface.StrokeRect mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, _
            OxThemeFocusAdornerColor(), 255, 1
    End If

    Surface.CloseNode
End Sub

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = False
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = Nothing
End Property

' --- User-facing properties ---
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

Public Property Get Value() As Long
    mCore.FollowCells
    Value = mValue
End Property
Attribute Value.VB_UserMemId = 0
Public Property Let Value(ByVal NewValue As Long)
    If NewValue < mMin Or NewValue > mMax Then Err.Raise 380, "SpinButton", "Invalid property value"
    SetValue NewValue, False, 0
End Property

Public Property Get Min() As Long
    Min = mMin
End Property
Public Property Let Min(ByVal NewValue As Long)
    mMin = NewValue
    If mMax < mMin Then mMax = mMin
    SetValue mValue, False, 0
End Property

Public Property Get Max() As Long
    Max = mMax
End Property
Public Property Let Max(ByVal NewValue As Long)
    mMax = NewValue
    If mMin > mMax Then mMin = mMax
    SetValue mValue, False, 0
End Property

Public Property Get SmallChange() As Long
    SmallChange = mSmallChange
End Property
Public Property Let SmallChange(ByVal NewValue As Long)
    If NewValue < 1 Then NewValue = 1
    mSmallChange = NewValue
End Property

Public Property Get PressedDirection() As Long
    PressedDirection = mPressedDirection
End Property

Public Function Diagnostics() As String
    Diagnostics = _
        "value=" & CStr(mValue) & _
        ";min=" & CStr(mMin) & _
        ";max=" & CStr(mMax) & _
        ";small_change=" & CStr(mSmallChange) & _
        ";pressed_direction=" & CStr(mPressedDirection) & _
        ";dirty=" & CStr(mEditDirty) & _
        ";enabled=" & CStr(mCore.Enabled) & _
        ";visible=" & CStr(mCore.Visible) & _
        ";capabilities=" & mCore.CapabilityDescriptor
End Function

Public Property Get Orientation() As fmOrientation
    Orientation = mOrientation
End Property
Public Property Let Orientation(ByVal NewValue As fmOrientation)
    If NewValue < fmOrientationAuto Or NewValue > fmOrientationHorizontal Then
        Err.Raise 380, "CalcForms", "Could not set the Orientation property. Invalid property value"
    End If
    mOrientation = NewValue
    mCore.MarkDirty
End Property

' fmOrientationAuto takes the direction from the shape.
Private Function IsVertical() As Boolean
    If mOrientation = fmOrientationAuto Then
        IsVertical = (mCore.Height > mCore.Width)
    Else
        IsVertical = (mOrientation = fmOrientationVertical)
    End If
End Function

Public Function PerformRepeatTick(ByVal Fires As Long) As String
    Dim I As Long
    For I = 1 To Fires
        If mPressedDirection <> 0 And mCore.Enabled And mCore.Visible Then
            StepBy mPressedDirection, True
        End If
    Next I
    PerformRepeatTick = Diagnostics
End Function

' --- IOxControl reducer input surface ---
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
    If Button <> OX_BUTTON_LEFT Then Exit Sub

    mPressedDirection = DirectionAt(X, Y)
    mCore.MarkDirty
    StepBy mPressedDirection, True
End Sub

' Up, or right, counts up.
Private Function DirectionAt(ByVal X As Single, ByVal Y As Single) As Long
    If (IsVertical() And Y < mCore.Height / 2) Or (Not IsVertical() And X >= mCore.Width / 2) Then
        DirectionAt = 1
    Else
        DirectionAt = -1
    End If
End Function

Private Property Get IOxRepeat_RepeatDelay() As Long
    If mPressedDirection <> 0 Then IOxRepeat_RepeatDelay = mDelay
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If X < 0 Or Y < 0 Or X >= mCore.Width Or Y >= mCore.Height Then Exit Sub
    If DirectionAt(X, Y) = mPressedDirection Then StepBy mPressedDirection, True
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
    If mPressedDirection <> 0 Then
        mPressedDirection = 0
        mCore.MarkDirty
    End If
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    ' The second of two quick presses is one more press.
    IOxControl_OnMouseDown OX_BUTTON_LEFT, 0, X, Y
End Function

Private Sub IOxControl_OnClick()
End Sub

Private Property Get IOxControl_SupportsClick() As Boolean
    IOxControl_SupportsClick = False
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
    IOxControl_HasPressedVisual = mCore.HasPressedVisual
End Property

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Post As Integer
    Post = PerformKeyDown(KeyCode, Shift)
    If Post <> 0 Then
        Select Case Post
            Case OX_KEY_UP
                StepBy 1, True
            Case OX_KEY_DOWN
                StepBy -1, True
        End Select
    End If
    IOxControl_OnKeyDown = Post
End Function

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    IOxControl_OnKeyUp = PerformKeyUp(KeyCode, Shift)
End Function

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
End Sub

Private Sub IOxControl_OnEnter()
    If Not mFocused Then
        mFocused = True
        mCore.MarkDirty
    End If
    RaiseEvent Enter
End Sub

Private Function IOxControl_OnExit() As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent [Exit](Cancel)
    IOxControl_OnExit = Cancel.Value
    If Not IOxControl_OnExit Then
        If mFocused Then
            mFocused = False
            mCore.MarkDirty
        End If
    End If
End Function

Private Function IOxControl_OnBeforeUpdate() As Boolean
    IOxControl_OnBeforeUpdate = False
End Function

Private Sub IOxControl_OnAfterUpdate()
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
    IOxControl_AccessibilityRole = "spinbutton"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = CStr(mValue)
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
    IOxControl_AccessibilitySelected = False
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
    IOxControl_AccessibilityPatterns = "range,value"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = 0
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = 0
End Property

Private Sub StepBy(ByVal Direction As Long, ByVal FromUser As Boolean)
    If Direction > 0 Then
        SetValue mValue + mSmallChange, FromUser, 1
    ElseIf Direction < 0 Then
        SetValue mValue - mSmallChange, FromUser, -1
    End If
End Sub

Private Function PerformKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim MutableKey As ReturnInteger
    Set MutableKey = New ReturnInteger
    MutableKey.Value = KeyCode
    RaiseEvent KeyDown(MutableKey, Shift)
    PerformKeyDown = MutableKey.Value
End Function

Private Function PerformKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim MutableKey As ReturnInteger
    Set MutableKey = New ReturnInteger
    MutableKey.Value = KeyCode
    RaiseEvent KeyUp(MutableKey, Shift)
    PerformKeyUp = MutableKey.Value
End Function

Private Sub SetValue(ByVal NewValue As Long, ByVal FromUser As Boolean, ByVal Direction As Long)
    If NewValue < mMin Then NewValue = mMin
    If NewValue > mMax Then NewValue = mMax
    If mValue = NewValue Then Exit Sub

    mValue = NewValue
    If FromUser Then
        If Direction > 0 Then
            RaiseEvent SpinUp
        ElseIf Direction < 0 Then
            RaiseEvent SpinDown
        End If
        mEditDirty = True
    End If
    mCore.KeepCell
    RaiseEvent Change
    mCore.MarkDirty
End Sub

Private Sub PaintArrow(ByVal Surface As OxSceneBuilder, ByVal Direction As Long)
    Dim CenterX As Single, CenterY As Single
    If IsVertical() Then
        CenterX = mCore.PaintLeft + (mCore.Width / 2)
        CenterY = mCore.PaintTop + (mCore.Height * (2 - Direction) / 4)
        Surface.Polygon OxThemeResolveText(mCore), 255, _
            CenterX, CenterY - 4 * Direction, _
            CenterX - 4, CenterY + 3 * Direction, _
            CenterX + 4, CenterY + 3 * Direction
    Else
        CenterX = mCore.PaintLeft + (mCore.Width * (2 + Direction) / 4)
        CenterY = mCore.PaintTop + (mCore.Height / 2)
        Surface.Polygon OxThemeResolveText(mCore), 255, _
            CenterX + 4 * Direction, CenterY, _
            CenterX - 3 * Direction, CenterY - 4, _
            CenterX - 3 * Direction, CenterY + 4
    End If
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
    If Not IsNumeric(Value) Then Exit Function
    If CLng(Value) = mValue Or CLng(Value) < mMin Or CLng(Value) > mMax Then Exit Function
    mValue = CLng(Value)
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
Public Property Get Delay() As Long
    Delay = mDelay
End Property
Public Property Let Delay(ByVal Value As Long)
    mDelay = Value
End Property
