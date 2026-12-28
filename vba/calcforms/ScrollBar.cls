Option Explicit
Implements IOxControl
Implements IOxRepeat
Implements IOxCellBound

' It owns range, value, event order, hit zones and the drag of its thumb. The host owns the clock
' of a held press (IOxRepeat).

Public Event Change()
Public Event Scroll()
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event [Exit](ByVal Cancel As ReturnBoolean)
Public Event Enter()

Private Const OX_BUTTON_LEFT As Integer = 1
Private Const OX_KEY_LEFT As Integer = 37
Private Const OX_KEY_UP As Integer = 38
Private Const OX_KEY_RIGHT As Integer = 39
Private Const OX_KEY_DOWN As Integer = 40
Private Const OX_KEY_HOME As Integer = 36
Private Const OX_KEY_END As Integer = 35

Private mCore As OxControlCore
Private mValue As Long
Private mMin As Long
Private mMax As Long
Private mSmallChange As Long
Private mLargeChange As Long
Private mOrientation As fmOrientation
Private mPressedPart As String
Private mDraggingThumb As Boolean
Private mFocused As Boolean
Private mEditDirty As Boolean

' Kept for code that reads them back; they change nothing yet.
Private mDelay As Long
Private mProportionalThumb As Boolean

Private Sub Class_Initialize()
    Set mCore = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlScrollBar
    mValue = 0
    mMin = 0
    mMax = 100
    mSmallChange = 1
    mLargeChange = 10
    mOrientation = fmOrientationAuto
    mPressedPart = ""
    mDraggingThumb = False
    mFocused = False
    mEditDirty = False
    mDelay = 50
    mProportionalThumb = True
End Sub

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

    Dim Btn As Single, TrackLength As Single, ThumbLength As Single
    Btn = ButtonExtent()
    TrackLength = Along() - (Btn * 2)
    If TrackLength < 1 Then TrackLength = 1

    PaintPart Surface, "", Btn, TrackLength, 2, OxThemeTrackColor()
    PaintPart Surface, "left", 0, Btn, 0, oxColorAuto
    PaintPart Surface, "right", Along() - Btn, Btn, 0, oxColorAuto
    PaintArrow Surface, -1, Btn / 2
    PaintArrow Surface, 1, Along() - (Btn / 2)

    ThumbLength = ThumbExtent(TrackLength)
    PaintPart Surface, "thumb", Btn + ThumbOffset(TrackLength, ThumbLength), ThumbLength, 2, _
        OxThemeFaceColor(oxControlScrollBar, (mPressedPart = "thumb"), mCore.Enabled)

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
    If NewValue < mMin Or NewValue > mMax Then Err.Raise 380, "ScrollBar", "Invalid property value"
    SetValue NewValue, False
End Property

Public Property Get Min() As Long
    Min = mMin
End Property
Public Property Let Min(ByVal NewValue As Long)
    mMin = NewValue
    If mMax < mMin Then mMax = mMin
    SetValue mValue, False
    mCore.MarkDirty
End Property

Public Property Get Max() As Long
    Max = mMax
End Property
Public Property Let Max(ByVal NewValue As Long)
    mMax = NewValue
    If mMin > mMax Then mMin = mMax
    SetValue mValue, False
    mCore.MarkDirty
End Property

Public Property Get SmallChange() As Long
    SmallChange = mSmallChange
End Property
Public Property Let SmallChange(ByVal NewValue As Long)
    If NewValue < 1 Then NewValue = 1
    mSmallChange = NewValue
End Property

Public Property Get LargeChange() As Long
    LargeChange = mLargeChange
End Property
Public Property Let LargeChange(ByVal NewValue As Long)
    If NewValue < 1 Then NewValue = 1
    mLargeChange = NewValue
End Property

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

Public Property Get PressedPart() As String
    PressedPart = mPressedPart
End Property

Public Function Diagnostics() As String
    Diagnostics = _
        "value=" & CStr(mValue) & _
        ";min=" & CStr(mMin) & _
        ";max=" & CStr(mMax) & _
        ";small_change=" & CStr(mSmallChange) & _
        ";large_change=" & CStr(mLargeChange) & _
        ";pressed_part=" & mPressedPart & _
        ";dragging=" & CStr(mDraggingThumb) & _
        ";dirty=" & CStr(mEditDirty) & _
        ";enabled=" & CStr(mCore.Enabled) & _
        ";visible=" & CStr(mCore.Visible) & _
        ";capabilities=" & mCore.CapabilityDescriptor
End Function

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
    If Button <> OX_BUTTON_LEFT Then Exit Sub

    mPressedPart = PartAt(X, Y)
    mDraggingThumb = (mPressedPart = "thumb")
    mCore.MarkDirty
    StepPart
End Sub

Private Sub StepPart()
    Select Case mPressedPart
        Case "left"
            StepBy -mSmallChange
        Case "right"
            StepBy mSmallChange
        Case "page_left"
            StepBy -mLargeChange
        Case "page_right"
            StepBy mLargeChange
    End Select
End Sub

Private Property Get IOxRepeat_RepeatDelay() As Long
    If Len(mPressedPart) > 0 And Not mDraggingThumb Then IOxRepeat_RepeatDelay = mDelay
End Property

' A held track stops where the thumb reaches the pointer.
Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If X < 0 Or Y < 0 Or X >= mCore.Width Or Y >= mCore.Height Then Exit Sub
    If PartAt(X, Y) = mPressedPart Then StepPart
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
    If Len(mPressedPart) > 0 Or mDraggingThumb Then
        mPressedPart = ""
        mDraggingThumb = False
        mCore.MarkDirty
    End If
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mDraggingThumb Then Exit Sub
    SetValue ValueAt(X, Y), True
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
            Case OX_KEY_LEFT, OX_KEY_UP
                StepBy -mSmallChange
            Case OX_KEY_RIGHT, OX_KEY_DOWN
                StepBy mSmallChange
            Case OX_KEY_HOME
                SetValue mMin, True
            Case OX_KEY_END
                SetValue mMax, True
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
    IOxControl_AccessibilityRole = "scrollbar"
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

Private Sub StepBy(ByVal Delta As Long)
    SetValue mValue + Delta, True
End Sub

Private Sub SetValue(ByVal NewValue As Long, ByVal FromUser As Boolean)
    If NewValue < mMin Then NewValue = mMin
    If NewValue > mMax Then NewValue = mMax
    If mValue = NewValue Then Exit Sub

    mValue = NewValue
    If FromUser Then
        RaiseEvent Scroll
        mEditDirty = True
    End If
    mCore.KeepCell
    RaiseEvent Change
    mCore.MarkDirty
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

Private Function ButtonExtent() As Single
    ButtonExtent = Across()
    If ButtonExtent < 8 Then ButtonExtent = 8
    If ButtonExtent > Along() / 2 Then ButtonExtent = Along() / 2
End Function

Private Function ThumbExtent(ByVal TrackWidth As Single) As Single
    ThumbExtent = Across()
    If ThumbExtent < 8 Then ThumbExtent = 8
    If ThumbExtent > TrackWidth Then ThumbExtent = TrackWidth
End Function

Private Function ThumbOffset(ByVal TrackWidth As Single, ByVal ThumbWidth As Single) As Single
    Dim Span As Single
    Span = TrackWidth - ThumbWidth
    If Span <= 0 Or mMax = mMin Then
        ThumbOffset = 0
    Else
        ThumbOffset = Span * CSng(mValue - mMin) / CSng(mMax - mMin)
    End If
End Function

Private Function PartAt(ByVal X As Single, ByVal Y As Single) As String
    If IsVertical() Then X = Y
    Dim Btn As Single
    Btn = ButtonExtent()
    If X < Btn Then
        PartAt = "left"
        Exit Function
    End If
    If X >= Along() - Btn Then
        PartAt = "right"
        Exit Function
    End If

    Dim TrackWidth As Single, ThumbWidth As Single, ThumbLeftLocal As Single
    TrackWidth = Along() - (Btn * 2)
    If TrackWidth < 1 Then TrackWidth = 1
    ThumbWidth = ThumbExtent(TrackWidth)
    ThumbLeftLocal = Btn + ThumbOffset(TrackWidth, ThumbWidth)
    If X >= ThumbLeftLocal And X <= ThumbLeftLocal + ThumbWidth Then
        PartAt = "thumb"
    ElseIf X < ThumbLeftLocal Then
        PartAt = "page_left"
    Else
        PartAt = "page_right"
    End If
End Function

Private Function ValueAt(ByVal X As Single, ByVal Y As Single) As Long
    If IsVertical() Then X = Y
    Dim Btn As Single, TrackWidth As Single, ThumbWidth As Single, Span As Single
    Btn = ButtonExtent()
    TrackWidth = Along() - (Btn * 2)
    If TrackWidth < 1 Then TrackWidth = 1
    ThumbWidth = ThumbExtent(TrackWidth)
    Span = TrackWidth - ThumbWidth
    If Span <= 0 Or mMax = mMin Then
        ValueAt = mMin
        Exit Function
    End If

    Dim Pos As Single
    Pos = X - Btn - (ThumbWidth / 2)
    If Pos < 0 Then Pos = 0
    If Pos > Span Then Pos = Span
    ValueAt = CLng(mMin + ((mMax - mMin) * (Pos / Span)))
End Function

' The bar's length in its direction, and its thickness.
Private Function Along() As Single
    If IsVertical() Then Along = mCore.Height Else Along = mCore.Width
End Function

Private Function Across() As Single
    If IsVertical() Then Across = mCore.Width Else Across = mCore.Height
End Function

' One part of the bar: Offset and Length lie along it, Inset is kept free on both sides.
Private Sub PaintPart(ByVal Surface As OxSceneBuilder, ByVal Part As String, ByVal Offset As Single, _
        ByVal Length As Single, ByVal Inset As Single, ByVal Fill As Long)
    Dim X As Single, Y As Single, W As Single, H As Single
    If IsVertical() Then
        X = mCore.PaintLeft + Inset
        Y = mCore.PaintTop + Offset
        W = mCore.Width - (Inset * 2)
        H = Length
    Else
        X = mCore.PaintLeft + Offset
        Y = mCore.PaintTop + Inset
        W = Length
        H = mCore.Height - (Inset * 2)
    End If
    If Fill <> oxColorAuto Then Surface.FillRect X, Y, W, H, Fill, 255
    If Len(Part) > 0 Then
        OxThemePaintBarPart Surface, X, Y, W, H, Part = "thumb", mPressedPart = Part
    End If
End Sub

Private Sub PaintArrow(ByVal Surface As OxSceneBuilder, ByVal Direction As Long, ByVal Offset As Single)
    Dim CenterX As Single, CenterY As Single
    If IsVertical() Then
        CenterX = mCore.PaintLeft + (mCore.Width / 2)
        CenterY = mCore.PaintTop + Offset
        Surface.Polygon OxThemeResolveText(mCore), 255, _
            CenterX, CenterY + 4 * Direction, _
            CenterX - 4, CenterY - 3 * Direction, _
            CenterX + 4, CenterY - 3 * Direction
    Else
        CenterX = mCore.PaintLeft + Offset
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

Public Property Get ProportionalThumb() As Boolean
    ProportionalThumb = mProportionalThumb
End Property
Public Property Let ProportionalThumb(ByVal Value As Boolean)
    mProportionalThumb = Value
End Property
