Option Explicit
Implements IOxControl

' A value on a line, as for a zoom: the thumb is dragged, the line pressed or the arrow keys used. With a
' Middle, that value stands in the middle of the line and both halves have a scale of their own, so 10, 100
' and 400 percent make a good zoom.

' The value changed, by the person or by code. While the thumb is dragged this comes with every step.
Public Event Change()
' The person let the thumb go, or used a key.
Public Event Accepted()
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event Enter()
Public Event [Exit](ByVal Cancel As ReturnBoolean)

Private Const KEY_ESCAPE As Integer = 27
Private Const KEY_PAGE_UP As Integer = 33
Private Const KEY_PAGE_DOWN As Integer = 34
Private Const KEY_END As Integer = 35
Private Const KEY_HOME As Integer = 36
Private Const KEY_LEFT As Integer = 37
Private Const KEY_UP As Integer = 38
Private Const KEY_RIGHT As Integer = 39
Private Const KEY_DOWN As Integer = 40

Private Const THUMB_WIDE As Single = 4.5
Private Const THUMB_HIGH As Single = 9
Private Const CATCH As Single = 2.25 ' the thumb stops at the middle mark from this near

Private mCore As OxControlCore
Private mMin As Double
Private mMax As Double
Private mMiddle As Double
Private mHasMiddle As Boolean
Private mValue As Double
Private mSmall As Double
Private mLarge As Double
Private mDragging As Boolean
Private mGrip As Single ' where on the thumb it is held
Private mBefore As Double
Private mFocused As Boolean

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    mCore.TracksPointer = True
    mMax = 100
    mSmall = 1
    mLarge = 10
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' --- The value ---
Public Property Get Value() As Double
    Value = mValue
End Property
' While the person drags the thumb it stays with them, and an answer to an earlier step is passed over.
Public Property Let Value(ByVal NewValue As Double)
    If NewValue < mMin Or NewValue > mMax Then Refuse "Value"
    If Not mDragging Then SetValue NewValue
End Property

Private Sub SetValue(ByVal NewValue As Double)
    If NewValue < mMin Then NewValue = mMin
    If NewValue > mMax Then NewValue = mMax
    If NewValue = mValue Then Exit Sub
    mValue = NewValue
    mCore.MarkDirty
    RaiseEvent Change
End Sub

Private Sub Refuse(ByVal Name As String)
    Err.Raise 380, "CalcFormsExtra", "Could not set the " & Name & " property. Invalid property value"
End Sub

Public Property Get Min() As Double
    Min = mMin
End Property

Public Property Get Max() As Double
    Max = mMax
End Property

' Both ends at once. A value outside becomes the nearer end.
Public Sub SetRange(ByVal Min As Double, ByVal Max As Double)
    If Max <= Min Then Refuse "Max"
    mMin = Min
    mMax = Max
    mCore.MarkDirty
    SetValue mValue
End Sub

' The value in the middle of the line, where a mark stands; Empty for none.
Public Property Get Middle() As Variant
    If mHasMiddle Then Middle = mMiddle
End Property
Public Property Let Middle(ByVal Value As Variant)
    mHasMiddle = Not IsEmpty(Value)
    If mHasMiddle Then mMiddle = Value
    mCore.MarkDirty
End Property

' What an arrow key adds. The thumb stops at whole multiples of it.
Public Property Get SmallChange() As Double
    SmallChange = mSmall
End Property
Public Property Let SmallChange(ByVal Value As Double)
    If Value <= 0 Then Refuse "SmallChange"
    mSmall = Value
End Property

' What PgUp and PgDn add.
Public Property Get LargeChange() As Double
    LargeChange = mLarge
End Property
Public Property Let LargeChange(ByVal Value As Double)
    If Value <= 0 Then Refuse "LargeChange"
    mLarge = Value
End Property

Public Property Get Dragging() As Boolean
    Dragging = mDragging
End Property

' --- The line ---
Private Function Halves() As Boolean
    Halves = mHasMiddle And mMiddle > mMin And mMiddle < mMax
End Function

Private Function Span() As Single
    Span = mCore.Width - THUMB_WIDE
    If Span < 1 Then Span = 1
End Function

' The middle of the thumb for a value.
Private Function PlaceOf(ByVal Value As Double) As Single
    Dim Part As Double
    If Not Halves() Then
        Part = (Value - mMin) / (mMax - mMin)
    ElseIf Value <= mMiddle Then
        Part = (Value - mMin) / (mMiddle - mMin) / 2
    Else
        Part = 0.5 + (Value - mMiddle) / (mMax - mMiddle) / 2
    End If
    PlaceOf = THUMB_WIDE / 2 + Part * Span()
End Function

Private Function ValueAt(ByVal X As Single) As Double
    Dim Part As Double
    If Halves() And Abs(X - PlaceOf(mMiddle)) <= CATCH Then
        ValueAt = mMiddle
        Exit Function
    End If
    Part = (X - THUMB_WIDE / 2) / Span()
    If Part <= 0 Then
        ValueAt = mMin
    ElseIf Part >= 1 Then
        ValueAt = mMax
    Else
        If Not Halves() Then
            ValueAt = mMin + Part * (mMax - mMin)
        ElseIf Part <= 0.5 Then
            ValueAt = mMin + Part * 2 * (mMiddle - mMin)
        Else
            ValueAt = mMiddle + (Part - 0.5) * 2 * (mMax - mMiddle)
        End If
        ValueAt = Int(ValueAt / mSmall + 0.5) * mSmall
    End If
End Function

' --- Painting ---
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, At As Single, High As Single, Ink As Long, Face As Long
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    High = IIf(H < THUMB_HIGH, H, THUMB_HIGH)
    Ink = OxThemeTextColor(oxControlLabel, mCore.Enabled)
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    Surface.FillRect X + THUMB_WIDE / 2, Y + H / 2 - 0.375, Span(), 0.75, Ink, 150
    If Halves() Then Surface.FillRect X + PlaceOf(mMiddle) - 0.375, Y + H / 2 - 3, 0.75, 6, Ink, 150
    At = X + PlaceOf(mValue) - THUMB_WIDE / 2
    If OxIsFlat() Then
        Face = Ink
        If mCore.Enabled And (mDragging Or mFocused Or mCore.PointerInside) Then Face = OxLook(oxLookAccent)
        Surface.FillRect At, Y + (H - High) / 2, THUMB_WIDE, High, Face, 255
    Else
        Surface.FillRect At, Y + (H - High) / 2, THUMB_WIDE, High, OxThemeFaceColor(oxControlCommandButton, False, True), 255
        Surface.DrawEdge At, Y + (H - High) / 2, THUMB_WIDE, High, "raised", OxThemeEdgeLight(), OxThemeEdgeShadow()
    End If
    If mFocused Then Surface.StrokeRect X + 0.375, Y + 0.375, W - 0.75, H - 0.75, OxThemeFocusAdornerColor(), 255, 0.75
    Surface.CloseNode
End Sub

' --- The pointer ---
' A press beside the thumb brings it there, and it can be dragged on.
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    mBefore = mValue
    mDragging = True
    mGrip = X - PlaceOf(mValue)
    mCore.MarkDirty
    If Abs(mGrip) <= THUMB_WIDE / 2 + 0.75 Then Exit Sub
    mGrip = 0
    SetValue ValueAt(X)
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ' A thumb that has not moved from its place keeps a value between two steps.
    If mDragging And Abs(X - mGrip - PlaceOf(mValue)) > 0.01 Then SetValue ValueAt(X - mGrip)
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Or Not mDragging Then Exit Sub
    IOxControl_OnMouseMove Button, Shift, X, Y
    mDragging = False
    mCore.MarkDirty
    If mValue <> mBefore Then RaiseEvent Accepted
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    IOxControl_OnMouseDown 1, 0, X, Y
End Function

' --- The keys ---
Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    IOxControl_OnKeyDown = Key.Value
    Select Case Key.Value
        Case KEY_LEFT, KEY_DOWN: StepTo mValue - mSmall
        Case KEY_RIGHT, KEY_UP: StepTo mValue + mSmall
        Case KEY_PAGE_DOWN: StepTo mValue - mLarge
        Case KEY_PAGE_UP: StepTo mValue + mLarge
        Case KEY_HOME: StepTo mMin
        Case KEY_END: StepTo mMax
        Case KEY_ESCAPE
            If mDragging Then
                mCore.TookKey = True
                mDragging = False
                mCore.MarkDirty
                SetValue mBefore
            End If
    End Select
End Function

Private Sub StepTo(ByVal NewValue As Double)
    Dim Before As Double
    If mDragging Then Exit Sub
    Before = mValue
    SetValue NewValue
    If mValue <> Before Then RaiseEvent Accepted
End Sub

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = CStr(mValue)
End Property

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "scrollbar"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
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
