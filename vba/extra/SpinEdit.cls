Option Explicit

' A number to type or to step with a spin button, as for an indent or a page scale. It joins a
' TextBox and a SpinButton that are already on a form, so the text box keeps all that it can do:
'
'   Private WithEvents Indent As SpinEdit
'   Set Indent = New SpinEdit
'   Indent.Join Me.TextBox1, Me.SpinButton1
'   Indent.SetRange 0, 22, 0.5
'   Indent.Unit = " cm"
'
' What was typed counts when the person presses Enter or leaves the box. A text that is no number
' goes back to the last one, and a number outside the range becomes the nearest one in it.

Public Event Change()
Public Event Accepted() ' Enter
Public Event Cancelled() ' Esc

Private Const KEY_ENTER As Integer = 13
Private Const KEY_ESCAPE As Integer = 27
Private Const KEY_UP As Integer = 38
Private Const KEY_DOWN As Integer = 40
Private Const SPIN_WIDTH As Single = 11.25

Private WithEvents mBox As TextBox
Private WithEvents mSpin As SpinButton
Private mValue As Double
Private mMin As Double
Private mMax As Double
Private mStep As Double
Private mDecimals As Long
Private mUnit As String
Private mMixed As Boolean

Private Sub Class_Initialize()
    mMax = 100
    mStep = 1
    mDecimals = 2
End Sub

' The spin button moves to the right end of the box, and takes that width from it.
Public Sub Join(ByVal Box As TextBox, ByVal Spin As SpinButton)
    Set mBox = Box
    Set mSpin = Spin
    Box.Width = Box.Width - SPIN_WIDTH
    Spin.Left = Box.Left + Box.Width
    Spin.Top = Box.Top
    Spin.Width = SPIN_WIDTH
    Spin.Height = Box.Height
    Spin.Orientation = fmOrientationVertical
    ' The spin button only tells a direction: its own number is always in the middle.
    Spin.Min = -1
    Spin.Max = 1
    Spin.Value = 0
    Spin.Core.Focusable = False
    ShowValue
End Sub

Public Sub SetRange(ByVal Min As Double, ByVal Max As Double, Optional ByVal Step As Double = 1)
    If Max < Min Or Step <= 0 Then Err.Raise 380, "CalcForms", "Invalid property value"
    mMin = Min
    mMax = Max
    mStep = Step
    mValue = InRange(mValue)
    ShowValue
End Sub

Public Property Get Value() As Double
    Value = mValue
End Property
Public Property Let Value(ByVal NewValue As Double)
    mMixed = False
    mValue = InRange(NewValue)
    ShowValue
End Property

' The selected cells differ: the box is empty until a number is given.
Public Property Get Mixed() As Boolean
    Mixed = mMixed
End Property
Public Property Let Mixed(ByVal NewValue As Boolean)
    mMixed = NewValue
    ShowValue
End Property

Public Property Get Decimals() As Long
    Decimals = mDecimals
End Property
Public Property Let Decimals(ByVal NewValue As Long)
    If NewValue < 0 Or NewValue > 9 Then Err.Raise 380, "CalcForms", "Invalid property value"
    mDecimals = NewValue
    ShowValue
End Property

' Shown behind the number, and not needed when typing.
Public Property Get Unit() As String
    Unit = mUnit
End Property
Public Property Let Unit(ByVal NewValue As String)
    mUnit = NewValue
    ShowValue
End Property

Public Property Get Enabled() As Boolean
    Enabled = mBox.Enabled
End Property
Public Property Let Enabled(ByVal NewValue As Boolean)
    mBox.Enabled = NewValue
    mSpin.Enabled = NewValue
End Property

' --- What the person does ---
Private Sub mSpin_SpinUp()
    StepBy 1
End Sub

Private Sub mSpin_SpinDown()
    StepBy -1
End Sub

Private Sub mBox_KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
    If Shift <> 0 Then Exit Sub
    Select Case KeyCode.Value
        Case KEY_UP
            KeyCode.Value = 0
            StepBy 1
        Case KEY_DOWN
            KeyCode.Value = 0
            StepBy -1
        Case KEY_ENTER
            ReadText
            RaiseEvent Accepted
        Case KEY_ESCAPE
            ShowValue
            RaiseEvent Cancelled
    End Select
End Sub

Private Sub mBox_AfterUpdate()
    ReadText
End Sub

Private Sub StepBy(ByVal Direction As Long)
    If mSpin.Value <> 0 Then mSpin.Value = 0
    ReadText
    Take mValue + Direction * mStep
End Sub

Private Sub ReadText()
    If mBox.Text = ValueText() Then Exit Sub
    Dim Typed As String
    Typed = Trim$(mBox.Text)
    Dim Mark As String
    Mark = Trim$(mUnit)
    If Mark <> "" And Len(Typed) > Len(Mark) Then
        If LCase$(Right$(Typed, Len(Mark))) = LCase$(Mark) Then
            Typed = Trim$(Left$(Typed, Len(Typed) - Len(Mark)))
        End If
    End If
    If IsNumeric(Typed) Then
        Take CDbl(Typed)
    Else
        ShowValue
    End If
End Sub

Private Sub Take(ByVal NewValue As Double)
    NewValue = InRange(NewValue)
    Dim Changed As Boolean
    Changed = mMixed Or NewValue <> mValue
    mMixed = False
    mValue = NewValue
    ShowValue
    If Changed Then RaiseEvent Change
End Sub

Private Function InRange(ByVal Number As Double) As Double
    Number = Round(Number, mDecimals)
    If Number < mMin Then Number = mMin
    If Number > mMax Then Number = mMax
    InRange = Number
End Function

Private Function ValueText() As String
    If Not mMixed Then ValueText = CStr(mValue) & mUnit
End Function

Private Sub ShowValue()
    If mBox Is Nothing Then Exit Sub
    If mBox.Text <> ValueText() Then mBox.Text = ValueText()
End Sub
