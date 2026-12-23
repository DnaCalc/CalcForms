Option Explicit

' CalcForms stand-in for MSForms.ReturnSingle: a mutable number passed into the Scroll event. The
' handler reads and may overwrite .Value; the scrolled object then moves by what it holds.

Private mValue As Single

Public Property Get Value() As Single
Attribute Value.VB_UserMemId = 0
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Single)
    mValue = NewValue
End Property
