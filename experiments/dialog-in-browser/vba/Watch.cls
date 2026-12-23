Option Explicit
' Raises one line per change of one control, for the host to read after each input.
Private WithEvents T As MSForms.TextBox
Private WithEvents C As MSForms.CheckBox
Private WithEvents O As MSForms.OptionButtonControl
Private WithEvents B As MSForms.CommandButton

Public Sub OnText(ByVal X As MSForms.TextBox)
    Set T = X
End Sub
Public Sub OnCheck(ByVal X As MSForms.CheckBox)
    Set C = X
End Sub
Public Sub OnOption(ByVal X As MSForms.OptionButtonControl)
    Set O = X
End Sub
Public Sub OnButton(ByVal X As MSForms.CommandButton)
    Set B = X
End Sub

Private Sub T_Change()
    Note T.Name, T.Text
End Sub
Private Sub C_Change()
    Note C.Name, IIf(C.Value, "1", "0")
End Sub
Private Sub O_Change()
    If O.Value Then Note O.Name, "1"
End Sub
Private Sub B_Click()
    Note B.Name, "press"
End Sub
