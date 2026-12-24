Option Explicit
' The project's UserForms collection. A form in it stays loaded without a variable of its own.
Private Forms As Collection

Private Sub Class_Initialize()
    Set Forms = New Collection
End Sub

Public Property Get Count() As Long
    Count = Forms.Count
End Property

Public Property Get Item(ByVal Index As Long) As Object
Attribute Item.VB_UserMemId = 0
    If Index < 0 Or Index >= Forms.Count Then Err.Raise 9
    Set Item = Forms.Item(Index + 1)
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = Forms.[_NewEnum]
End Property

' A new instance of the form with this name, loaded.
Public Function Add(ByVal Name As String) As Object
    Set Add = NewForm(LCase$(Name))
    Load Add
End Function

Public Sub CalcFormsHostKeep(ByVal Form As Object)
    If Position(Form) = 0 Then Forms.Add Form
End Sub

Public Sub CalcFormsHostDrop(ByVal Form As Object)
    If Position(Form) > 0 Then Forms.Remove Position(Form)
End Sub

Private Function Position(ByVal Form As Object) As Long
    For Position = 1 To Forms.Count
        If Forms.Item(Position) Is Form Then Exit Function
    Next Position
    Position = 0
End Function
