Public Sub CalcFormsHostBuildControls()
    If Not CalcFormsHostForm Is Nothing Then
        CalcFormsHostForm.FollowCells
        Exit Sub
    End If
    Set CalcFormsHostForm = New MSForms.UserForm
    CalcFormsHostForm.Name = %NAME%
%BUILD%
    CalcFormsHostForm.MarkInitialized
End Sub
Public Function CalcFormsHostControl(ByVal Name As String) As Object
    CalcFormsHostBuildControls
    On Error Resume Next
    Set CalcFormsHostControl = CalcFormsHostForm.Controls.Item(Name)
End Function
' An address without a sheet is on this one.
Private Function CalcFormsHostCells(ByVal Address As String) As Object
    If InStr(Address, "!") > 0 Then
        Set CalcFormsHostCells = Application.Range(Address)
    Else
        Set CalcFormsHostCells = Me.Range(Address)
    End If
End Function
Private Sub CalcFormsHostForm_ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant, ByRef Done As Boolean)
    On Error Resume Next
    If Heads Then
        Value = CalcFormsHostCells(Address).Rows(1).Offset(-1, 0).Value
    Else
        Value = CalcFormsHostCells(Address).Value
    End If
    Done = (Err.Number = 0)
End Sub
Private Sub CalcFormsHostForm_WriteCells(ByVal Address As String, ByVal Value As Variant, ByRef Done As Boolean)
    On Error Resume Next
    CalcFormsHostCells(Address).Value = Value
    Done = (Err.Number = 0)
End Sub
