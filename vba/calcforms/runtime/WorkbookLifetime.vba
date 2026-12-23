Option Explicit
' Office language-facing form operations. Lifecycle state belongs to each form.
Public Const vbModeless As Long = 0
Public Const vbModal As Long = 1
' Set while an unloaded form clears its default instance.
Public CalcFormsHostForgetting As Boolean

' The forms that are shown or that Load loaded, in that order.
Private Forms As CalcFormsUserForms
Public Property Get UserForms() As CalcFormsUserForms
    If Forms Is Nothing Then Set Forms = New CalcFormsUserForms
    Set UserForms = Forms
End Property

Public Sub Load(ByVal Form As Object)
    Dim Lifecycle As ICalcFormsLifecycle
    Set Lifecycle = Form
    Lifecycle.LoadForm
    UserForms.CalcFormsHostKeep Form
End Sub

Public Sub Unload(ByVal Form As Object)
    Dim Lifecycle As ICalcFormsLifecycle
    Set Lifecycle = Form
    Lifecycle.UnloadForm 1
End Sub

' The host calls these where no macro waits at a form: at the end of a macro and in DoEvents, when
' input came for a modeless form, and after a macro that failed.
Public Sub CalcFormsHostSettle(ByVal TakeInput As Boolean)
    Dim Form As ICalcFormsLifecycle
    For Each Form In CalcFormsHostShown()
        Form.Settle TakeInput
    Next Form
End Sub

Public Sub CalcFormsHostEndUnactivated()
    Dim Form As ICalcFormsLifecycle
    For Each Form In CalcFormsHostShown()
        Form.EndUnactivated
    Next Form
End Sub

' A copy: a form that closes leaves UserForms.
Private Function CalcFormsHostShown() As Collection
    Dim Index As Long
    Set CalcFormsHostShown = New Collection
    For Index = 0 To UserForms.Count - 1
        CalcFormsHostShown.Add UserForms.Item(Index)
    Next Index
End Function
