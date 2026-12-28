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

' Before a form is built: class strings of other libraries that Controls.Add is to know.
Public Sub CalcFormsHostKnowControls()
    ' CalcFormsHostOtherControls
End Sub

' Without a file, an empty picture: it takes the picture of a control away.
Public Function LoadPicture(Optional ByVal FileName As String, Optional ByVal WidthDesired As Variant, _
        Optional ByVal HeightDesired As Variant, Optional ByVal Flags As Variant) As Object
    Dim File As Integer, Bytes() As Byte, Kept As String, Reader As MSForms.OxPicture
    Set Reader = New MSForms.OxPicture
    If Len(FileName) > 0 Then
        ' Error 53 for a file that is not there.
        If (GetAttr(FileName) And vbDirectory) <> 0 Then Err.Raise 53
        File = FreeFile
        Open FileName For Binary Access Read As #File
        If LOF(File) > 0 Then
            ReDim Bytes(0 To LOF(File) - 1)
            Get #File, , Bytes
            Kept = CreateObject("CalcForms.Surface").KeepPicture(Bytes)
        End If
        Close #File
        If Len(Kept) = 0 Then Err.Raise 481, , "Invalid picture"
        Set Reader = Reader.Read(Kept)
    End If
    Set LoadPicture = Reader
End Function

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
