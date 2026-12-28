Option Explicit
Implements IOxControlMaker

' Lets code put a RefEdit on a form: Controls.Add("RefEdit.Ctrl").

Private Function IOxControlMaker_MakeControl(ByVal ProgId As String) As IOxControl
    If LCase$(ProgId) = "refedit.ctrl" Then Set IOxControlMaker_MakeControl = New RefEdit
End Function
