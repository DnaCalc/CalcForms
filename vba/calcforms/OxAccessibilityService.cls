Option Explicit

' Host-neutral accessibility semantic snapshot. This is not a Windows UIA/MSAA provider; it is the
' value-shaped runtime data model that a provider can later adapt. Rows are deterministic so
' headless traces can prove focus, value, and selection transitions through OxRuntime.

Public Function Snapshot(ByVal Form As UserForm, ByVal FocusName As String) As String
    Dim Text As String
    Text = FormRow(Form, FocusName)

    AppendControlRows Text, Form.Controls, FocusName, True, True

    Snapshot = Text
End Function

Private Sub AppendControlRows( _
        ByRef Text As String, _
        ByVal List As Controls, _
        ByVal FocusName As String, _
        ByVal ParentVisible As Boolean, _
        ByVal ParentEnabled As Boolean)
    Dim I As Long
    Dim Control As IOxControl
    For I = 1 To List.Members.Count
        Set Control = List.Members.Item(I)
        Dim EffectiveVisible As Boolean
        Dim EffectiveEnabled As Boolean
        EffectiveVisible = ParentVisible And Control.Core.Visible
        EffectiveEnabled = ParentEnabled And Control.Core.Enabled
        Text = Text & vbLf & ControlRow(Control, FocusName, EffectiveVisible, EffectiveEnabled)
        If Control.HasChildren Then _
            AppendControlRows Text, Control.Children, FocusName, EffectiveVisible, EffectiveEnabled
    Next I
End Sub

Private Function FormRow(ByVal Form As UserForm, ByVal FocusName As String) As String
    FormRow = _
        "role=form" & _
        ";name=" & Encode(Form.Name) & _
        ";value=" & Encode(Form.Caption) & _
        ";enabled=True" & _
        ";visible=True" & _
        ";focused=" & BoolText(Len(FocusName) = 0) & _
        ";selected=False" & _
        ";sel_start=0" & _
        ";sel_length=0" & _
        ";sel_text=" & _
        ";patterns=container" & _
        ";row_count=0" & _
        ";column_count=0" & _
        ";control_count=" & CStr(Form.Controls.Count)
End Function

Private Function ControlRow( _
        ByVal Control As IOxControl, _
        ByVal FocusName As String, _
        ByVal EffectiveVisible As Boolean, _
        ByVal EffectiveEnabled As Boolean) As String
    ControlRow = _
        "role=" & Encode(Control.AccessibilityRole) & _
        ";name=" & Encode(Control.AccessibilityName) & _
        ";value=" & Encode(Control.AccessibilityValue) & _
        ";enabled=" & BoolText(EffectiveEnabled) & _
        ";visible=" & BoolText(EffectiveVisible) & _
        ";focused=" & BoolText(Control.Core.Name = FocusName And EffectiveVisible And EffectiveEnabled) & _
        ";selected=" & BoolText(Control.AccessibilitySelected) & _
        ";sel_start=" & CStr(Control.AccessibilitySelectionStart) & _
        ";sel_length=" & CStr(Control.AccessibilitySelectionLength) & _
        ";sel_text=" & Encode(Control.AccessibilitySelectionText) & _
        ";patterns=" & Encode(Control.AccessibilityPatterns) & _
        ";row_count=" & CStr(Control.AccessibilityRowCount) & _
        ";column_count=" & CStr(Control.AccessibilityColumnCount) & _
        ";focusable=" & BoolText(Control.Core.Focusable) & _
        ";tabstop=" & BoolText(Control.Core.TabStop) & _
        ";caption=" & Encode(CaptionText(Control)) & _
        PlaceText(Control.Core) & _
        ";tab_index=" & CStr(Control.Core.TabIndex) & _
        ";tip=" & Encode(Control.Core.ControlTipText)
End Function

' Where the control stands on the form, in points: a host puts what stands for it there.
Private Function PlaceText(ByVal Core As OxControlCore) As String
    PlaceText = _
        ";left=" & CStr(CLng(Core.PaintLeft)) & _
        ";top=" & CStr(CLng(Core.PaintTop)) & _
        ";width=" & CStr(CLng(Core.Width)) & _
        ";height=" & CStr(CLng(Core.Height))
End Function

' The words a person sees on the control. A text or list control shows its value instead.
Private Function CaptionText(ByVal Control As IOxControl) As String
    Select Case Control.Core.Kind
        Case oxControlLabel, oxControlCommandButton, oxControlCheckBox, oxControlOptionButton, _
             oxControlToggleButton, oxControlFrame, oxControlPage
            CaptionText = Control.Core.DisplayText
    End Select
End Function

Private Function BoolText(ByVal Value As Boolean) As String
    If Value Then
        BoolText = "True"
    Else
        BoolText = "False"
    End If
End Function

Private Function Encode(ByVal Value As String) As String
    Encode = Replace(Value, "\", "\\")
    Encode = Replace(Encode, ";", "\;")
    Encode = Replace(Encode, "=", "\=")
    Encode = Replace(Encode, vbLf, "\n")
    Encode = Replace(Encode, vbCr, "\r")
End Function
