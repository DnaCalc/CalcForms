Option Explicit
' One dialog, built by the host from its description. Sizes are in points.
Private mForm As MSForms.UserForm
Private mReducer As MSForms.OxReducer
Private mWatches As Collection
Public Changes As String

Public Sub Note(ByVal Name As String, ByVal Value As String)
    Changes = Changes & Name & vbTab & Value & vbLf
End Sub

Public Sub Begin(ByVal Title As String, ByVal Width As Double, ByVal Height As Double)
    Set mForm = New MSForms.UserForm
    Set mWatches = New Collection
    Changes = ""
    mForm.Name = "Dialog"
    mForm.Caption = Title
    mForm.Width = Width
    mForm.Height = Height
End Sub

Private Function Place(ByVal Parent As String, ByVal Kind As String, ByVal Name As String, _
        ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double) As MSForms.IOxControl
    Dim Made As MSForms.IOxControl, Holder As MSForms.Frame
    If Len(Parent) = 0 Then
        Set Made = mForm.Controls.Add("Forms." & Kind & ".1", Name)
    Else
        Set Holder = mForm.ControlByName(Parent)
        Set Made = Holder.Controls.Add("Forms." & Kind & ".1", Name)
    End If
    Made.Core.Left = L
    Made.Core.Top = T
    Made.Core.Width = W
    Made.Core.Height = H
    Set Place = Made
End Function

Public Sub AddGroup(ByVal Name As String, ByVal Caption As String, _
        ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    Dim X As MSForms.Frame
    Set X = Place("", "Frame", Name, L, T, W, H)
    X.Caption = Caption
End Sub

Public Sub AddOption(ByVal Parent As String, ByVal Name As String, ByVal Caption As String, _
        ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    Dim X As MSForms.OptionButtonControl, Watcher As New Watch
    Set X = Place(Parent, "OptionButton", Name, L, T, W, H)
    X.Caption = Caption
    X.GroupName = Parent
    Watcher.OnOption X
    mWatches.Add Watcher
End Sub

Public Sub AddCheck(ByVal Name As String, ByVal Caption As String, _
        ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    Dim X As MSForms.CheckBox, Watcher As New Watch
    Set X = Place("", "CheckBox", Name, L, T, W, H)
    X.Caption = Caption
    Watcher.OnCheck X
    mWatches.Add Watcher
End Sub

Public Sub AddLabel(ByVal Name As String, ByVal Caption As String, _
        ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    Dim X As MSForms.Label
    Set X = Place("", "Label", Name, L, T, W, H)
    X.Caption = Caption
End Sub

Public Sub AddText(ByVal Name As String, _
        ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    Dim X As MSForms.TextBox, Watcher As New Watch
    Set X = Place("", "TextBox", Name, L, T, W, H)
    Watcher.OnText X
    mWatches.Add Watcher
End Sub

Public Sub AddButton(ByVal Name As String, ByVal Caption As String, _
        ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double, ByVal Kind As String)
    Dim X As MSForms.CommandButton, Watcher As New Watch
    Set X = Place("", "CommandButton", Name, L, T, W, H)
    X.Caption = Caption
    X.Default = (Kind = "default")
    X.Cancel = (Kind = "cancel")
    Watcher.OnButton X
    mWatches.Add Watcher
End Sub

Public Sub SetText(ByVal Name As String, ByVal Text As String)
    Dim X As MSForms.TextBox
    Set X = mForm.ControlByName(Name)
    X.Text = Text
End Sub

Public Sub SetOption(ByVal Name As String)
    Dim X As MSForms.OptionButtonControl
    Set X = mForm.ControlByName(Name)
    X.Value = True
End Sub

Public Sub SetCheck(ByVal Name As String, ByVal Value As Boolean)
    Dim X As MSForms.CheckBox
    Set X = mForm.ControlByName(Name)
    X.Value = Value
End Sub

Public Sub SetEnabled(ByVal Name As String, ByVal Value As Boolean)
    Dim X As MSForms.IOxControl
    Set X = mForm.ControlByName(Name)
    X.Core.Enabled = Value
End Sub

Public Sub Show()
    Set mReducer = New MSForms.OxReducer
    mReducer.Init mForm
    Changes = ""
    mReducer.Dispatch "show", 0, 0, 0, 0
    mForm.Render 96, 96
End Sub

Public Sub Mouse(ByVal Kind As String, ByVal X As Long, ByVal Y As Long, ByVal Button As Integer, ByVal Shift As Integer)
    mReducer.Dispatch Kind, X, Y, Button, Shift
End Sub

Public Sub Key(ByVal Kind As String, ByVal Code As Integer, ByVal Shift As Integer)
    mReducer.DispatchKey Kind, Code, Shift
End Sub

Public Sub Char(ByVal Text As String)
    mReducer.DispatchChar Text
End Sub

Public Sub Clipboard(ByVal Text As String)
    mReducer.SetClipboardText Text
End Sub

Public Function ClipboardText() As String
    ClipboardText = mReducer.ClipboardText
End Function

Public Function Focus() As String
    Focus = mReducer.FocusName
End Function

Public Function TakeChanges() As String
    TakeChanges = Changes
    Changes = ""
End Function

Public Sub Render()
    mForm.Render 96, 96
End Sub

Public Function Accessibility() As String
    Accessibility = mReducer.AccessibilitySnapshot
End Function
