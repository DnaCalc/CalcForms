Option Explicit
' Trusted drawing code only. Nothing from the edited component is compiled.
Private Board(0 To 3) As MSForms.UserForm
Private Form As MSForms.UserForm
Private Made As MSForms.IOxControl
Private Item As Object
Private Book As MSForms.MultiPage
Private Strip As MSForms.TabStrip
Private Pages As Collection
Private PreviewReady As Boolean

Public Sub Release(ByVal Id As Long)
    If Not Board(Id) Is Nothing Then Board(Id).Dissolve
    Set Board(Id) = Nothing
    Set Made = Nothing
    Set Item = Nothing
    Set Book = Nothing
    Set Strip = Nothing
    Set Form = Nothing
End Sub

Public Sub StartBoard(ByVal Id As Long, ByVal Title As String, ByVal W As Double, ByVal H As Double, ByVal Ground As Long)
    Release Id
    If Id = 0 Then PreviewReady = False
    Set Form = New MSForms.UserForm
    Set Board(Id) = Form
    Set Pages = New Collection
    Form.Name = "Design"
    Form.Caption = Title
    Form.Width = W + 12
    Form.Height = H + 29.25
    Form.BackColor = Ground
End Sub

Public Sub ChooseBoard(ByVal Id As Long)
    Set Form = Board(Id)
End Sub

Public Sub SelectItem(ByVal Id As String)
    Set Made = Form.ControlByName(Id)
    Set Item = Made
End Sub

Public Sub CreateItem(ByVal Kind As String, ByVal Id As String, ByVal Owner As String, ByVal OnPage As Boolean)
    Dim Frame As MSForms.Frame, Page As MSForms.Page
    Dim Prog As String
    Prog = "Forms." & Kind & ".1"
    If Len(Owner) = 0 Then
        Set Made = Form.Controls.Add(Prog, Id)
    ElseIf OnPage Then
        Set Page = Pages.Item(Owner)
        Set Made = Page.Controls.Add(Prog, Id)
    Else
        Set Frame = Form.ControlByName(Owner)
        Set Made = Frame.Controls.Add(Prog, Id)
    End If
    Set Item = Made
    If Kind = "MultiPage" Then
        Set Book = Made
        Book.Pages.Clear
    ElseIf Kind = "TabStrip" Then
        Set Strip = Made
        Strip.Tabs.Clear
    End If
End Sub

Public Sub AddTab(ByVal IsPage As Boolean, ByVal Id As String, ByVal Title As String)
    Dim Page As MSForms.Page
    If IsPage Then
        Set Page = Book.Pages.Add(Id, Title)
        Pages.Add Page, Id
    Else
        Strip.Tabs.Add Id, Title
    End If
End Sub

Public Sub Place(ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    Made.Core.Left = L
    Made.Core.Top = T
    Made.Core.Width = W
    Made.Core.Height = H
End Sub

Public Sub StyleItem(ByVal Back As Long, ByVal Fore As Long, ByVal Enabled As Boolean)
    Made.Core.BackColor = Back
    Made.Core.ForeColor = Fore
    Made.Core.Enabled = Enabled
End Sub

Public Sub TextStyle(ByVal Family As String, ByVal Size As Double, ByVal Effects As Long)
    Item.Font.Name = Family
    Item.Font.Size = Size
    Item.Font.Bold = (Effects And 1) <> 0
    Item.Font.Italic = (Effects And 2) <> 0
    Item.Font.Underline = (Effects And 4) <> 0
    Item.Font.Strikethrough = (Effects And 8) <> 0
End Sub

Public Sub SetField(ByVal Key As String, ByVal V As Variant)
    Select Case Key
        Case "Caption"
            Item.Caption = V
        Case "Value"
            Item.Value = V
        Case "Text"
            Item.Text = V
        Case "Picture"
            Item.Picture = V
        Case "MultiLine"
            Item.MultiLine = V
        Case "IntegralHeight"
            Item.IntegralHeight = V
        Case "WordWrap"
            Item.WordWrap = V
        Case "Min"
            Item.Min = V
        Case "Max"
            Item.Max = V
        Case "Orientation"
            Item.Orientation = V
        Case "BorderColor"
            Made.Core.BorderColor = V
        Case "BorderStyle"
            Made.Core.BorderStyle = V
        Case "SpecialEffect"
            Made.Core.SpecialEffect = V
        Case "PictureSizeMode"
            Item.PictureSizeMode = V
        Case "PictureAlignment"
            Item.PictureAlignment = V
        Case "GroupName"
            ' A check box and a toggle button keep it for Excel only.
            If TypeOf Item Is CalcForms.OptionButton Then Item.GroupName = V
    End Select
End Sub

Public Sub DrawBoard()
    If Form Is Board(0) Then
        If Not PreviewReady Then Form.MarkDesigned
        PreviewReady = True
    Else
        Form.MarkDesigned
    End If
    Form.Render 96, 96
End Sub

Public Sub PanelRow(ByVal Id As String, ByVal Title As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double, ByVal Back As Long, ByVal Fore As Long, ByVal Strong As Boolean, ByVal Size As Double)
    Dim Line As MSForms.Label
    Set Line = Form.Controls.Add("Forms.Label.1", Id)
    Line.Caption = Title
    Line.BackColor = Back
    Line.ForeColor = Fore
    Line.WordWrap = False
    Line.Font.Name = "Segoe UI"
    Line.Font.Size = Size
    Line.Font.Bold = Strong
    Line.Left = L
    Line.Top = T
    Line.Width = W
    Line.Height = H
End Sub

Public Function Describe() As String
    Dim Tracker As New MSForms.OxReducer
    Tracker.Init Form
    Describe = Tracker.AccessibilitySnapshot
    Tracker.Dissolve
End Function

Public Function CurrentBoard() As MSForms.UserForm
    Set CurrentBoard = Form
End Function

Public Sub BoardPicture(ByVal Value As String)
    Form.Picture = Value
End Sub

Public Sub PanelText(ByVal Id As String, ByVal Text As String)
    Dim Line As MSForms.Label
    Set Line = Form.ControlByName(Id)
    If Line.Caption <> Text Then Line.Caption = Text
End Sub
