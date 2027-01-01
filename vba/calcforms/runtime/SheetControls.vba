Public Sub CalcFormsHostBuildControls()
    If Not CalcFormsHostForm Is Nothing Then
        CalcFormsHostForm.FollowCells
        Exit Sub
    End If
    Set CalcFormsHostForm = New MSForms.UserForm
    CalcFormsHostForm.Name = %NAME%
%BUILD%
    ' A list opens downwards as far as the sheet goes.
    CalcFormsHostForm.Width = 1000000
    CalcFormsHostForm.Height = 1000000
    Set CalcFormsHostKeys = New MSForms.OxReducer
    CalcFormsHostKeys.Init CalcFormsHostForm
    CalcFormsHostForm.PrepareShown
    CalcFormsHostForm.MarkInitialized
    CalcFormsHostFirstStates = CalcFormsHostStatesNow()
End Sub
' The cells of the controls as they are now. Moved has a line for each control: its name, its cell and its list's cells,
' separated by tabs. The host tells them before the controls read or write a cell, and again after an End statement.
Public Sub CalcFormsHostMoveCells(ByVal Moved As String)
    Dim Line As Variant, Part() As String, Control As MSForms.IOxControl
    If Moved = CalcFormsHostMoved Then Exit Sub
    If CalcFormsHostForm Is Nothing Then CalcFormsHostBuildControls
    CalcFormsHostMoved = Moved
    For Each Line In Split(Moved, vbLf)
        Part = Split(Line, vbTab)
        Set Control = CalcFormsHostForm.Controls.Item(Part(0))
        Control.Core.MoveSources Part(2), Part(1)
    Next Line
End Sub
' One input to the controls: its kind and arguments, separated by tabs, as for a UserForm, with places
' in points from the sheet's corner. Without an input the controls draw themselves (all of them again
' for "repaint"), and the answer has the token of the scene they made,
' the name of the control with the focus, the scene node of the open list or 0, the shown mouse
' pointer, the wait in ms before a held arrow repeats or 0, and the copied text, which comes last. The
' host asks for the controls themselves by CalcFormsHostPlaces.
Public Function CalcFormsHostTurn(ByVal Turn As String) As String
    Dim Part() As String, List As Long
    CalcFormsHostBuildControls
    If Turn = "repaint" Then
        CalcFormsHostForm.Repaint
    ElseIf Len(Turn) > 0 Then
        Part = Split(Turn, vbTab)
        Select Case Part(0)
            Case "mouse"
                CalcFormsHostKeys.Dispatch Part(1), CLng(Part(2)), CLng(Part(3)), CInt(Part(4)), CInt(Part(5))
            Case "key"
                If CInt(Part(2)) <> vbKeyTab Then
                    CalcFormsHostKeys.DispatchKey Part(1), CInt(Part(2)), CInt(Part(3))
                ElseIf Len(CalcFormsHostKeys.FocusName) > 0 And Part(1) = "keydown" Then
                    ' Tab goes from control to control on a form only. On a sheet its KeyDown event is all.
                    CalcFormsHostForm.ControlByName(CalcFormsHostKeys.FocusName).OnKeyDown vbKeyTab, CInt(Part(3))
                End If
            Case "char"
                CalcFormsHostKeys.DispatchChar Mid$(Turn, 6)
            Case "clipboard"
                CalcFormsHostKeys.SetClipboardText Mid$(Turn, 11)
            Case "leave"
                If Not CalcFormsHostForm.OpenList Is Nothing Then CalcFormsHostForm.OpenList.CloseDropDown
                CalcFormsHostKeys.CloseFocus True
            Case Else
                Err.Raise 5, "CalcForms", "Unknown input to a sheet's controls"
        End Select
        CalcFormsHostForm.FollowCells
        Exit Function
    End If
    CalcFormsHostForm.Render 96, 96
    If Not CalcFormsHostForm.OpenList Is Nothing Then List = CalcFormsHostForm.OpenList.ListNodeId
    CalcFormsHostTurn = CalcFormsHostForm.LastSceneToken & vbTab & CalcFormsHostKeys.FocusName & vbTab & List & vbTab & CalcFormsHostKeys.ShownPointer & ";" & CalcFormsHostKeys.ShownPointerPicture & vbTab & CalcFormsHostKeys.RepeatDelay & vbTab & CalcFormsHostKeys.TakeCopied
End Function
' A line for each control: its name, scene node, left, top, width, height, and whether it is shown.
Public Function CalcFormsHostPlaces() As String
    Dim I As Long, Lines() As String, Control As MSForms.IOxControl
    If CalcFormsHostForm.Controls.Count = 0 Then Exit Function
    ReDim Lines(0 To CalcFormsHostForm.Controls.Count - 1)
    For I = 0 To UBound(Lines)
        Set Control = CalcFormsHostForm.Controls.Item(I)
        With Control.Core
            Lines(I) = Join(Array(.Name, .NodeId, Str$(.Left), Str$(.Top), Str$(.Width), Str$(.Height), IIf(.Visible, 1, 0)), vbTab)
        End With
    Next I
    CalcFormsHostPlaces = Join(Lines, vbLf)
End Function
' How the controls were when they were made, a form feed, and how they are now, or nothing before they
' are made. Each is a line for each control: its name, and its properties as Name=Value.
Public Function CalcFormsHostStates() As String
    If CalcFormsHostForm Is Nothing Then Exit Function
    CalcFormsHostForm.FollowCells
    CalcFormsHostStates = CalcFormsHostFirstStates & vbFormFeed & CalcFormsHostStatesNow()
End Function
Private Function CalcFormsHostStatesNow() As String
    Dim I As Long, Lines() As String, Control As Object, Own As MSForms.IOxControl, Line As String, Member As Variant
    If CalcFormsHostForm.Controls.Count = 0 Then Exit Function
    ReDim Lines(0 To CalcFormsHostForm.Controls.Count - 1)
    For I = 0 To UBound(Lines)
        Set Control = CalcFormsHostForm.Controls.Item(I)
        Set Own = Control
        With Own.Core
            Line = .Name & vbTab & "Place=" & Join(Array(Trim$(Str$(.Left)), Trim$(Str$(.Top)), Trim$(Str$(.Width)), Trim$(Str$(.Height))), " ")
            Line = Line & vbTab & "Visible=" & IIf(.Visible, "1", "0") & CalcFormsHostFont(Control)
        End With
        ' The value comes last: it must lie between Min and Max.
        For Each Member In Array("Caption", "Enabled", "Locked", "BackColor", "ForeColor", "Min", "Max", "SmallChange", "LargeChange", "Value")
            Line = Line & CalcFormsHostMember(Control, CStr(Member))
        Next Member
        Lines(I) = Line
    Next I
    CalcFormsHostStatesNow = Join(Lines, vbLf)
End Function
' The size, the effects (1 bold, 2 italic, 4 underline, 8 strikethrough), the weight and the name of its font.
Private Function CalcFormsHostFont(ByVal Control As Object) As String
    Dim Font As MSForms.Font
    On Error GoTo Without
    Set Font = Control.Font
    CalcFormsHostFont = vbTab & "Font=" & Trim$(Str$(Font.Size)) & Str$(-(Font.Bold + 2 * Font.Italic + 4 * Font.Underline + 8 * Font.Strikethrough)) & Str$(Font.Weight) & " " & CalcFormsHostEscaped(Font.Name)
Without:
End Function
' A property as the file has it: 0 or 1 for a Boolean, 2 for a check that is neither. Nothing for one that
' the control doesn't have or keep.
Private Function CalcFormsHostMember(ByVal Control As Object, ByVal Member As String) As String
    Dim Value As Variant, Text As String
    If Member = "Value" And TypeOf Control Is MSForms.CommandButton Then Exit Function
    On Error GoTo Without
    If Member = "Value" And TypeOf Control Is MSForms.ListBox Then
        If Control.MultiSelect <> 0 Then Exit Function
    End If
    Value = VBA.CallByName(Control, Member, VBA.vbGet)
    If IsNull(Value) Then
        If Not (TypeOf Control Is MSForms.ListBox Or TypeOf Control Is MSForms.ComboBox) Then Text = "2"
    ElseIf VarType(Value) = vbBoolean Then
        Text = IIf(Value, "1", "0")
    Else
        Text = CStr(Value)
    End If
    CalcFormsHostMember = vbTab & Member & "=" & CalcFormsHostEscaped(Text)
Without:
End Function
Private Function CalcFormsHostEscaped(ByVal Text As String) As String
    Text = Replace(Replace(Replace(Text, "\", "\\"), vbTab, "\t"), vbFormFeed, "\f")
    CalcFormsHostEscaped = Replace(Replace(Text, vbCr, "\r"), vbLf, "\n")
End Function
' Puts a new control of the class ProgId on the sheet, at a place in points from its corner. The sheet's
' module gets a variable and events for it only when the project is read again.
Public Sub CalcFormsHostAddControl(ByVal ProgId As String, ByVal Name As String, ByVal Place As String)
    Dim Own As MSForms.IOxControl, Part() As String, States As String
    CalcFormsHostBuildControls
    Set Own = CalcFormsHostForm.Controls.Add(ProgId, Name)
    Part = Split(Place, " ")
    With Own.Core
        .Left = Val(Part(0))
        .Top = Val(Part(1))
        .Width = Val(Part(2))
        .Height = Val(Part(3))
        .CellAtOnce = True
    End With
    ' How it was at first: its line comes last, as the control does.
    States = CalcFormsHostStatesNow()
    States = Mid$(States, InStrRev(States, vbLf) + 1)
    If Len(CalcFormsHostFirstStates) > 0 Then States = CalcFormsHostFirstStates & vbLf & States
    CalcFormsHostFirstStates = States
    ' A new control on a sheet shows its name, where it has a caption.
    On Error Resume Next
    VBA.CallByName Own, "Caption", VBA.vbLet, Name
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
' A list of whole columns goes as far down as its sheet has cells: it can't have a million rows.
Private Function CalcFormsHostListed(ByVal Cells As Object) As Object
    Dim Last As Long
    Set CalcFormsHostListed = Cells
    On Error Resume Next
    If Cells.Rows.Count < Cells.Worksheet.Rows.Count Then Exit Function
    With Cells.Worksheet.UsedRange
        Last = .Row + .Rows.Count - 1
    End With
    Set CalcFormsHostListed = Cells.Resize(Last)
    Err.Clear
End Function
Private Sub CalcFormsHostForm_ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant, ByRef Done As Boolean)
    On Error Resume Next
    If Heads Then
        Value = CalcFormsHostCells(Address).Rows(1).Offset(-1, 0).Value
    Else
        Value = CalcFormsHostListed(CalcFormsHostCells(Address)).Value
    End If
    Done = (Err.Number = 0)
End Sub
Private Sub CalcFormsHostForm_WriteCells(ByVal Address As String, ByVal Value As Variant, ByRef Done As Boolean)
    On Error Resume Next
    CalcFormsHostCells(Address).Value = Value
    Done = (Err.Number = 0)
End Sub
Private Sub CalcFormsHostForm_SheetMember(ByVal Control As String, ByVal Member As String, ByVal Kind As Long, ByRef Value As Variant, ByRef Done As Boolean)
    Dim Own As Object
    On Error Resume Next
    Set Own = Me.OLEObjects(Control)
    If Err.Number <> 0 Then Value = Array(Err.Number, Err.Description): Exit Sub
    Select Case Kind
        Case VBA.vbGet
            If Member = "TopLeftCell" Or Member = "BottomRightCell" Then
                Set Value = VBA.CallByName(Own, Member, VBA.vbGet)
            Else
                Value = VBA.CallByName(Own, Member, VBA.vbGet)
            End If
        Case VBA.vbLet
            VBA.CallByName Own, Member, VBA.vbLet, Value
        Case Else
            VBA.CallByName Own, Member, VBA.vbMethod
    End Select
    Done = (Err.Number = 0)
    If Not Done Then Value = Array(Err.Number, Err.Description)
End Sub
