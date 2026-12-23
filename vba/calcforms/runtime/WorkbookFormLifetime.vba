Private CalcFormsHostLoaded As Boolean
Private CalcFormsHostVisible As Boolean
Private CalcFormsHostClosing As Boolean
Private CalcFormsHostActive As Boolean

Private Sub ICalcFormsLifecycle_LoadForm()
    CalcFormsHostLoad
End Sub

Private Function ICalcFormsLifecycle_IsLoaded() As Boolean
    ICalcFormsLifecycle_IsLoaded = CalcFormsHostLoaded
End Function

Private Function ICalcFormsLifecycle_UnloadForm(ByVal CloseMode As Integer) As Boolean
    ICalcFormsLifecycle_UnloadForm = CalcFormsHostUnload(CloseMode)
End Function

Private Sub Class_Initialize()
    Set CalcFormsHostForm = Nothing
    Set CalcFormsHostReducer = Nothing
    If Not CalcFormsHostForgetting Then CalcFormsHostLoad
End Sub

Public Property Get Controls() As Controls
    CalcFormsHostLoad
    Set Controls = CalcFormsHostForm.Controls
End Property

' The form's own properties. The library's form holds the client area; Excel's Width and Height
' include 16 pixels of borders across, and 39 pixels of caption and borders down.
Public Property Get Name() As String
    Name = CalcFormsHostForm.Name
End Property

Public Property Get Caption() As String
    Caption = CalcFormsHostForm.Caption
End Property
Public Property Let Caption(ByVal Value As String)
    CalcFormsHostForm.Caption = Value
End Property

Public Property Get BackColor() As Long
    BackColor = CalcFormsHostForm.BackColor
End Property
Public Property Let BackColor(ByVal Value As Long)
    CalcFormsHostForm.BackColor = Value
End Property

Public Property Get Left() As Single
    Left = CalcFormsHostForm.Left
End Property
Public Property Let Left(ByVal Value As Single)
    CalcFormsHostForm.Left = Value
End Property

Public Property Get Top() As Single
    Top = CalcFormsHostForm.Top
End Property
Public Property Let Top(ByVal Value As Single)
    CalcFormsHostForm.Top = Value
End Property

Public Property Get Width() As Single
    Width = CalcFormsHostForm.Width + 12
End Property
Public Property Let Width(ByVal Value As Single)
    CalcFormsHostForm.Width = Value - 12
End Property

Public Property Get Height() As Single
    Height = CalcFormsHostForm.Height + 29.25
End Property
Public Property Let Height(ByVal Value As Single)
    CalcFormsHostForm.Height = Value - 29.25
End Property

Public Property Get InsideWidth() As Single
    InsideWidth = CalcFormsHostForm.Width
End Property

Public Property Get InsideHeight() As Single
    InsideHeight = CalcFormsHostForm.Height
End Property

' The control with the focus. For one inside a Frame or MultiPage this is the outermost container.
Public Property Get ActiveControl() As Object
    Set ActiveControl = CalcFormsHostReducer.ActiveControl
End Property

Public Sub Repaint()
End Sub

Private Sub CalcFormsHostLoad()
    If CalcFormsHostLoaded Then Exit Sub
    CalcFormsHostLoaded = True
    CalcFormsHostBuild
    CalcFormsHostPerformInitialize
End Sub

Public Sub Show(Optional ByVal Modal As Long = 1)
    If Modal <> 0 Then
        CalcFormsHostShowModal
        Exit Sub
    End If
    CalcFormsHostLoad
    If CalcFormsHostVisible Then Exit Sub
    CalcFormsHostVisible = True
    CalcFormsHostReducer.Dispatch "show", 0, 0, 0, 0
End Sub

' The macro stays here until a handler hides or unloads the form. The host gives one input at a
' time; a page's host pauses the macro at NextInput, a desktop host may block there.
Private Sub CalcFormsHostShowModal()
    If CalcFormsHostVisible Then Err.Raise 400, "CalcForms", "Form already displayed; can't show modally"
    Dim Pump As Object
    On Error Resume Next
    Set Pump = CreateObject("CalcForms.Pump")
    On Error GoTo 0
    If Pump Is Nothing Then Err.Raise 5, "CalcForms", "This host has no modal form pump"
    CalcFormsHostLoad
    CalcFormsHostVisible = True
    CalcFormsHostReducer.Dispatch "show", 0, 0, 0, 0
    CalcFormsHostPerformActivate
    Pump.Opened "%FORM_NAME%", CalcFormsHostForm.Caption, CDbl(CalcFormsHostForm.Width), CDbl(CalcFormsHostForm.Height)
    Dim Turn As String
    Do While CalcFormsHostVisible And CalcFormsHostLoaded
        Pump.Changed CalcFormsHostForm.Caption, CDbl(CalcFormsHostForm.Width), CDbl(CalcFormsHostForm.Height)
        CalcFormsHostRender
        Turn = Pump.NextInput("%FORM_NAME%")
        CalcFormsHostTurn Turn, Pump
    Loop
    Pump.Closed "%FORM_NAME%"
End Sub

' One input: its kind and arguments, separated by tabs. Text comes last and may hold tabs.
Private Sub CalcFormsHostTurn(ByVal Turn As String, ByVal Pump As Object)
    Dim Part() As String
    Select Case Mid$(Turn, 1, InStr(Turn & vbTab, vbTab) - 1)
        Case "mouse"
            Part = Split(Turn, vbTab)
            CalcFormsHostDispatch Part(1), CLng(Part(2)), CLng(Part(3)), CInt(Part(4)), CInt(Part(5))
        Case "key"
            Part = Split(Turn, vbTab)
            CalcFormsHostDispatchKey Part(1), CInt(Part(2)), CInt(Part(3))
        Case "char"
            CalcFormsHostDispatchChar Mid$(Turn, 6)
        Case "clipboard"
            CalcFormsHostSetClipboardText Mid$(Turn, 11)
        Case "close"
            CalcFormsHostUnload 0
        Case "focus"
            Pump.Answer CalcFormsHostFocusName
        Case "accessibility"
            Pump.Answer CalcFormsHostAccessibilitySnapshot
        Case "call"
            ' A public method of the form, for a host that inspects it while it is open.
            Part = Split(Turn, vbTab, 3)
            If UBound(Part) = 1 Then
                Pump.Answer CStr(CallByName(Me, Part(1), VbMethod))
            Else
                Pump.Answer CStr(CallByName(Me, Part(1), VbMethod, Part(2)))
            End If
        Case Else
            Err.Raise 5, "CalcForms", "Unknown form input"
    End Select
End Sub

Public Sub Hide()
    If Not CalcFormsHostVisible Then Exit Sub
    CalcFormsHostVisible = False
    CalcFormsHostPerformDeactivate
End Sub

Public Property Get Visible() As Boolean
    Visible = CalcFormsHostVisible
End Property

Private Property Get CalcFormsHostIsLoaded() As Boolean
    CalcFormsHostIsLoaded = CalcFormsHostLoaded
End Property

Private Function CalcFormsHostUnload(ByVal CloseMode As Integer) As Boolean
    If Not CalcFormsHostLoaded Or CalcFormsHostClosing Then Exit Function
    CalcFormsHostClosing = True
    If CalcFormsHostPerformQueryClose(CloseMode) <> 0 Then
        CalcFormsHostClosing = False
        Exit Function
    End If
    Hide
    CalcFormsHostLoaded = False
    CalcFormsHostPerformTerminate
    CalcFormsHostForgetDefault
    CalcFormsHostClosing = False
    CalcFormsHostUnload = True
End Function

' The next use of an unloaded default form loads a new one. The name alone makes a default form
' where there is none; the flag keeps that one from loading, and it is dropped again.
Private Sub CalcFormsHostForgetDefault()
    Dim Lifecycle As ICalcFormsLifecycle
    CalcFormsHostForgetting = True
    Set Lifecycle = %FORM_NAME%
    If Not Lifecycle.IsLoaded Then Set %FORM_NAME% = Nothing
    Set Lifecycle = Nothing
    CalcFormsHostForgetting = False
End Sub

Private Sub Class_Terminate()
    If CalcFormsHostLoaded Then
        CalcFormsHostLoaded = False
        CalcFormsHostPerformTerminate
    End If
End Sub
