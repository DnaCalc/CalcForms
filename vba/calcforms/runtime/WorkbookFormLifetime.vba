Private CalcFormsHostLoaded As Boolean
Private CalcFormsHostVisible As Boolean
Private CalcFormsHostClosing As Boolean
Private CalcFormsHostActive As Boolean
Private CalcFormsHostPlace As Integer
Private CalcFormsHostTag As String
Private CalcFormsHostWidth As Single
Private CalcFormsHostHeight As Single
Private CalcFormsHostInitialized As Boolean
Private CalcFormsHostModal As Boolean
Private CalcFormsHostPump As Object
Private CalcFormsHostWindow As Long
Private CalcFormsHostPointer As Long
Private CalcFormsHostPointerPicture As String
Private CalcFormsHostPick As String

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

Public Property Get Controls() As MSForms.Controls
Attribute Controls.VB_UserMemId = 0
    CalcFormsHostAlive
    Set Controls = CalcFormsHostForm.Controls
End Property

' The form's own properties. The library's form holds the client area; Excel's Width and Height
' include 16 pixels of borders across, and 39 pixels of caption and borders down. A window has whole
' pixels, so InsideHeight is 171 after Height = 200.
Public Property Get Name() As String
    CalcFormsHostAlive
    Name = CalcFormsHostForm.Name
End Property

Public Property Get Caption() As String
    CalcFormsHostAlive
    Caption = CalcFormsHostForm.Caption
End Property
Public Property Let Caption(ByVal Value As String)
    CalcFormsHostAlive
    CalcFormsHostForm.Caption = Value
End Property

Public Property Get Tag() As String
    CalcFormsHostAlive
    Tag = CalcFormsHostTag
End Property
Public Property Let Tag(ByVal Value As String)
    CalcFormsHostAlive
    CalcFormsHostTag = Value
End Property

Public Property Get BackColor() As Long
    CalcFormsHostAlive
    BackColor = CalcFormsHostForm.BackColor
End Property
Public Property Let BackColor(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.BackColor = Value
End Property

Public Property Get Left() As Single
    CalcFormsHostAlive
    Left = CalcFormsHostForm.Left
End Property
Public Property Let Left(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostForm.Left = Value
End Property

Public Property Get Top() As Single
    CalcFormsHostAlive
    Top = CalcFormsHostForm.Top
End Property
Public Property Let Top(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostForm.Top = Value
End Property

' Where a window opens: 0 at Left and Top, 1 centred on its owner, 2 on the screen, 3 where the
' system puts it.
Public Property Get StartUpPosition() As Integer
    CalcFormsHostAlive
    StartUpPosition = CalcFormsHostPlace
End Property
Public Property Let StartUpPosition(ByVal Value As Integer)
    CalcFormsHostAlive
    If Value < 0 Or Value > 3 Then Err.Raise 380, "CalcForms", "Could not set the StartUpPosition property. Invalid property value."
    CalcFormsHostPlace = Value
End Property

Public Property Get Width() As Single
    CalcFormsHostAlive
    Width = CalcFormsHostWidth
    If Width < 0 Then Width = CalcFormsHostForm.Width + 12
End Property
Public Property Let Width(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostCheckSize Value, "Width"
    If Value < 102 Then Value = 102
    CalcFormsHostWidth = Value
    CalcFormsHostForm.Width = CLng(Value / 0.75) * 0.75 - 12
    CalcFormsHostResized
End Property

Public Property Get Height() As Single
    CalcFormsHostAlive
    Height = CalcFormsHostHeight
    If Height < 0 Then Height = CalcFormsHostForm.Height + 29.25
End Property
Public Property Let Height(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostCheckSize Value, "Height"
    If Value < 29.25 Then Value = 29.25
    CalcFormsHostHeight = Value
    CalcFormsHostForm.Height = CLng(Value / 0.75) * 0.75 - 29.25
    CalcFormsHostResized
End Property

Private Sub CalcFormsHostCheckSize(ByVal Value As Single, ByVal Name As String)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the " & Name & " property. Invalid property value."
End Sub

Public Property Get InsideWidth() As Single
    CalcFormsHostAlive
    InsideWidth = CalcFormsHostForm.ViewWidth
End Property

Public Property Get InsideHeight() As Single
    CalcFormsHostAlive
    InsideHeight = CalcFormsHostForm.ViewHeight
End Property

Public Property Get Enabled() As Boolean
    CalcFormsHostAlive
    Enabled = CalcFormsHostForm.Enabled
End Property
Public Property Let Enabled(ByVal Value As Boolean)
    CalcFormsHostAlive
    CalcFormsHostForm.Enabled = Value
End Property

Public Property Get ForeColor() As Long
    CalcFormsHostAlive
    ForeColor = CalcFormsHostForm.ForeColor
End Property
Public Property Let ForeColor(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.ForeColor = Value
End Property

Public Property Get BorderColor() As Long
    CalcFormsHostAlive
    BorderColor = CalcFormsHostForm.BorderColor
End Property
Public Property Let BorderColor(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.BorderColor = Value
End Property

Public Property Get BorderStyle() As Long
    CalcFormsHostAlive
    BorderStyle = CalcFormsHostForm.BorderStyle
End Property
Public Property Let BorderStyle(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.BorderStyle = Value
End Property

Public Property Get SpecialEffect() As Long
    CalcFormsHostAlive
    SpecialEffect = CalcFormsHostForm.SpecialEffect
End Property
Public Property Let SpecialEffect(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.SpecialEffect = Value
End Property

Public Property Get MousePointer() As Long
    CalcFormsHostAlive
    MousePointer = CalcFormsHostForm.MousePointer
End Property
Public Property Let MousePointer(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.MousePointer = Value
End Property

Public Property Get Cycle() As Long
    CalcFormsHostAlive
    Cycle = CalcFormsHostForm.Cycle
End Property
Public Property Let Cycle(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.Cycle = Value
End Property

Public Property Get DrawBuffer() As Long
    CalcFormsHostAlive
    DrawBuffer = CalcFormsHostForm.DrawBuffer
End Property
Public Property Let DrawBuffer(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.DrawBuffer = Value
End Property

Public Property Get Zoom() As Integer
    CalcFormsHostAlive
    Zoom = CalcFormsHostForm.Zoom
End Property
Public Property Let Zoom(ByVal Value As Integer)
    CalcFormsHostAlive
    CalcFormsHostForm.Zoom = Value
End Property

Public Property Get PictureSizeMode() As Long
    CalcFormsHostAlive
    PictureSizeMode = CalcFormsHostForm.PictureSizeMode
End Property
Public Property Let PictureSizeMode(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.PictureSizeMode = Value
End Property

Public Property Get PictureAlignment() As Long
    CalcFormsHostAlive
    PictureAlignment = CalcFormsHostForm.PictureAlignment
End Property
Public Property Let PictureAlignment(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.PictureAlignment = Value
End Property

Public Property Get PictureTiling() As Boolean
    CalcFormsHostAlive
    PictureTiling = CalcFormsHostForm.PictureTiling
End Property
Public Property Let PictureTiling(ByVal Value As Boolean)
    CalcFormsHostAlive
    CalcFormsHostForm.PictureTiling = Value
End Property

Public Property Get ScrollBars() As Long
    CalcFormsHostAlive
    ScrollBars = CalcFormsHostForm.ScrollBars
End Property
Public Property Let ScrollBars(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.ScrollBars = Value
End Property

Public Property Get KeepScrollBarsVisible() As Long
    CalcFormsHostAlive
    KeepScrollBarsVisible = CalcFormsHostForm.KeepScrollBarsVisible
End Property
Public Property Let KeepScrollBarsVisible(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.KeepScrollBarsVisible = Value
End Property

Public Property Get VerticalScrollBarSide() As Long
    CalcFormsHostAlive
    VerticalScrollBarSide = CalcFormsHostForm.VerticalScrollBarSide
End Property
Public Property Let VerticalScrollBarSide(ByVal Value As Long)
    CalcFormsHostAlive
    CalcFormsHostForm.VerticalScrollBarSide = Value
End Property

Public Property Get ScrollHeight() As Single
    CalcFormsHostAlive
    ScrollHeight = CalcFormsHostForm.ScrollHeight
End Property
Public Property Let ScrollHeight(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostForm.ScrollHeight = Value
End Property

Public Property Get ScrollWidth() As Single
    CalcFormsHostAlive
    ScrollWidth = CalcFormsHostForm.ScrollWidth
End Property
Public Property Let ScrollWidth(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostForm.ScrollWidth = Value
End Property

Public Property Get ScrollLeft() As Single
    CalcFormsHostAlive
    ScrollLeft = CalcFormsHostForm.ScrollLeft
End Property
Public Property Let ScrollLeft(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostForm.ScrollLeft = Value
End Property

Public Property Get ScrollTop() As Single
    CalcFormsHostAlive
    ScrollTop = CalcFormsHostForm.ScrollTop
End Property
Public Property Let ScrollTop(ByVal Value As Single)
    CalcFormsHostAlive
    CalcFormsHostForm.ScrollTop = Value
End Property

Public Property Get CanUndo() As Boolean
    CalcFormsHostAlive
    CanUndo = False
End Property

Public Property Get CanRedo() As Boolean
    CalcFormsHostAlive
    CanRedo = False
End Property

Public Property Get CanPaste() As Boolean
    CalcFormsHostAlive
    CanPaste = False
End Property

Public Function UndoAction() As Boolean
    CalcFormsHostAlive
    UndoAction = False
End Function

Public Function RedoAction() As Boolean
    CalcFormsHostAlive
    RedoAction = False
End Function

Public Property Get Font() As MSForms.Font
    CalcFormsHostAlive
    Set Font = CalcFormsHostForm.Font
End Property
Public Property Set Font(ByVal Value As MSForms.Font)
    CalcFormsHostAlive
    Set CalcFormsHostForm.Font = Value
End Property

Public Property Get Picture() As Variant
    CalcFormsHostAlive
    Set Picture = CalcFormsHostForm.Picture
End Property
Public Property Let Picture(ByVal Value As Variant)
    CalcFormsHostAlive
    CalcFormsHostForm.Picture = Value
End Property
Public Property Set Picture(ByVal Value As Variant)
    CalcFormsHostAlive
    Set CalcFormsHostForm.Picture = Value
End Property

Public Sub Scroll(Optional ByVal ActionX As Variant, Optional ByVal ActionY As Variant)
    CalcFormsHostAlive
    If IsMissing(ActionX) Then ActionX = 0
    If IsMissing(ActionY) Then ActionY = 0
    CalcFormsHostForm.Scroll ActionX, ActionY
End Sub

Public Sub Move(Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant, Optional ByVal Layout As Variant)
    CalcFormsHostAlive
    If Not IsMissing(Left) Then Me.Left = Left
    If Not IsMissing(Top) Then Me.Top = Top
    If Not IsMissing(Width) Then Me.Width = Width
    If Not IsMissing(Height) Then Me.Height = Height
End Sub

' The control with the focus. For one inside a Frame or MultiPage this is the outermost container.
Public Property Get ActiveControl() As Object
    CalcFormsHostAlive
    Set ActiveControl = CalcFormsHostReducer.ActiveControl
End Property

' A macro that runs on shows what it did to the form so far.
Public Sub Repaint()
    CalcFormsHostAlive
    If CalcFormsHostVisible And Not CalcFormsHostPump Is Nothing Then CalcFormsHostRefresh
End Sub

' Initialize sets the size without the event.
Private Sub CalcFormsHostResized()
    If Not CalcFormsHostInitialized Then Exit Sub
%RESIZE%
End Sub

' An unloaded form keeps its controls while a handler of its own still runs, but not its own members.
Private Sub CalcFormsHostAlive()
    If Not CalcFormsHostLoaded Then Err.Raise -2147418105, "CalcForms", "Automation error"
End Sub

Private Sub CalcFormsHostLoad()
    If CalcFormsHostLoaded Then Exit Sub
    CalcFormsHostLoaded = True
    CalcFormsHostWidth = -1
    CalcFormsHostHeight = -1
    CalcFormsHostBuild
    CalcFormsHostPerformInitialize
    CalcFormsHostInitialized = True
    CalcFormsHostForm.MarkInitialized
End Sub

Public Sub Show(Optional ByVal Modal As Long = 1)
    CalcFormsHostAlive
    UserForms.CalcFormsHostKeep Me
    If CalcFormsHostVisible Then
        If Modal = 0 Then Exit Sub
        Err.Raise 400, "CalcForms", "Form already displayed; can't show modally"
    End If
    Set CalcFormsHostPump = Nothing
    On Error Resume Next
    Set CalcFormsHostPump = CreateObject("CalcForms.Pump")
    On Error GoTo 0
    If Modal <> 0 And CalcFormsHostPump Is Nothing Then Err.Raise 5, "CalcForms", "This host has no modal form pump"
    CalcFormsHostModal = (Modal <> 0)
    CalcFormsHostVisible = True
    CalcFormsHostReducer.Dispatch "show", 0, 0, 0, 0
    If Not CalcFormsHostPump Is Nothing Then CalcFormsHostOpen
    If CalcFormsHostModal Then CalcFormsHostWait
End Sub

' Only a form at 0 or 3 opens at its own Left and Top. The host answers with the corner of the
' window when it knows it: left and top in points, separated by a tab.
Private Sub CalcFormsHostOpen()
    Dim Corner() As String
    CalcFormsHostPointer = 0
    CalcFormsHostPointerPicture = ""
    CalcFormsHostPick = ""
    CalcFormsHostWindow = CalcFormsHostPump.Opened("%FORM_NAME%", CalcFormsHostForm.Caption, CDbl(CalcFormsHostForm.Width), CDbl(CalcFormsHostForm.Height), CalcFormsHostModal, CLng(CalcFormsHostPlace), CDbl(CalcFormsHostForm.Left), CDbl(CalcFormsHostForm.Top))
    If CalcFormsHostPlace <> 1 And CalcFormsHostPlace <> 2 Then Exit Sub
    Corner = Split(CalcFormsHostPump.Corner(CalcFormsHostWindow), vbTab)
    If UBound(Corner) <> 1 Then Exit Sub
    CalcFormsHostForm.Left = Val(Corner(0))
    CalcFormsHostForm.Top = Val(Corner(1))
End Sub

' The macro stays here until a handler hides or unloads the form. The host gives one input at a
' time; a page's host pauses the macro at NextInput, a desktop host may block there.
Private Sub CalcFormsHostWait()
    Dim Turn As String
    CalcFormsHostPerformActivate
    Do While CalcFormsHostVisible And CalcFormsHostLoaded
        CalcFormsHostRefresh
        Turn = CalcFormsHostPump.NextInput(CalcFormsHostWindow)
        CalcFormsHostTurn Turn, CalcFormsHostPump
    Loop
End Sub

' The window as the form's code left it. The host takes what Render drew at Changed, and says
' whether it wants the list of controls for assistive technology, which then differs too.
Private Sub CalcFormsHostRefresh()
    CalcFormsHostForm.FollowCells
    CalcFormsHostRender
    If CBool(CalcFormsHostPump.Changed(CalcFormsHostWindow, CalcFormsHostForm.Caption, CDbl(CalcFormsHostForm.Width), CDbl(CalcFormsHostForm.Height))) Then
        CalcFormsHostPump.Described CalcFormsHostWindow, CalcFormsHostAccessibilitySnapshot
    End If
    If CalcFormsHostReducer.ShownPointer <> CalcFormsHostPointer Or CalcFormsHostReducer.ShownPointerPicture <> CalcFormsHostPointerPicture Then
        CalcFormsHostPointer = CalcFormsHostReducer.ShownPointer
        CalcFormsHostPointerPicture = CalcFormsHostReducer.ShownPointerPicture
        CalcFormsHostPump.Pointer CalcFormsHostWindow, CalcFormsHostPointer, CalcFormsHostPointerPicture
    End If
    ' A RefEdit that has the focus: the host lets the person point at cells for it.
    If CalcFormsHostReducer.PickState <> CalcFormsHostPick Then
        CalcFormsHostPick = CalcFormsHostReducer.PickState
        CalcFormsHostPump.Picks CalcFormsHostWindow, CalcFormsHostPick
    End If
    ' Told after each turn, so that a host asks for the next step only when this one is done.
    If CalcFormsHostReducer.RepeatDelay > 0 Then CalcFormsHostPump.Repeat CalcFormsHostWindow, CalcFormsHostReducer.RepeatDelay
End Sub

' A modeless form between macros: it activates once, takes the input that came, and draws itself.
Private Sub ICalcFormsLifecycle_Settle(ByVal TakeInput As Boolean)
    Dim Turn As String
    If CalcFormsHostModal Or CalcFormsHostPump Is Nothing Then Exit Sub
    If CalcFormsHostVisible And Not CalcFormsHostActive Then CalcFormsHostPerformActivate
    Do While TakeInput And CalcFormsHostVisible And CalcFormsHostLoaded
        Turn = CalcFormsHostPump.WaitingInput(CalcFormsHostWindow)
        If Len(Turn) = 0 Then Exit Do
        CalcFormsHostTurn Turn, CalcFormsHostPump
    Loop
    If CalcFormsHostVisible And CalcFormsHostLoaded Then CalcFormsHostRefresh
End Sub

' The macro failed. A form that it was still showing modally, or that had not become active yet, goes
' without its events.
Private Sub ICalcFormsLifecycle_EndUnactivated()
    If Not CalcFormsHostVisible Or (CalcFormsHostActive And Not CalcFormsHostModal) Then Exit Sub
    CalcFormsHostClosed
    CalcFormsHostLoaded = False
    UserForms.CalcFormsHostDrop Me
    CalcFormsHostIsDefault
End Sub

Private Sub CalcFormsHostClosed()
    CalcFormsHostVisible = False
    If Not CalcFormsHostPump Is Nothing Then CalcFormsHostPump.Closed CalcFormsHostWindow
    Set CalcFormsHostPump = Nothing
End Sub

' One input: its kind and arguments, separated by tabs. Text comes last and may hold tabs.
Private Sub CalcFormsHostTurn(ByVal Turn As String, ByVal Pump As Object)
    Dim Part() As String, Window As Long, Copied As String
    Select Case Mid$(Turn, 1, InStr(Turn & vbTab, vbTab) - 1)
        Case "mouse"
            Part = Split(Turn, vbTab)
            CalcFormsHostDispatch Part(1), CLng(Part(2)), CLng(Part(3)), CInt(Part(4)), CInt(Part(5))
        Case "key"
            Part = Split(Turn, vbTab)
            Window = CalcFormsHostWindow
            CalcFormsHostDispatchKey Part(1), CInt(Part(2)), CInt(Part(3))
            ' Ctrl+C or Ctrl+X: the text goes to the host's clipboard.
            If (CInt(Part(3)) And 2) = 0 Then Exit Sub
            Copied = CalcFormsHostReducer.TakeCopied
            If Len(Copied) > 0 Then Pump.Copied Window, Copied
        Case "char"
            CalcFormsHostDispatchChar Mid$(Turn, 6)
        Case "enter"
            CalcFormsHostReducer.EnterControl Mid$(Turn, 7)
        Case "pick"
            Part = Split(Turn, vbTab, 3)
            CalcFormsHostReducer.TakePick Part(2), CLng(Part(1))
        Case "fold"
            CalcFormsHostReducer.FoldPick Mid$(Turn, 6) = "1"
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
    CalcFormsHostClosed
    CalcFormsHostPerformDeactivate
    If Not CalcFormsHostIsDefault() Then UserForms.CalcFormsHostDrop Me
End Sub

Public Property Get Visible() As Boolean
    CalcFormsHostAlive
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
    CalcFormsHostReducer.CloseFocus CloseMode = 0
    Hide
    CalcFormsHostLoaded = False
    CalcFormsHostPerformTerminate
    UserForms.CalcFormsHostDrop Me
    CalcFormsHostIsDefault
    CalcFormsHostClosing = False
    CalcFormsHostUnload = True
End Function

' Whether this is the default form. The name alone makes a default form where there is none; the
' flag keeps that one from loading, and it is dropped again. So is an unloaded default form: the
' next use of its name loads a new one.
Private Function CalcFormsHostIsDefault() As Boolean
    Dim Lifecycle As ICalcFormsLifecycle, Own As ICalcFormsLifecycle, Before As Boolean
    Before = CalcFormsHostForgetting
    CalcFormsHostForgetting = True
    Set Own = Me
    Set Lifecycle = %FORM_NAME%
    CalcFormsHostIsDefault = (Lifecycle Is Own)
    If Not Lifecycle.IsLoaded Then Set %FORM_NAME% = Nothing
    Set Lifecycle = Nothing
    CalcFormsHostForgetting = Before
End Function

Private Sub Class_Terminate()
    If CalcFormsHostLoaded Then
        CalcFormsHostLoaded = False
        CalcFormsHostPerformTerminate
    End If
    If Not CalcFormsHostReducer Is Nothing Then CalcFormsHostReducer.Dissolve
    If Not CalcFormsHostForm Is Nothing Then CalcFormsHostForm.Dissolve
End Sub
