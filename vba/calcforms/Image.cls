Option Explicit
Implements IOxControl

' Representative MSForms-shaped Image control. The object model owns the picture
' reference and sizing policy; rendering emits a control-blind DrawImage primitive
' with an opaque handle. SetPictureReference names a picture that is not there yet.

Public Event Click()
Public Event DblClick(ByVal Cancel As ReturnBoolean)
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

Private mCore As OxControlCore
Private mPicture As String
Private mPictureOffset As Long
Private mPictureSha256 As String
Private mPictureHandle As String

Private Sub Class_Initialize()
    Set mCore = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlImage
    mPicture = ""
    mPictureOffset = 0
    mPictureSha256 = ""
    mPictureHandle = ""
End Sub

' --- IOxControl ---
Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Surface.OpenNode mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, mCore.Visible

    OxThemePaintControlFrame mCore, Surface
    If Not mCore.Picture Is Nothing Then
        Dim Edge As Single
        Edge = PictureInset()
        OxPaintPicture Surface, mCore.Picture, mCore.PaintLeft + Edge, mCore.PaintTop + Edge, _
            mCore.Width - 2 * Edge, mCore.Height - 2 * Edge, _
            mCore.PictureSizeMode, mCore.PictureAlignment, mCore.PictureTiling
    ElseIf Len(mPictureHandle) > 0 Then
        Dim Inset As Single
        If mCore.BorderStyle = fmBorderStyleSingle Then Inset = 1 Else Inset = 0
        Dim DstW As Single, DstH As Single
        DstW = mCore.Width - (Inset * 2)
        DstH = mCore.Height - (Inset * 2)
        If DstW < 1 Then DstW = 1
        If DstH < 1 Then DstH = 1
        Surface.DrawImage mPictureHandle, _
            0, 0, DstW, DstH, _
            mCore.PaintLeft + Inset, mCore.PaintTop + Inset, DstW, DstH, _
            DrawMode()
    End If

    Surface.CloseNode
End Sub

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = False
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = Nothing
End Property

' --- User-facing properties ---
Public Property Get Name() As String
    Name = mCore.Name
End Property
Public Property Let Name(ByVal Value As String)
    mCore.Rename Value
End Property

Public Property Get Left() As Single
    Left = mCore.Left
End Property
Public Property Let Left(ByVal Value As Single)
    mCore.Left = mCore.Twips(Value)
End Property

Public Property Get Top() As Single
    Top = mCore.Top
End Property
Public Property Let Top(ByVal Value As Single)
    mCore.Top = mCore.Twips(Value)
End Property

Public Property Get Width() As Single
    Width = mCore.Width
End Property
Public Property Let Width(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the Width property. Invalid property value"
    mCore.Width = mCore.Twips(Value)
End Property

Public Property Get Height() As Single
    Height = mCore.Height
End Property
Public Property Let Height(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the Height property. Invalid property value"
    mCore.Height = mCore.Twips(Value)
End Property

Public Property Get Visible() As Boolean
    Visible = mCore.Visible
End Property
Public Property Let Visible(ByVal Value As Boolean)
    mCore.Visible = Value
End Property

Public Property Get Enabled() As Boolean
    Enabled = mCore.Enabled
End Property
Public Property Let Enabled(ByVal Value As Boolean)
    mCore.Enabled = Value
End Property

Public Property Get Picture() As Variant
    Set Picture = mCore.Picture
End Property
Public Property Let Picture(ByVal Value As Variant)
    ShowPicture Value
End Property
Public Property Set Picture(ByVal Value As Variant)
    ShowPicture Value
End Property

Private Sub ShowPicture(ByVal Value As Variant)
    mPicture = ""
    mPictureHandle = ""
    mCore.SetPicture Value
    FitToPicture
End Sub

' With AutoSize the control is as large as its picture and its border.
Private Sub FitToPicture()
    Dim Edge As Single
    If Not mCore.AutoSize Or mCore.Picture Is Nothing Then Exit Sub
    Edge = 2 * PictureInset()
    mCore.Width = mCore.Picture.PointsWide + Edge
    mCore.Height = mCore.Picture.PointsHigh + Edge
End Sub

' The width of the border or edge around the picture.
Private Function PictureInset() As Single
    If mCore.SpecialEffect <> 0 Then
        PictureInset = 1.5
    ElseIf mCore.BorderStyle = fmBorderStyleSingle Then
        PictureInset = 0.75
    End If
End Function

' The name of the picture that SetPictureReference gave.
Public Property Get PicturePath() As String
    PicturePath = mPicture
End Property

Public Property Get PictureOffset() As Long
    PictureOffset = mPictureOffset
End Property
Public Property Let PictureOffset(ByVal Value As Long)
    If mPictureOffset <> Value Then
        mPictureOffset = Value
        mCore.MarkDirty
    End If
End Property

Public Property Get PictureSha256() As String
    PictureSha256 = mPictureSha256
End Property
Public Property Let PictureSha256(ByVal Value As String)
    If mPictureSha256 <> Value Then
        mPictureSha256 = Value
        mCore.MarkDirty
    End If
End Property

Public Property Get PictureHandle() As String
    PictureHandle = mPictureHandle
End Property
Public Property Let PictureHandle(ByVal Value As String)
    If mPictureHandle <> Value Then
        mPictureHandle = Value
        mCore.MarkDirty
    End If
End Property

Public Property Get PictureSizeMode() As Long
    PictureSizeMode = mCore.PictureSizeMode
End Property
Public Property Let PictureSizeMode(ByVal Value As Long)
    mCore.PictureSizeMode = Value
End Property

Public Property Get PictureAlignment() As Long
    PictureAlignment = mCore.PictureAlignment
End Property
Public Property Let PictureAlignment(ByVal Value As Long)
    mCore.PictureAlignment = Value
End Property

Public Property Get PictureTiling() As Boolean
    PictureTiling = mCore.PictureTiling
End Property
Public Property Let PictureTiling(ByVal Value As Boolean)
    mCore.PictureTiling = Value
End Property

Public Function Diagnostics() As String
    Diagnostics = _
        "picture=" & mPicture & _
        ";offset=" & CStr(mPictureOffset) & _
        ";sha256=" & mPictureSha256 & _
        ";handle=" & mPictureHandle & _
        ";size_mode=" & CStr(mCore.PictureSizeMode) & _
        ";draw_mode=" & DrawMode() & _
        ";capabilities=" & mCore.CapabilityDescriptor
End Function

Public Sub SetPictureReference( _
        ByVal Path As String, _
        ByVal Offset As Long, _
        ByVal BytesSha256 As String, _
        ByVal Handle As String)
    mPicture = Path
    mPictureOffset = Offset
    mPictureSha256 = BytesSha256
    mPictureHandle = Handle
    mCore.MarkDirty
End Sub

' --- Runtime-facing input surface ---
Public Sub PerformClick()
    RaiseEvent Click
End Sub

Public Sub PerformMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
End Sub

Public Sub PerformMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

' --- IOxControl reducer input surface ---
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PerformMouseDown Button, Shift, X, Y
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PerformMouseUp Button, Shift, X, Y
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseMove(Button, Shift, X, Y)
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent DblClick(Cancel)
    IOxControl_OnDblClick = Cancel.Value
End Function

Private Sub IOxControl_OnClick()
    PerformClick
End Sub

Private Property Get IOxControl_SupportsClick() As Boolean
    IOxControl_SupportsClick = mCore.SupportsClick
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
    IOxControl_HasPressedVisual = mCore.HasPressedVisual
End Property

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    IOxControl_OnKeyDown = KeyCode
End Function

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    IOxControl_OnKeyUp = KeyCode
End Function

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
End Sub

Private Sub IOxControl_OnEnter()
End Sub

Private Function IOxControl_OnExit() As Boolean
    IOxControl_OnExit = False
End Function

Private Function IOxControl_OnBeforeUpdate() As Boolean
    IOxControl_OnBeforeUpdate = False
End Function

Private Sub IOxControl_OnAfterUpdate()
End Sub

Private Property Get IOxControl_IsDirty() As Boolean
    IOxControl_IsDirty = False
End Property

Private Property Get IOxControl_IsDefault() As Boolean
    IOxControl_IsDefault = False
End Property

Private Property Get IOxControl_IsCancel() As Boolean
    IOxControl_IsCancel = False
End Property

Private Property Get IOxControl_AcceleratorKey() As String
    IOxControl_AcceleratorKey = ""
End Property

Private Function IOxControl_TryKeyboardActivate(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal HasDefaultButton As Boolean) As Boolean
    IOxControl_TryKeyboardActivate = False
End Function

Private Function IOxControl_OnPaste(ByVal Text As String, ByVal Action As Integer, ByVal Shift As Integer) As Boolean
    IOxControl_OnPaste = False
End Function

Private Function IOxControl_OnCopy() As String
    IOxControl_OnCopy = ""
End Function

Private Function IOxControl_OnCut() As String
    IOxControl_OnCut = ""
End Function

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "image"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = mPicture
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
    IOxControl_AccessibilitySelected = False
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
    IOxControl_AccessibilitySelectionStart = 0
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
    IOxControl_AccessibilitySelectionLength = 0
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
    IOxControl_AccessibilitySelectionText = ""
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "image,invoke"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = 0
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = 0
End Property

Private Function DrawMode() As String
    Select Case mCore.PictureSizeMode
        Case 0
            DrawMode = "clip"
        Case 3
            DrawMode = "zoom"
        Case Else
            DrawMode = "stretch"
    End Select
End Function

' --- IControl members common to every control (native, round 14) ---
Public Property Get Tag() As String
    Tag = mCore.Tag
End Property
Public Property Let Tag(ByVal Value As String)
    mCore.Tag = Value
End Property

Public Property Get ControlTipText() As String
    ControlTipText = mCore.ControlTipText
End Property
Public Property Let ControlTipText(ByVal Value As String)
    mCore.ControlTipText = Value
End Property

Public Sub SetFocus()
    mCore.SetFocus
End Sub

Public Property Get BackColor() As Long
    BackColor = mCore.BackColorValue
End Property
Public Property Let BackColor(ByVal Value As Long)
    mCore.BackColor = Value
End Property

Public Property Get BorderColor() As Long
    BorderColor = mCore.BorderColorValue
End Property
Public Property Let BorderColor(ByVal Value As Long)
    mCore.BorderColor = Value
End Property

Public Property Get BorderStyle() As fmBorderStyle
    BorderStyle = mCore.BorderStyle
End Property
Public Property Let BorderStyle(ByVal Value As fmBorderStyle)
    mCore.BorderStyle = Value
End Property

Public Property Get SpecialEffect() As fmSpecialEffect
    SpecialEffect = mCore.SpecialEffect
End Property
Public Property Let SpecialEffect(ByVal Value As fmSpecialEffect)
    mCore.SpecialEffect = Value
End Property

' --- Members of IControl and of the control's own interface that need nothing of the class itself ---
Public Sub Move(Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant, Optional ByVal Layout As Variant)
    If Not IsMissing(Left) Then Me.Left = Left
    If Not IsMissing(Top) Then Me.Top = Top
    If Not IsMissing(Width) Then Me.Width = Width
    If Not IsMissing(Height) Then Me.Height = Height
End Sub

Public Sub ZOrder(Optional ByVal zPosition As Variant)
    mCore.SendTo zPosition
End Sub

Public Property Get Parent() As Object
    Set Parent = mCore.Container
End Property

' --- On a worksheet: what the sheet knows of the control ---
Public Property Get LinkedCell() As String
    LinkedCell = mCore.SheetValue("LinkedCell")
End Property
Public Property Let LinkedCell(ByVal Value As String)
    mCore.PutSheetValue "LinkedCell", Value
End Property
Public Property Get ListFillRange() As String
    ListFillRange = mCore.SheetValue("ListFillRange")
End Property
Public Property Let ListFillRange(ByVal Value As String)
    mCore.PutSheetValue "ListFillRange", Value
End Property
Public Property Get Placement() As Variant
    Placement = mCore.SheetValue("Placement")
End Property
Public Property Let Placement(ByVal Value As Variant)
    mCore.PutSheetValue "Placement", Value
End Property
Public Property Get PrintObject() As Boolean
    PrintObject = mCore.SheetValue("PrintObject")
End Property
Public Property Let PrintObject(ByVal Value As Boolean)
    mCore.PutSheetValue "PrintObject", Value
End Property
Public Property Get AutoLoad() As Boolean
    AutoLoad = mCore.SheetValue("AutoLoad")
End Property
Public Property Let AutoLoad(ByVal Value As Boolean)
    mCore.PutSheetValue "AutoLoad", Value
End Property
Public Property Get TopLeftCell() As Object
    Set TopLeftCell = mCore.SheetValue("TopLeftCell")
End Property
Public Property Get BottomRightCell() As Object
    Set BottomRightCell = mCore.SheetValue("BottomRightCell")
End Property
Public Sub BringToFront()
    mCore.CallSheet "BringToFront"
End Sub
Public Sub SendToBack()
    mCore.CallSheet "SendToBack"
End Sub
Public Sub Activate()
    mCore.CallSheet "Activate"
End Sub
Public Sub [Select]()
    mCore.CallSheet "Select"
End Sub
Public Sub Delete()
    mCore.CallSheet "Delete"
End Sub

Public Property Get Object() As Object
    Set Object = Me
End Property

Public Property Get AutoSize() As Boolean
    AutoSize = mCore.AutoSize
End Property
Public Property Let AutoSize(ByVal Value As Boolean)
    mCore.AutoSize = Value
    FitToPicture
End Property

Public Property Get BackStyle() As Long
    BackStyle = mCore.BackStyle
End Property
Public Property Let BackStyle(ByVal Value As Long)
    mCore.BackStyle = Value
End Property

Public Property Get MousePointer() As Long
    MousePointer = mCore.PointerValue
End Property
Public Property Let MousePointer(ByVal Value As Long)
    mCore.MousePointer = Value
End Property

Public Property Get MouseIcon() As Variant
    Set MouseIcon = mCore.MouseIcon
End Property
Public Property Let MouseIcon(ByVal Value As Variant)
    mCore.SetMouseIcon Value
End Property
Public Property Set MouseIcon(ByVal Value As Variant)
    mCore.SetMouseIcon Value
End Property
