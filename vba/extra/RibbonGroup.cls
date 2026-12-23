Option Explicit
Implements IOxControl

' A group of a ribbon: its caption at the bottom and a line at its right edge. The group's buttons are
' controls of the form that lie over it, so add the group before them. With Launcher = True a small
' button stands in the corner beside the caption.

Public Event LauncherClick()

Private Const CAPTION_HIGH As Single = 13.5
Private Const CORNER_SIDE As Single = 11.25

Private mCore As OxControlCore
Private mLauncher As Boolean
Private mHot As Boolean
Private mPress As Boolean

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    mCore.Focusable = False
    mCore.TracksPointer = True
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Public Property Get Caption() As String
    Caption = mCore.DisplayText
End Property
Public Property Let Caption(ByVal Value As String)
    mCore.DisplayText = Value
End Property

Public Property Get Launcher() As Boolean
    Launcher = mLauncher
End Property
Public Property Let Launcher(ByVal Value As Boolean)
    If mLauncher = Value Then Exit Property
    mLauncher = Value
    mCore.MarkDirty
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, Corner As Single, Color As Long
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    Surface.FillRect X + W - 0.75, Y + 3, 0.75, H - 6, ExLineColor(), 255
    If Len(mCore.RunId) > 0 And mCore.MeasuredWidth > 0 Then
        If mLauncher Then Corner = CORNER_SIDE
        OxThemePaintTextRun mCore, Surface, X + Corner, Y + H - CAPTION_HIGH, W - 2 * Corner, mCore.MeasuredHeight, _
            mCore.RunId, "center", False, True, False
    End If
    If mLauncher Then
        X = X + W - CORNER_SIDE - 1.5
        Y = Y + H - CORNER_SIDE - 1.5
        Color = OxThemeResolveText(mCore)
        ExPaintFace Surface, X, Y, CORNER_SIDE, CORNER_SIDE, mHot And mCore.PointerInside, mPress
        ' Two sides of a square, and an arrow to its lower right corner.
        Surface.Line X + 3, Y + 3, X + 7.5, Y + 3, Color, 255, 0.75
        Surface.Line X + 3, Y + 3, X + 3, Y + 7.5, Color, 255, 0.75
        Surface.Line X + 5.25, Y + 5.25, X + 8.25, Y + 8.25, Color, 255, 0.75
        Surface.Line X + 5.25, Y + 8.25, X + 8.25, Y + 8.25, Color, 255, 0.75
        Surface.Line X + 8.25, Y + 5.25, X + 8.25, Y + 8.25, Color, 255, 0.75
    End If
    Surface.CloseNode
End Sub

Private Function OnLauncher(ByVal X As Single, ByVal Y As Single) As Boolean
    If Not mLauncher Then Exit Function
    X = X - (mCore.Width - CORNER_SIDE - 1.5)
    Y = Y - (mCore.Height - CORNER_SIDE - 1.5)
    OnLauncher = X >= 0 And X < CORNER_SIDE And Y >= 0 And Y < CORNER_SIDE
End Function

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mHot = OnLauncher(X, Y) Then Exit Sub
    mHot = Not mHot
    mCore.MarkDirty
End Sub

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Or Not OnLauncher(X, Y) Then Exit Sub
    mPress = True
    mCore.MarkDirty
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Or Not mPress Then Exit Sub
    mPress = False
    mCore.MarkDirty
    If OnLauncher(X, Y) Then RaiseEvent LauncherClick
End Sub

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "group"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

' --- What this control has no use for ---
Private Property Get IOxControl_IsDirty() As Boolean
End Property

Private Sub IOxControl_OnAfterUpdate()
End Sub

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
End Function

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
End Function

Private Sub IOxControl_OnEnter()
End Sub

Private Function IOxControl_OnExit() As Boolean
End Function

Private Property Get IOxControl_AccessibilityValue() As String
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
End Property

Private Property Get IOxControl_HasChildren() As Boolean
End Property

Private Property Get IOxControl_Children() As Controls
End Property

Private Sub IOxControl_OnClick()
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    IOxControl_OnMouseDown 1, 0, X, Y
End Function

Private Property Get IOxControl_SupportsClick() As Boolean
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
End Property

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
End Sub

Private Function IOxControl_OnBeforeUpdate() As Boolean
End Function

Private Property Get IOxControl_IsDefault() As Boolean
End Property

Private Property Get IOxControl_IsCancel() As Boolean
End Property

Private Property Get IOxControl_AcceleratorKey() As String
End Property

Private Function IOxControl_TryKeyboardActivate(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal HasDefaultButton As Boolean) As Boolean
End Function

Private Function IOxControl_OnPaste(ByVal Text As String, ByVal Action As Integer, ByVal Shift As Integer) As Boolean
End Function

Private Function IOxControl_OnCopy() As String
End Function

Private Function IOxControl_OnCut() As String
End Function

Private Property Get IOxControl_AccessibilitySelected() As Boolean
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
End Property

' --- Properties that every control has ---
Public Property Get Name() As String
    Name = mCore.Name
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
    If Value < 0 Then Err.Raise 380, "CalcFormsExtra", "Could not set the Width property. Invalid property value"
    mCore.Width = mCore.Twips(Value)
End Property

Public Property Get Height() As Single
    Height = mCore.Height
End Property
Public Property Let Height(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcFormsExtra", "Could not set the Height property. Invalid property value"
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

Public Property Get Font() As Font
    Set Font = mCore.FontObject
End Property

Public Property Get ControlTipText() As String
    ControlTipText = mCore.ControlTipText
End Property
Public Property Let ControlTipText(ByVal Value As String)
    mCore.ControlTipText = Value
End Property
