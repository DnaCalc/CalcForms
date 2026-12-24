Option Explicit
Implements IOxControl
Implements IOxRepeat
Implements IOxControlHost
Implements IOxControlContainer

Public Event Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)

' Representative MSForms Page object owned by a MultiPage Pages collection.
' A Page is a container: its child controls keep page-local coordinates while
' render/input use the Page client origin supplied by MultiPage.

Private Const OX_BUTTON_LEFT As Integer = 1

Private mOwner As MultiPage
Private mCore As OxControlCore
Private mControls As Controls
Private mIndex As Long
Private mScroller As OxScroller
Private mPressOnBar As Boolean
' The page has a tab, and it can be selected and used.
Private mShown As Boolean
Private mUsable As Boolean
Private mTag As String
Private mControlTipText As String
Private mAccelerator As String

' Kept for code that reads them back; they change nothing yet.
Private mCycle As Long
Private mTransitionEffect As Long
Private mTransitionPeriod As Long

Private Sub Class_Initialize()
    Set mOwner = Nothing
    Set mCore = Nothing
    Set mControls = Nothing
    Set mCore = New OxControlCore
    mCore.Init oxControlPage
    mCore.SetChildClipMargins 0, 0, 0, 0
    Set mScroller = New OxScroller
    mShown = True
    mUsable = True
    Set mControls = New Controls
    mControls.Bind Me
End Sub

Public Sub Init(ByVal Owner As MultiPage, ByVal Index As Long, ByVal Caption As String)
    Set mOwner = Owner
    mIndex = Index
    mCore.DisplayText = Caption
End Sub

Friend Sub Dissolve()
    Set mOwner = Nothing
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = True
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = mControls
End Property

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    PlaceClient
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, mCore.Visible, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height
    Surface.AddChild ClientNodeId()
    Surface.FillRect mCore.PaintLeft, mCore.PaintTop, _
        mCore.Width, mCore.Height, OxThemeFaceColor(oxControlFrame, False, mCore.Enabled), 255
    If Not mCore.Picture Is Nothing Then
        OxPaintPicture Surface, mCore.Picture, mCore.ChildClipLeft, mCore.ChildClipTop, mCore.ChildClipWidth, mCore.ChildClipHeight, _
            mCore.PictureSizeMode, mCore.PictureAlignment, mCore.PictureTiling
    End If
    mScroller.Paint Surface, mCore.PaintLeft, mCore.PaintTop
    Surface.CloseNode

    ' The page's controls stop at its scroll bars.
    Dim I As Long
    Dim Child As IOxControl
    Surface.OpenNodeClipped ClientNodeId(), True, mCore.NodeId, 0, _
        mCore.ChildClipLeft, mCore.ChildClipTop, mCore.ChildClipWidth, mCore.ChildClipHeight, mCore.Visible, _
        mCore.ChildClipLeft, mCore.ChildClipTop, mCore.ChildClipWidth, mCore.ChildClipHeight
    For I = 1 To mControls.Members.Count
        Set Child = mControls.Members.Item(I)
        Surface.AddChild Child.Core.NodeId
    Next I
    Surface.CloseNode

    For I = 1 To mControls.Members.Count
        Set Child = mControls.Members.Item(I)
        Child.Core.SetRenderOffset mCore.ChildClipLeft - mScroller.Left, mCore.ChildClipTop - mScroller.Top
        Child.Core.SetRenderParentId ClientNodeId()
        Child.Render Surface
        Child.Core.ClearDirty
    Next I
End Sub

Private Function ClientNodeId() As Long
    ClientNodeId = mCore.NodeId * 1000 + 902
End Function

Private Sub PlaceClient()
    mScroller.Place mCore.Width, mCore.Height
    mCore.SetChildClipMargins mScroller.LeftMargin, 0, mScroller.RightMargin, mScroller.BottomMargin
End Sub

Public Property Get Controls() As Controls
Attribute Controls.VB_UserMemId = 0
    Set Controls = mControls
End Property

Public Property Get Index() As Long
    Index = mIndex
End Property

Public Sub SetIndex(ByVal Value As Long)
    mIndex = Value
End Sub

Public Property Get Caption() As String
    Caption = mCore.DisplayText
End Property
Public Property Let Caption(ByVal Value As String)
    mCore.DisplayText = Value
    mOwner.NotifyPageChanged
End Property

Public Property Get Selected() As Boolean
    Selected = (mOwner.Value = mIndex)
End Property
Public Property Let Selected(ByVal Value As Boolean)
    If Value Then mOwner.Value = mIndex
End Property

Public Property Get Name() As String
    Name = mCore.Name
End Property
Public Property Let Name(ByVal Value As String)
    mCore.Name = Value
End Property

Public Property Get Left() As Single
    Left = mCore.Left
End Property
Public Property Let Left(ByVal Value As Single)
    mCore.Left = Value
End Property

Public Property Get Top() As Single
    Top = mCore.Top
End Property
Public Property Let Top(ByVal Value As Single)
    mCore.Top = Value
End Property

Public Property Get Width() As Single
    Width = mCore.Width
End Property
Public Property Let Width(ByVal Value As Single)
    mCore.Width = Value
End Property

Public Property Get Height() As Single
    Height = mCore.Height
End Property
Public Property Let Height(ByVal Value As Single)
    mCore.Height = Value
End Property

Public Property Get Visible() As Boolean
    Visible = mShown
End Property
Public Property Let Visible(ByVal Value As Boolean)
    If mShown = Value Then Exit Property
    mShown = Value
    mOwner.NotifyPageShown mIndex
End Property

Public Property Get Enabled() As Boolean
    Enabled = mUsable
End Property
Public Property Let Enabled(ByVal Value As Boolean)
    mUsable = Value
    mOwner.NotifyPageChanged
End Property

' What the control shows of the page: only the selected page is on screen.
Friend Sub Follow(ByVal OnScreen As Boolean, ByVal OwnerEnabled As Boolean)
    mCore.Visible = OnScreen
    mCore.Enabled = OwnerEnabled And mUsable
End Sub

Public Function Diagnostics() As String
    Diagnostics = _
        "index=" & CStr(mIndex) & _
        ";caption=" & Caption & _
        ";selected=" & CStr(Selected) & _
        ";children=" & CStr(mControls.Count) & _
        ";capabilities=" & mCore.CapabilityDescriptor
End Function

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = OX_BUTTON_LEFT And mScroller.Holds(X, Y) Then
        mPressOnBar = True
        If mScroller.AskPress(X, Y) Then DoScroll
        Exit Sub
    End If
    If mOwner Is Nothing Then Exit Sub
    Dim OwnerControl As IOxControl, OwnerCore As OxControlCore
    Set OwnerControl = mOwner
    Set OwnerCore = mOwner.Core
    OwnerControl.OnMouseDown Button, Shift, X + mCore.PaintLeft - OwnerCore.PaintLeft, Y + mCore.PaintTop - OwnerCore.PaintTop
End Sub

Private Property Get IOxRepeat_RepeatDelay() As Long
    IOxRepeat_RepeatDelay = mScroller.RepeatDelay
End Property

Private Sub IOxRepeat_RepeatPress(ByVal X As Single, ByVal Y As Single)
    If mScroller.AskRepeat(X, Y) Then DoScroll
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mPressOnBar And Button = OX_BUTTON_LEFT Then
        mPressOnBar = False
        mScroller.Release
        Exit Sub
    End If
    If mOwner Is Nothing Then Exit Sub
    Dim OwnerControl As IOxControl, OwnerCore As OxControlCore
    Set OwnerControl = mOwner
    Set OwnerCore = mOwner.Core
    OwnerControl.OnMouseUp Button, Shift, X + mCore.PaintLeft - OwnerCore.PaintLeft, Y + mCore.PaintTop - OwnerCore.PaintTop
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mPressOnBar Then
        If mScroller.AskDrag(X, Y) Then DoScroll
    End If
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    ' The second of two quick presses on the bar is one more press.
    If mScroller.Holds(X, Y) Then
        IOxControl_OnMouseDown 1, 0, X, Y
        Exit Function
    End If
End Function

Private Sub IOxControl_OnClick()
End Sub

Private Property Get IOxControl_SupportsClick() As Boolean
    IOxControl_SupportsClick = False
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
    IOxControl_HasPressedVisual = False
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
    IOxControl_AccessibilityRole = "page"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = Caption
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
    IOxControl_AccessibilitySelected = Selected
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
    IOxControl_AccessibilitySelectionStart = mIndex
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
    If Selected Then IOxControl_AccessibilitySelectionLength = 1
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
    If Selected Then IOxControl_AccessibilitySelectionText = Caption
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "container"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
    IOxControl_AccessibilityRowCount = mControls.Count
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = 1
End Property

' A new control has the font of the MultiPage.
Private Sub PassFont(ByVal Control As IOxControl)
    If Not mOwner.Font.IsPlain Then Control.Core.FontObject().Assign mOwner.Font
End Sub

Public Sub RegisterControl(ByVal Control As IOxControl)
    PassFont Control
    Control.Core.Bind Me, Control
    Control.Core.NodeId = mCore.AllocateNodeId()
    mCore.MarkDirty
    mCore.MarkInteractionDirty
End Sub

Public Sub UnregisterControl(ByVal Control As IOxControl)
    Control.Core.Unbind
    mCore.MarkDirty
    mCore.MarkInteractionDirty
End Sub

Private Sub IOxControlContainer_RegisterControl(ByVal Control As IOxControl)
    RegisterControl Control
End Sub

Private Sub IOxControlContainer_UnregisterControl(ByVal Control As IOxControl)
    UnregisterControl Control
End Sub

Private Sub IOxControlContainer_ShowControl(ByVal Control As IOxControl)
    PlaceClient
    If mScroller.AskView(Control.Core.Left, Control.Core.Top, Control.Core.Width, Control.Core.Height) Then DoScroll
    mCore.ShowInContainers
End Sub

Private Sub IOxControlHost_OnControlInvalidated(ByVal Control As IOxControl)
    ' Only the selected page is on screen.
    If Selected Then
        mCore.PassInvalidated Control
    Else
        mCore.MarkDirty
    End If
End Sub

Private Function IOxControlHost_AllocateNodeId() As Long
    IOxControlHost_AllocateNodeId = mCore.AllocateNodeId()
End Function

Private Sub IOxControlHost_OnFocusRequested(ByVal Control As IOxControl)
    mCore.PassFocusRequest Control
End Sub

Private Function IOxControlHost_Zoom() As Long
    IOxControlHost_Zoom = mCore.HostZoom()
End Function

Private Sub IOxControlHost_OnInteractionInvalidated(ByVal Control As IOxControl)
    mCore.MarkInteractionDirty
End Sub

Private Function IOxControlHost_ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant) As Boolean
    IOxControlHost_ReadCells = mCore.PassReadCells(Address, Heads, Value)
End Function

Private Function IOxControlHost_WriteCells(ByVal Address As String, ByVal Value As Variant) As Boolean
    IOxControlHost_WriteCells = mCore.PassWriteCells(Address, Value)
End Function

Private Function IOxControlHost_RaisesEvents() As Boolean
    IOxControlHost_RaisesEvents = mCore.PassRaisesEvents()
End Function

Private Function IOxControlHost_FormControls() As Controls
    Set IOxControlHost_FormControls = mCore.PassFormControls()
End Function

Public Property Get Tag() As String
    Tag = mTag
End Property
Public Property Let Tag(ByVal Value As String)
    mTag = Value
End Property

Public Property Get ControlTipText() As String
    ControlTipText = mControlTipText
End Property
Public Property Let ControlTipText(ByVal Value As String)
    mControlTipText = Value
End Property

Public Property Get Accelerator() As String
    Accelerator = mAccelerator
End Property
Public Property Let Accelerator(ByVal Value As String)
    mAccelerator = VBA.Left$(Value, 1)
End Property

Public Property Get Parent() As Object
    Set Parent = mOwner
End Property

Public Property Get InsideWidth() As Single
    PlaceClient
    InsideWidth = mCore.ChildClipWidth
End Property

Public Property Get InsideHeight() As Single
    PlaceClient
    InsideHeight = mCore.ChildClipHeight
End Property

Public Property Get ActiveControl() As Object
    If Len(mOwner.Core.ActiveChild) = 0 Then Exit Property
    If mControls.Contains(mOwner.Core.ActiveChild) Then Set ActiveControl = mControls.Item(mOwner.Core.ActiveChild)
End Property

Public Sub Repaint()
    mCore.MarkDirty
End Sub

Public Property Get Cycle() As Long
    Cycle = mCycle
End Property
Public Property Let Cycle(ByVal Value As Long)
    mCycle = Value
End Property

Public Property Get TransitionEffect() As Long
    TransitionEffect = mTransitionEffect
End Property
Public Property Let TransitionEffect(ByVal Value As Long)
    mTransitionEffect = Value
End Property

Public Property Get TransitionPeriod() As Long
    TransitionPeriod = mTransitionPeriod
End Property
Public Property Let TransitionPeriod(ByVal Value As Long)
    mTransitionPeriod = Value
End Property

Public Property Get Picture() As Variant
    Set Picture = mCore.Picture
End Property
Public Property Let Picture(ByVal Value As Variant)
    mCore.SetPicture Value
End Property
Public Property Set Picture(ByVal Value As Variant)
    mCore.SetPicture Value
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

' --- Scrolling ---
Public Property Get KeepScrollBarsVisible() As fmScrollBars
    KeepScrollBarsVisible = mScroller.Keep
End Property
Public Property Let KeepScrollBarsVisible(ByVal Value As fmScrollBars)
    mScroller.Keep = Value
    mCore.MarkDirty
End Property

Public Property Get ScrollBars() As fmScrollBars
    ScrollBars = mScroller.Bars
End Property
Public Property Let ScrollBars(ByVal Value As fmScrollBars)
    mScroller.Bars = Value
    mCore.MarkDirty
End Property

Public Property Get VerticalScrollBarSide() As fmVerticalScrollBarSide
    VerticalScrollBarSide = mScroller.Side
End Property
Public Property Let VerticalScrollBarSide(ByVal Value As fmVerticalScrollBarSide)
    mScroller.Side = Value
    mCore.MarkDirty
End Property

Public Property Get ScrollHeight() As Single
    ScrollHeight = mScroller.ContentHeight
End Property
Public Property Let ScrollHeight(ByVal Value As Single)
    mScroller.ContentHeight = Value
    mCore.MarkDirty
End Property

Public Property Get ScrollWidth() As Single
    ScrollWidth = mScroller.ContentWidth
End Property
Public Property Let ScrollWidth(ByVal Value As Single)
    mScroller.ContentWidth = Value
    mCore.MarkDirty
End Property

Public Property Get ScrollLeft() As Single
    ScrollLeft = mScroller.Left
End Property
Public Property Let ScrollLeft(ByVal Value As Single)
    PlaceClient
    If mScroller.AskPosition(Value, mScroller.Top, fmScrollActionPropertyChange) Then DoScroll
End Property

Public Property Get ScrollTop() As Single
    ScrollTop = mScroller.Top
End Property
Public Property Let ScrollTop(ByVal Value As Single)
    PlaceClient
    If mScroller.AskPosition(mScroller.Left, Value, fmScrollActionPropertyChange) Then DoScroll
End Property

Public Sub Scroll(Optional ByVal ActionX As Variant, Optional ByVal ActionY As Variant)
    If IsMissing(ActionX) Then ActionX = 0
    If IsMissing(ActionY) Then ActionY = 0
    PlaceClient
    If mScroller.AskAction(CLng(ActionX), CLng(ActionY)) Then DoScroll
End Sub

' Moves by what was asked for, or by what the Scroll event makes of it.
Private Sub DoScroll()
    Dim ActualX As ReturnSingle, ActualY As ReturnSingle
    Set ActualX = New ReturnSingle
    Set ActualY = New ReturnSingle
    ActualX.Value = mScroller.PossibleX
    ActualY.Value = mScroller.PossibleY
    If mCore.PassRaisesEvents() Then RaiseEvent Scroll(mScroller.ActionX, mScroller.ActionY, mScroller.RequestX, mScroller.RequestY, ActualX, ActualY)
    mScroller.MoveBy ActualX.Value, ActualY.Value
    mCore.MarkDirty
End Sub

Public Property Get CanUndo() As Boolean
    CanUndo = False
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = False
End Property

Public Property Get CanPaste() As Boolean
    CanPaste = False
End Property

Public Function UndoAction() As Boolean
    UndoAction = False
End Function

Public Function RedoAction() As Boolean
    RedoAction = False
End Function
