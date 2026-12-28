Option Explicit

' First-class CalcForms interaction manager. The control behavior the Rust crate calcforms-core's
' reduce() used to own now lives here in VBA (memory calcforms-reducer-home-decision; design in
' docs/specs/MESSAGE_HANDLING_AND_UPDATE_FLOW.md). It owns the form-level interaction state
' (focus, mouse capture, armed pressed control, hover/cursor target, tab/default/cancel/
' accelerator indexes, and validation transfer), routes normalized input over the form's controls
' by pure geometry, and lets each control raise its own ordered FM20 events through IOxControl.
' No Rust reducer is in the loop; OxReducer is only the compatibility facade.
'
' Scope so far (epic oxforms-ih6): CommandButton/Label/TextBox/CheckBox route through this
' VBA reducer for mouse, focus, keyboard, two-stage validation, Tab traversal, default/cancel
' buttons, accelerators, KeyDown swallow linkage, clipboard paste/copy/cut, text drop, and
' the single-line TextBox caret/selection path. Still out of scope: IME/dead keys, full
' multiline TextBox parity, and broad control coverage.

' MSForms Button arg: the left mouse button.
Private Const OX_BUTTON_LEFT As Integer = 1
' Virtual key codes the reducer routes specially.
Private Const OX_KEY_TAB As Integer = 9
Private Const OX_KEY_ENTER As Integer = 13
Private Const OX_KEY_SPACE As Integer = 32
Private Const OX_KEY_ESCAPE As Integer = 27
Private Const OX_KEY_C As Integer = 67
Private Const OX_KEY_V As Integer = 86
Private Const OX_KEY_X As Integer = 88
' MSForms Shift-arg bitmask: 1 = Shift, 2 = Ctrl, 4 = Alt.
Private Const OX_SHIFT_SHIFT As Integer = 1
Private Const OX_SHIFT_CTRL As Integer = 2
Private Const OX_SHIFT_ALT As Integer = 4
' fmAction: 2 = paste (the Action arg of BeforeDropOrPaste).
Private Const OX_ACTION_PASTE As Integer = 2
' Suffix of the tab-list token for a MultiPage's page-client stop.
Private Const TAB_PAGE_CLIENT As String = "#page"

Private mForm As UserForm
' The same form, for its FocusRequested event. CalcVBA cannot call a Friend member (OnMouseDown)
' through a WithEvents variable: error 438.
Private WithEvents mFormEvents As UserForm
Private mBarPress As Boolean       ' the form's own scroll bar has the press
Private mShown As Boolean         ' the form was on the screen
Private mCaptureName As String    ' control holding the mouse capture ("" = none)
Private mOtherName As String ' has the press of another button
Private mFormPress As Integer      ' the press began on the form itself: 1, 2 for a second click, else 0
Private mPressedName As String    ' control whose pressed visual is armed ("" = none)
Private mFocusName As String      ' the focused control ("" = form / no control focused)
Private mSpaceName As String      ' the button that the space bar holds down ("" = none)
Private mSwallowNextChar As Boolean ' a swallowed KeyDown suppresses the following character
Private mCopied As String         ' text copied or cut since the host last took it
Private mClipboardText As String  ' the current clipboard text (the host pushes it; "" = empty)
Private mDpiX As Long
Private mDpiY As Long
Private mEffects As String        ' ordered '|'-joined effect log for the current Dispatch
Private mInteractionIndexDirty As Boolean
Private mIndexedInteractionRevision As Long
Private mInteractionIndexBuildCount As Long
' The names of the tab stops, in their order.
Private mTabNames As Collection
Private mFirstTabName As String
Private mLastTabName As String
' A MultiPage is two Tab stops (native, round 13): its header row, then the selected page. The
' page stops of MultiPages whose selected page holds no tab-stop control are listed as
' "|Name|"; the stop is the token Name & TAB_PAGE_CLIENT in the tab lists. FocusName is the
' MultiPage at both stops (native Form.ActiveControl cannot tell them apart); mFocusClient says
' which one holds focus.
Private mFocusClient As Boolean
Private mClientStops As String
Private mDefaultButtonName As String
Private mCancelButtonName As String
Private mHoverName As String
Private mReconciled As String ' the names that ReconcileInteractionState has checked against the index
Private mPointerRepaint As Boolean ' the control that the pointer left looks different now
Private mCursorTargetName As String
Private mCursorPointer As Long
Private mCursorIcon As OxPicture ' the picture for fmMousePointerCustom
Private mAccelA As String
Private mAccelB As String
Private mAccelC As String
Private mAccelD As String
Private mAccelE As String
Private mAccelF As String
Private mAccelG As String
Private mAccelH As String
Private mAccelI As String
Private mAccelJ As String
Private mAccelK As String
Private mAccelL As String
Private mAccelM As String
Private mAccelN As String
Private mAccelO As String
Private mAccelP As String
Private mAccelQ As String
Private mAccelR As String
Private mAccelS As String
Private mAccelT As String
Private mAccelU As String
Private mAccelV As String
Private mAccelW As String
Private mAccelX As String
Private mAccelY As String
Private mAccelZ As String

Private Sub Class_Initialize()
    Set mForm = Nothing
    Set mFormEvents = Nothing
    Set mTabNames = Nothing
End Sub

Public Sub Init(ByVal Form As UserForm)
    Set mForm = Form
    Set mFormEvents = Form
    mBarPress = False
    mCaptureName = ""
    mFormPress = 0
    mPressedName = ""
    mFocusName = ""
    mFocusClient = False
    mClientStops = ""
    mSwallowNextChar = False
    mClipboardText = ""
    mCopied = ""
    mDpiX = 96
    mDpiY = 96
    mInteractionIndexDirty = True
    mIndexedInteractionRevision = -1
    mInteractionIndexBuildCount = 0
    Set mTabNames = New Collection
    mFirstTabName = ""
    mLastTabName = ""
    mDefaultButtonName = ""
    mCancelButtonName = ""
    mHoverName = ""
    mCursorTargetName = ""
    mCursorPointer = 0
End Sub

Friend Sub Dissolve()
    Set mFormEvents = Nothing
    Set mForm = Nothing
End Sub

' The host pushes the current clipboard text before dispatching a Ctrl+V (the live OS clipboard
' read is the host's job; the reducer treats it as already-resolved text). "" = empty clipboard.
Public Sub SetClipboardText(ByVal Text As String)
    mClipboardText = Text
End Sub

' The text that was copied or cut since the last call, for the host's clipboard. "" = none.
Public Function TakeCopied() As String
    TakeCopied = mCopied
    mCopied = ""
End Function

Public Property Get ClipboardText() As String
    ClipboardText = mClipboardText
End Property

' The currently focused control's name ("" = none). Test/diagnostic surface.
' The form's ActiveControl: the focused control, or the outermost container around it.
Public Property Get ActiveControl() As IOxControl
    Dim Path As Collection
    Set Path = FocusPath(mFocusName)
    If Path.Count > 0 Then Set ActiveControl = Path.Item(1)
End Property

Public Property Get FocusName() As String
    FocusName = mFocusName
End Property

' True while a MultiPage's page client (not its header row) holds focus. FocusName is the
' MultiPage at both stops.
Friend Property Get FocusOnPageClient() As Boolean
    FocusOnPageClient = mFocusClient
End Property

Public Property Get CaptureName() As String
    CaptureName = mCaptureName
End Property

Public Property Get PressedName() As String
    PressedName = mPressedName
End Property

Public Property Get HoverName() As String
    HoverName = mHoverName
End Property

Public Property Get CursorTargetName() As String
    CursorTargetName = mCursorTargetName
End Property

Public Property Get CursorPointer() As Long
    CursorPointer = mCursorPointer
End Property

' The pointer to show: over the scroll bar of a text box it is the arrow, not the I-beam.
Public Property Get ShownPointer() As Long
    Dim Control As IOxControl, Box As TextBox, IsVisible As Boolean, IsEnabled As Boolean
    ShownPointer = mCursorPointer
    If ShownPointer <> fmMousePointerIBeam Then Exit Property
    If Not EffectiveControlState(mCursorTargetName, Control, IsVisible, IsEnabled) Then Exit Property
    If Control.Core.Kind <> oxControlTextBox Then Exit Property
    Set Box = Control
    If Box.PointerOnBar Then ShownPointer = fmMousePointerDefault
End Property

' The number of the picture that is the pointer, or "" where it is no picture.
Public Property Get ShownPointerPicture() As String
    If mCursorPointer = fmMousePointerCustom And Not mCursorIcon Is Nothing Then ShownPointerPicture = mCursorIcon.Number
End Property

Public Property Get InteractionIndexBuildCount() As Long
    InteractionIndexBuildCount = mInteractionIndexBuildCount
End Property

Public Property Get InteractionStateSummary() As String
    EnsureInteractionIndex
    InteractionStateSummary = _
        "focus=" & mFocusName & _
        ";capture=" & mCaptureName & _
        ";pressed=" & mPressedName & _
        ";hover=" & mHoverName & _
        ";cursor_target=" & mCursorTargetName & _
        ";cursor=" & CStr(mCursorPointer) & _
        ";index_revision=" & CStr(mIndexedInteractionRevision) & _
        ";index_builds=" & CStr(mInteractionIndexBuildCount)
End Property

Public Sub InvalidateInteractionIndex()
    mInteractionIndexDirty = True
End Sub

Public Property Get InteractionIndexSummary() As String
    EnsureInteractionIndex

    Dim Text As String
    Text = "revision=" & CStr(mIndexedInteractionRevision) & _
        ";builds=" & CStr(mInteractionIndexBuildCount) & _
        ";first=" & mFirstTabName & _
        ";last=" & mLastTabName & _
        ";default=" & mDefaultButtonName & _
        ";cancel=" & mCancelButtonName & _
        ";hover=" & mHoverName & _
        ";cursor_target=" & mCursorTargetName & _
        ";cursor=" & CStr(mCursorPointer)

    Dim I As Long
    For I = 0 To 25
        If Len(AcceleratorName(I)) > 0 Then
            Text = Text & ";alt+" & Chr$(65 + I) & "=" & AcceleratorName(I)
        End If
    Next I
    InteractionIndexSummary = Text
End Property

Public Property Get AccessibilitySnapshot() As String
    EnsureInteractionIndex

    Dim Service As OxAccessibilityService
    Set Service = New OxAccessibilityService
    AccessibilitySnapshot = Service.Snapshot(mForm, mFocusName)
End Property

' THE VBA REDUCE for pointer input. Kind is "mousedown" | "mousemove" | "mouseup".
' X/Y are form-logical points; Button/Shift are the MSForms scalar args. Routes
' geometrically, mutates interaction state, raises the control's FM20 events in order, and
' repaints. Returns the ordered effect log: a '|'-joined sequence such as
'   "mousedown:Btn1|press:Btn1|repaint"  then  "mouseup:Btn1|click:Btn1|release:Btn1|repaint".
Public Function Dispatch( _
        ByVal Kind As String, ByVal X As Long, ByVal Y As Long, _
        ByVal Button As Integer, ByVal Shift As Integer) As String
    Dim PreviousEffects As String
    PreviousEffects = BeginEffectLog()
    EnsureInteractionIndex
    ' A disabled form takes no input. A drag of its scroll bar goes on.
    If Not mForm.Enabled And Kind <> "show" And Not mBarPress Then Kind = ""
    Select Case Kind
        Case "show"
            mForm.PrepareShown
            Dim InitialTarget As String
            If Len(mFocusName) = 0 Then InitialTarget = FirstShowTargetIn(mForm.Controls)
            mShown = True
            ForgetChanges mForm.Controls, InitialTarget & mFocusName
            If Len(InitialTarget) > 0 Then TransferFocusTo InitialTarget
        Case "mousedown"
            ReduceMouseDown X, Y, Button, Shift, False
        Case "dblclick"
            ReduceMouseDown X, Y, Button, Shift, True
        Case "mousemove"
            ReduceMouseMove X, Y, Button, Shift
        Case "repeat"
            RepeatPress X, Y
        Case "mouseup"
            ReduceMouseUp X, Y, Button, Shift
    End Select
    Dispatch = EndEffectLog(PreviousEffects)
End Function

' SetFocus from code. A Frame passes the focus to its active control, or to its first one.
Private Sub mFormEvents_FocusRequested(ByVal Control As IOxControl, ByRef Accepted As Boolean, ByRef Kept As Boolean)
    Dim Target As String
    EnsureInteractionIndex
    Target = Control.Core.Name
    If Control.Core.Kind = oxControlFrame Then
        Target = Control.Core.ActiveChild
        If Not CanHoldFocus(Target) Then Target = FirstShowTargetIn(Control.Children)
    End If
    If Not CanHoldFocus(Target) Then Exit Sub
    Accepted = True
    ' A handler of BeforeUpdate or Exit can keep the focus where it is.
    If Target <> mFocusName Then Kept = Not TransferFocusTo(Target)
End Sub

' The person moved the focus to a control without the mouse or a key, as a screen reader does.
Public Sub EnterControl(ByVal Name As String)
    EnsureInteractionIndex
    If Name = mFocusName Or Not CanHoldFocus(Name) Then Exit Sub
    TransferFocusTo Name
    Repaint
End Sub

Private Sub ReduceMouseDown(ByVal X As Long, ByVal Y As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal Second As Boolean)
    Dim Hit As IOxControl
    Set Hit = HitTest(X, Y)
    CloseListUnlessHit Hit
    If OnFormBar(X, Y) Then
        If Button <> OX_BUTTON_LEFT Then Exit Sub
        mBarPress = True
        mForm.PressBar X, Y
        Repaint
        Exit Sub
    End If
    If Button <> OX_BUTTON_LEFT Then
        PressOther Hit, X, Y, Button, Shift
        Exit Sub
    End If
    If Hit Is Nothing Then
        ResolvePointerTarget Nothing
        If Second Then
            mFormPress = 2
            mForm.OnDblClick
        Else
            mFormPress = 1
            mForm.OnMouseDown Button, Shift, CSng(X), CSng(Y)
        End If
        Exit Sub
    End If
    ResolvePointerTarget Hit

    ' Focus moves to a focusable control BEFORE the MouseDown fires. Running the focus-out
    ' validation synchronously here reproduces the oracle order (Exit -> Enter -> MouseDown, or
    ' BeforeUpdate -> AfterUpdate -> Exit -> Enter -> MouseDown when the losing control is dirty)
    ' with no fold-back. If validation vetoes, the click is absorbed: focus stays and no MouseDown
    ' fires (oracle "veto absorbs the deferred press").
    If Not PressTakesFocus(Hit) Then Exit Sub

    If Second Then
        Emit "dblclick:" & Hit.Core.Name
        If Hit.OnDblClick(CSng(X - Hit.Core.PaintLeft), CSng(Y - Hit.Core.PaintTop)) Then Exit Sub
    Else
        Hit.OnMouseDown Button, Shift, CSng(X - Hit.Core.PaintLeft), CSng(Y - Hit.Core.PaintTop)
        Emit "mousedown:" & Hit.Core.Name
    End If

    ' Any press on a control takes the mouse capture (matches the oracle apply_mouse_press,
    ' which captures unconditionally): a later up/drag routes back to this control even if the
    ' pointer drifts off it. Capture, not the pressed visual, is what gates the eventual Click.
    mCaptureName = Hit.Core.Name

    ' Controls with a pressed visual (CommandButton/CheckBox) also arm it until the matching up.
    If Hit.HasPressedVisual Then
        mPressedName = Hit.Core.Name
        Hit.Core.Pressed = True
        Emit "press:" & Hit.Core.Name
        Repaint
    ElseIf Hit.Core.Dirty Then
        Repaint
    End If
End Sub

' Milliseconds until the host repeats the press that is held (Dispatch "repeat"), or 0. The first
' time it takes five times as long, as the Delay property says.
Public Property Get RepeatDelay() As Long
    Dim Target As IOxRepeat
    If mBarPress Then
        RepeatDelay = mForm.BarRepeatDelay
    Else
        Set Target = HeldControl()
        If Not Target Is Nothing Then RepeatDelay = Target.RepeatDelay
    End If
End Property

Private Sub RepeatPress(ByVal X As Long, ByVal Y As Long)
    Dim Target As IOxRepeat, Held As IOxControl
    If mBarPress Then
        mForm.RepeatBar X, Y
        Repaint
        Exit Sub
    End If
    Set Target = HeldControl()
    If Target Is Nothing Then Exit Sub
    Set Held = Target
    If Not Held.Core.Enabled Or Not Held.Core.Visible Then Exit Sub
    Target.RepeatPress CSng(X - Held.Core.PaintLeft), CSng(Y - Held.Core.PaintTop)
    If Held.Core.Dirty Then Repaint
End Sub

' The control with the pressed left button, when its press can repeat.
Private Function HeldControl() As IOxRepeat
    Dim Held As IOxControl
    If Len(mCaptureName) = 0 Then Exit Function
    Set Held = mForm.ControlByName(mCaptureName)
    If TypeOf Held Is IOxRepeat Then Set HeldControl = Held
End Function

' The form's own scroll bars lie over its controls, but under an open list.
Private Function OnFormBar(ByVal X As Long, ByVal Y As Long) As Boolean
    If Not mForm.BarHolds(X, Y) Then Exit Function
    If Not mForm.OpenList Is Nothing Then
        If mForm.OpenList.ListHolds(X, Y) Then Exit Function
    End If
    OnFormBar = True
End Function

Private Function PressTakesFocus(ByVal Hit As IOxControl) As Boolean
    PressTakesFocus = True
    If Hit.Core.Focusable And Hit.Core.TakeFocusOnClick And Hit.Core.Name <> mFocusName Then
        ' The press goes on where it is: nothing scrolls away under the mouse.
        PressTakesFocus = TransferFocusTo(Hit.Core.Name, False)
        If Not PressTakesFocus Then Repaint
    ElseIf mFocusClient And Hit.Core.Name = mFocusName Then
        SetFocusPart False
    End If
End Function

' The right and the middle button move the focus and raise their events, but change no value or row
' and click nothing (the right one: Excel 16.0). The release goes to the control that had the press, as with the left button.
Private Sub PressOther(ByVal Hit As IOxControl, ByVal X As Long, ByVal Y As Long, ByVal Button As Integer, ByVal Shift As Integer)
    ResolvePointerTarget Hit
    mOtherName = ""
    If Hit Is Nothing Then
        mForm.OnMouseDown Button, Shift, CSng(X), CSng(Y)
    Else
        If Not PressTakesFocus(Hit) Then Exit Sub
        mOtherName = Hit.Core.Name
        Hit.OnMouseDown Button, Shift, CSng(X - Hit.Core.PaintLeft), CSng(Y - Hit.Core.PaintTop)
        Emit "mousedown:" & Hit.Core.Name
        If Hit.Core.Dirty Then Repaint
    End If
End Sub

Private Sub ReleaseOther(ByVal X As Long, ByVal Y As Long, ByVal Button As Integer, ByVal Shift As Integer)
    Dim Target As IOxControl
    If Len(mOtherName) > 0 Then Set Target = mForm.ControlByName(mOtherName)
    mOtherName = ""
    If Target Is Nothing Then
        mForm.OnMouseUp Button, Shift, CSng(X), CSng(Y)
    Else
        Target.OnMouseUp Button, Shift, CSng(X - Target.Core.PaintLeft), CSng(Y - Target.Core.PaintTop)
        Emit "mouseup:" & Target.Core.Name
        If Target.Core.Dirty Then Repaint
    End If
End Sub

' A press beside an open list closes it.
Private Sub CloseListUnlessHit(ByVal Hit As IOxControl)
    Dim Name As String, Opened As IOxControl
    If mForm.OpenList Is Nothing Then Exit Sub
    If Not Hit Is Nothing Then Name = Hit.Core.Name
    Set Opened = mForm.OpenList
    If Opened.Core.Name <> Name Then mForm.OpenList.CloseDropDown
End Sub

Private Sub ReduceMouseMove(ByVal X As Long, ByVal Y As Long, ByVal Button As Integer, ByVal Shift As Integer)
    Dim Target As IOxControl
    If mBarPress Then
        mForm.DragBar X, Y
        Repaint
        Exit Sub
    End If
    If Len(mCaptureName) = 0 And mFormPress = 0 Then
        If OnFormBar(X, Y) Then
            ResolvePointerTarget Nothing
            If mPointerRepaint Then Repaint
            Exit Sub
        End If
    End If
    If Len(mCaptureName) > 0 Then
        Set Target = mForm.ControlByName(mCaptureName)
    ElseIf mFormPress = 0 Then
        Set Target = HitTest(X, Y)
    End If

    If Target Is Nothing Then
        ResolvePointerTarget Nothing
        If mPointerRepaint Then Repaint
        ' A host tells that the pointer has left with a place outside, which is no move over the form.
        If mFormPress = 0 And (X < 0 Or Y < 0) Then Exit Sub
        mForm.OnMouseMove Button, Shift, CSng(X), CSng(Y)
        Exit Sub
    End If

    ResolvePointerTarget Target
    Target.OnMouseMove Button, Shift, CSng(X - Target.Core.PaintLeft), CSng(Y - Target.Core.PaintTop)
    Emit "mousemove:" & Target.Core.Name
    If Target.Core.Dirty Or mPointerRepaint Then Repaint
End Sub

Private Sub ReduceMouseUp(ByVal X As Long, ByVal Y As Long, ByVal Button As Integer, ByVal Shift As Integer)
    If Button <> OX_BUTTON_LEFT Then
        ReleaseOther X, Y, Button, Shift
        Exit Sub
    End If
    If mBarPress Then
        mBarPress = False
        mForm.ReleaseBar
        Exit Sub
    End If

    If mFormPress > 0 Then
        Dim First As Boolean
        First = (mFormPress = 1)
        mFormPress = 0
        mForm.OnMouseUp Button, Shift, CSng(X), CSng(Y)
        If First And HitTest(X, Y) Is Nothing Then mForm.OnClick
        Exit Sub
    End If

    ' A capture (set on the press) routes the up to the originating control even if the pointer
    ' drifted out; otherwise hit-test where the up landed.
    Dim Target As IOxControl
    If Len(mCaptureName) > 0 Then
        Set Target = mForm.ControlByName(mCaptureName)
    Else
        Set Target = HitTest(X, Y)
    End If
    If Target Is Nothing Then Exit Sub
    ResolvePointerTarget Target

    Target.OnMouseUp Button, Shift, CSng(X - Target.Core.PaintLeft), CSng(Y - Target.Core.PaintTop)
    Emit "mouseup:" & Target.Core.Name

    ' Click fires only when the release lands inside the SAME control that took the capture and
    ' that control fires Click (oracle reduce_mouse_up: gated on the captured target, not the
    ' pressed visual). Decide before clearing capture.
    Dim FireClick As Boolean
    FireClick = (Len(mCaptureName) > 0) And (mCaptureName = Target.Core.Name) _
        And Target.Core.HoldsPoint(X, Y) And Target.SupportsClick
    mCaptureName = ""

    ' MSForms order (oracle-backed calcforms-core reduce_mouse_up): MouseUp -> Click -> release
    ' the pressed visual -> repaint. Click fires before the visual pops up.
    If FireClick Then
        Target.OnClick
        Emit "click:" & Target.Core.Name
    End If
    UpdateAtOnce Target

    ReleasePressed
    Repaint
End Sub

' THE VBA REDUCE for keyboard input, routed to the focused control. Kind is "keydown" |
' "keyup". Returns the ordered effect log. Routes key events, tab navigation, default/cancel
' buttons, accelerators, clipboard shortcuts, and the swallow->character linkage through the
' focused control's IOxControl surface.
Public Function DispatchKey(ByVal Kind As String, ByVal KeyCode As Integer, ByVal Shift As Integer) As String
    Dim PreviousEffects As String
    PreviousEffects = BeginEffectLog()
    OxProfileMark "vba_dispatchkey_start"
    EnsureInteractionIndex
    OxProfileMark "vba_after_interaction_index"
    If Not mForm.Enabled Then Kind = ""
    Select Case Kind
        Case "keydown"
            ReduceKeyDown KeyCode, Shift
        Case "keyup"
            If Len(mFocusName) > 0 Then
                Dim RoutedControl As IOxControl
                Set RoutedControl = mForm.ControlByName(mFocusName)
                RoutedControl.OnKeyUp KeyCode, Shift
                Emit "keyup:" & mFocusName
                If KeyCode = OX_KEY_SPACE Then ReleaseSpace
            Else
                mForm.OnKeyUp KeyCode, Shift
            End If
    End Select
    DispatchKey = EndEffectLog(PreviousEffects)
End Function

' --- A box for a reference (RefEdit) that has the focus ---
' Its name and what RefEdit.PickState says, or "" when another control has the focus.
Public Property Get PickState() As String
    Dim Box As Object
    Set Box = PickBox()
    If Not Box Is Nothing Then PickState = mFocusName & vbTab & Box.PickState
End Property

' What the person pointed at while the box had the focus: its text now, and where the caret stands.
Public Sub TakePick(ByVal Text As String, ByVal Caret As Long)
    Dim Box As Object
    Set Box = PickBox()
    If Box Is Nothing Then Exit Sub
    Box.TakePick Text, Caret
    Repaint
End Sub

Public Sub FoldPick(ByVal Folded As Boolean)
    Dim Box As Object
    Set Box = PickBox()
    If Box Is Nothing Then Exit Sub
    Box.Folded = Folded
    Repaint
End Sub

Private Function PickBox() As Object
    Dim Focused As IOxControl
    If Len(mFocusName) = 0 Then Exit Function
    Set Focused = mForm.ControlByName(mFocusName)
    If Focused.Core.Kind = oxControlOtherField Then Set PickBox = Focused
End Function

' While only the box shows, Enter and Escape bring the form back.
Private Function UnfoldsForm(ByVal KeyCode As Integer, ByVal Shift As Integer) As Boolean
    Dim Box As Object
    If KeyCode <> OX_KEY_ENTER And KeyCode <> OX_KEY_ESCAPE Then Exit Function
    Set Box = PickBox()
    If Box Is Nothing Then Exit Function
    If Not Box.Folded Then Exit Function
    Box.Unfold KeyCode
    Repaint
    mSwallowNextChar = KeyMayProduceCharacter(KeyCode, Shift)
    UnfoldsForm = True
End Function

Private Sub ReduceKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer)
    If UnfoldsForm(KeyCode, Shift) Then Exit Sub
    If Len(mFocusName) = 0 Then
        ' No control focused: a Tab moves focus to the first/last control in tab order.
        If IsTabNavigation(KeyCode, Shift) And Len(mFirstTabName) > 0 Then
            FocusFirstTab IsShiftPressed(Shift)
        ElseIf mForm.OnKeyDown(KeyCode, Shift) = 0 Then
            mSwallowNextChar = KeyMayProduceCharacter(KeyCode, Shift)
        End If
        Exit Sub
    End If

    Dim Focused As IOxControl
    Set Focused = mForm.ControlByName(mFocusName)

    ' The focused control gets first refusal on Space/Enter: a CheckBox toggles (Change/Click)
    ' BEFORE the KeyDown event -- value-first, the oracle keyboard order. If it self-activates,
    ' raise KeyDown afterwards and stop (no default-button / navigation handling).
    If Focused.TryKeyboardActivate(KeyCode, Shift, Len(DefaultButtonName()) > 0) Then
        Emit "activate:" & mFocusName
        UpdateAtOnce Focused
        Focused.OnKeyDown KeyCode, Shift
        Emit "keydown:" & mFocusName
        If Focused.Core.Dirty Then Repaint
        Exit Sub
    End If

    Dim Post As Integer
    Post = Focused.OnKeyDown(KeyCode, Shift)
    Emit "keydown:" & mFocusName
    UpdateAtOnce Focused
    OxProfileMark "vba_after_keydown"
    If Focused.Core.TakeTookKey() Then
        mSwallowNextChar = False
        If Focused.Core.Dirty Then Repaint
        Exit Sub
    End If

    ' Swallow linkage: a KeyDown handler that zeroed the key code suppresses the character that
    ' would otherwise follow (consumed by the next DispatchChar). A swallowed key also performs
    ' no navigation/activation.
    mSwallowNextChar = (Post = 0) And KeyMayProduceCharacter(KeyCode, Shift)
    If Post = 0 Then Exit Sub

    ' After the KeyDown fired (oracle order KeyDown -> [validation/activation]): Tab navigation,
    ' Alt+accelerator, Enter -> default button, Escape -> cancel button.
    If IsTabNavigation(KeyCode, Shift) Then
        Dim NextName As String
        NextName = TabTarget(mFocusName, IsShiftPressed(Shift))
        If Len(NextName) > 0 Then MoveTabFocus NextName
    ElseIf (Shift And OX_SHIFT_CTRL) <> 0 Then
        HandleClipboardShortcut Focused, KeyCode, Shift
    ElseIf (Shift And OX_SHIFT_ALT) <> 0 Then
        ActivateAccelerator KeyCode
    ElseIf KeyCode = OX_KEY_SPACE And Shift = 0 And Focused.Core.Kind = oxControlCommandButton Then
        mSpaceName = mFocusName
        Focused.Core.Pressed = True
    ElseIf KeyCode = OX_KEY_ENTER And Shift = 0 Then
        ActivateDefaultButton
    ElseIf KeyCode = OX_KEY_ESCAPE And Shift = 0 Then
        ActivateCancelButton
    End If

    If Focused.Core.Dirty Then Repaint
End Sub

Private Sub HandleClipboardShortcut(ByVal Focused As IOxControl, ByVal KeyCode As Integer, ByVal Shift As Integer)
    Select Case KeyCode
        Case OX_KEY_C
            Dim Copied As String
            Copied = Focused.OnCopy()
            If Len(Copied) > 0 Then
                mClipboardText = Copied
                mCopied = Copied
                Emit "copy:" & mFocusName
            End If
        Case OX_KEY_X
            Dim CutText As String
            CutText = Focused.OnCut()
            If Len(CutText) > 0 Then
                mClipboardText = CutText
                mCopied = CutText
                Emit "cut:" & mFocusName
            End If
        Case OX_KEY_V
            ' Ctrl+V: paste the host clipboard text into the focused control
            ' (BeforeDropOrPaste -> Change), AFTER the V KeyDown fired. Empty clipboard is
            ' a no-op. No KeyPress for Ctrl+V.
            If Len(mClipboardText) > 0 Then
                OxProfileMark "vba_before_paste"
                If Focused.OnPaste(mClipboardText, OX_ACTION_PASTE, Shift) Then
                    Emit "paste:" & mFocusName
                End If
                OxProfileMark "vba_after_paste"
            End If
    End Select
End Sub

Private Function IsShiftPressed(ByVal Shift As Integer) As Boolean
    IsShiftPressed = ((Shift And OX_SHIFT_SHIFT) <> 0)
End Function

' Plain Tab and Shift+Tab traverse controls. Ctrl+Tab / Alt+Tab must not be misread as
' Shift+Tab just because the MSForms Shift bitmask is nonzero.
Private Function IsTabNavigation(ByVal KeyCode As Integer, ByVal Shift As Integer) As Boolean
    If KeyCode <> OX_KEY_TAB Then Exit Function
    IsTabNavigation = ((Shift And (OX_SHIFT_CTRL Or OX_SHIFT_ALT)) = 0)
End Function

' Only a swallowed KeyDown that belongs to a printable key suppresses the paired CharacterInput.
' Swallowing Escape/Tab/Delete/arrows must not make the next ordinary typed character disappear.
Private Function KeyMayProduceCharacter(ByVal KeyCode As Integer, ByVal Shift As Integer) As Boolean
    If (Shift And (OX_SHIFT_CTRL Or OX_SHIFT_ALT)) <> 0 Then Exit Function
    KeyMayProduceCharacter = _
        (KeyCode = 32) _
        Or (KeyCode >= 48 And KeyCode <= 57) _
        Or (KeyCode >= 65 And KeyCode <= 90) _
        Or (KeyCode >= 186 And KeyCode <= 192) _
        Or (KeyCode >= 219 And KeyCode <= 222)
End Function

Private Sub EnsureInteractionIndex()
    If Not mInteractionIndexDirty _
        And mIndexedInteractionRevision = mForm.InteractionRevision Then
        If mReconciled <> InteractionNames() Then ReconcileInteractionState
        Exit Sub
    End If

    BuildInteractionIndex
    ReconcileInteractionState
End Sub

Private Sub BuildInteractionIndex()
    Set mTabNames = New Collection
    mFirstTabName = ""
    mLastTabName = ""
    mClientStops = ""
    mDefaultButtonName = ""
    mCancelButtonName = ""

    Dim I As Long
    ClearAccelerators

    CollectInteractionControls mForm.Controls
    CollectTabControls mForm.Controls, mTabNames

    If mTabNames.Count > 0 Then
        mFirstTabName = mTabNames.Item(1)
        mLastTabName = mTabNames.Item(mTabNames.Count)
    End If

    ' A MultiPage whose selected page holds no tab-stop control is a second stop.
    Dim Token As String
    For I = 1 To mTabNames.Count
        Token = mTabNames.Item(I)
        If IsPageClientToken(Token) Then mClientStops = mClientStops & "|" & TokenName(Token) & "|"
    Next I

    mIndexedInteractionRevision = mForm.InteractionRevision
    mInteractionIndexDirty = False
    mInteractionIndexBuildCount = mInteractionIndexBuildCount + 1
End Sub

Private Sub CollectInteractionControls(ByVal List As Controls)
    Dim I As Long
    Dim Ctl As IOxControl
    For I = 1 To List.Members.Count
        Set Ctl = List.Members.Item(I)
        If Len(mDefaultButtonName) = 0 _
            And Ctl.Core.Visible And Ctl.Core.Enabled And Ctl.IsDefault Then
            mDefaultButtonName = Ctl.Core.Name
        End If
        If Len(mCancelButtonName) = 0 _
            And Ctl.Core.Visible And Ctl.Core.Enabled And Ctl.IsCancel Then
            mCancelButtonName = Ctl.Core.Name
        End If

        If Ctl.Core.Visible And Ctl.Core.Enabled And Ctl.Core.AcceleratorEligible Then
            RegisterAccelerator Ctl
        End If

        If Ctl.HasChildren And Ctl.Core.Visible And Ctl.Core.Enabled Then _
            CollectInteractionControls Ctl.Children
    Next I
End Sub

' TabIndex is local to each container. Sort siblings, then enter each container
' at its own position; a child's index must not reorder the parent's siblings.
' LabelName adds that one Label, which is no stop itself, so that a caller can find its place.
Private Sub CollectTabControls( _
        ByVal List As Controls, _
        ByVal TabNames As Collection, _
        Optional ByVal LabelName As String = "")
    Dim Sorted As New Collection
    Dim I As Long, Ctl As IOxControl
    For I = 1 To List.Members.Count
        Set Ctl = List.Members.Item(I)
        If Ctl.Core.Visible And Ctl.Core.Enabled Then
            If Participates(Ctl) Or Ctl.HasChildren Or Ctl.Core.Name = LabelName Then
                AddSortedTabParticipant Sorted, Ctl
            End If
        End If
    Next I
    Dim Before As Long
    For I = 1 To Sorted.Count
        Set Ctl = Sorted.Item(I)
        Before = TabNames.Count
        If Participates(Ctl) Or Ctl.Core.Name = LabelName Then TabNames.Add Ctl.Core.Name
        If Ctl.HasChildren Then CollectTabControls Ctl.Children, TabNames, LabelName
        ' Header stop, then the selected page's tab-stop controls; a page with none gives one
        ' page-client stop (native round 13, .133).
        If Ctl.Core.Kind = oxControlMultiPage And Participates(Ctl) And TabNames.Count = Before + 1 Then
            TabNames.Add Ctl.Core.Name & TAB_PAGE_CLIENT
        End If
    Next I
End Sub

Private Function IsPageClientToken(ByVal Token As String) As Boolean
    IsPageClientToken = (Len(Token) > Len(TAB_PAGE_CLIENT)) And (Right(Token, Len(TAB_PAGE_CLIENT)) = TAB_PAGE_CLIENT)
End Function

Private Function TokenName(ByVal Token As String) As String
    If IsPageClientToken(Token) Then
        TokenName = Left(Token, Len(Token) - Len(TAB_PAGE_CLIENT))
    Else
        TokenName = Token
    End If
End Function

' Keep transient interaction owners coherent after object-model mutations. Exact MSForms event
' ordering for hide/disable/remove while focused is an oracle lane; this representative seam
' guarantees stale names do not keep receiving keyboard, capture, hover, or pressed state.
Private Sub ReconcileInteractionState()
    CheckInteractionNames
    mReconciled = InteractionNames()
End Sub

Private Function InteractionNames() As String
    InteractionNames = mFocusName & vbTab & mFocusClient & vbTab & mCaptureName & vbTab & mPressedName & _
        vbTab & mHoverName & vbTab & mCursorTargetName
End Function

Private Sub CheckInteractionNames()
    If Len(mFocusName) > 0 Then
        If Not CanHoldFocus(mFocusName) Then
            mFocusName = ""
            mSwallowNextChar = False
        End If
    End If
    If mFocusClient Then
        If Len(mFocusName) = 0 Then
            mFocusClient = False
        ElseIf InStr(mClientStops, "|" & mFocusName & "|") = 0 Then
            SetFocusPart False
        End If
    End If

    If Len(mCaptureName) > 0 Then
        If Not CanReceivePointer(mCaptureName) Then mCaptureName = ""
    End If

    If Len(mPressedName) > 0 Then
        If Not CanReceivePointer(mPressedName) Then ClearPressedVisual
    End If

    If Len(mHoverName) > 0 Then
        If Not CanReceivePointer(mHoverName) Then ResolvePointerTarget Nothing
    ElseIf Len(mCursorTargetName) > 0 Then
        If Not CanReceivePointer(mCursorTargetName) Then ResolvePointerTarget Nothing
    End If
End Sub

Private Function CanReceivePointer(ByVal Name As String) As Boolean
    Dim Control As IOxControl
    Dim EffectiveVisible As Boolean
    Dim EffectiveEnabled As Boolean
    If Not EffectiveControlState(Name, Control, EffectiveVisible, EffectiveEnabled) Then Exit Function
    CanReceivePointer = EffectiveVisible And EffectiveEnabled
End Function

Private Function CanHoldFocus(ByVal Name As String) As Boolean
    Dim Control As IOxControl
    Dim EffectiveVisible As Boolean
    Dim EffectiveEnabled As Boolean
    If Not EffectiveControlState(Name, Control, EffectiveVisible, EffectiveEnabled) Then Exit Function
    CanHoldFocus = Control.Core.Focusable And EffectiveVisible And EffectiveEnabled
End Function

Private Function EffectiveControlState( _
        ByVal Name As String, _
        ByRef Found As IOxControl, _
        ByRef EffectiveVisible As Boolean, _
        ByRef EffectiveEnabled As Boolean) As Boolean
    EffectiveControlState = EffectiveControlStateIn( _
        mForm.Controls, Name, True, True, Found, EffectiveVisible, EffectiveEnabled)
End Function

Private Function EffectiveControlStateIn( _
        ByVal List As Controls, _
        ByVal Name As String, _
        ByVal ParentVisible As Boolean, _
        ByVal ParentEnabled As Boolean, _
        ByRef Found As IOxControl, _
        ByRef EffectiveVisible As Boolean, _
        ByRef EffectiveEnabled As Boolean) As Boolean
    Dim I As Long
    Dim Control As IOxControl
    For I = 1 To List.Members.Count
        Set Control = List.Members.Item(I)
        Dim ChildVisible As Boolean
        Dim ChildEnabled As Boolean
        ChildVisible = ParentVisible And Control.Core.Visible
        ChildEnabled = ParentEnabled And Control.Core.Enabled
        If Control.Core.Name = Name Then
            Set Found = Control
            EffectiveVisible = ChildVisible
            EffectiveEnabled = ChildEnabled
            EffectiveControlStateIn = True
            Exit Function
        End If
        If Control.HasChildren Then
            If EffectiveControlStateIn( _
                    Control.Children, Name, ChildVisible, ChildEnabled, _
                    Found, EffectiveVisible, EffectiveEnabled) Then
                EffectiveControlStateIn = True
                Exit Function
            End If
        End If
    Next I
End Function

Private Sub ClearPressedVisual()
    If Len(mPressedName) = 0 Then Exit Sub
    If mForm.HasControl(mPressedName) Then
        Dim RoutedControl As IOxControl
        Set RoutedControl = mForm.ControlByName(mPressedName)
        RoutedControl.Core.Pressed = False
    End If
    mPressedName = ""
End Sub

' Controls are mostly added in the order of their tab index, so the place is looked for from the end.
Private Sub AddSortedTabParticipant(ByVal Sorted As Collection, ByVal Added As IOxControl)
    Dim Pos As Long, Other As IOxControl
    For Pos = Sorted.Count To 1 Step -1
        Set Other = Sorted.Item(Pos)
        If Other.Core.TabIndex <= Added.Core.TabIndex Then
            Sorted.Add Added, , , Pos
            Exit Sub
        End If
    Next Pos
    If Sorted.Count = 0 Then Sorted.Add Added Else Sorted.Add Added, , 1
End Sub

Private Function TabNeighbor( _
        ByVal Names As Collection, ByVal CurrentName As String, ByVal Shift As Boolean) As String
    If Names.Count <= 1 Then Exit Function

    Dim Pos As Long
    Pos = TabPosition(Names, CurrentName)
    If Pos = 0 Then Exit Function

    If Shift Then
        If Pos = 1 Then
            TabNeighbor = Names.Item(Names.Count)
        Else
            TabNeighbor = Names.Item(Pos - 1)
        End If
    Else
        If Pos = Names.Count Then
            TabNeighbor = Names.Item(1)
        Else
            TabNeighbor = Names.Item(Pos + 1)
        End If
    End If
End Function

Private Function TabPosition(ByVal Names As Collection, ByVal CurrentName As String) As Long
    Dim I As Long
    For I = 1 To Names.Count
        If Names.Item(I) = CurrentName Then
            TabPosition = I
            Exit Function
        End If
    Next I
End Function

Private Sub RegisterAccelerator(ByVal Ctl As IOxControl)
    Dim Accel As String
    Accel = Ctl.AcceleratorKey
    If Len(Accel) = 0 Then Exit Sub

    Dim Slot As Long
    Slot = AcceleratorSlot(Asc(UCase$(Left$(Accel, 1))))
    If Slot < 0 Then Exit Sub

    ' First enabled/visible control in declaration order wins for duplicate mnemonics.
    If Len(AcceleratorName(Slot)) = 0 Then SetAcceleratorName Slot, Ctl.Core.Name
End Sub

Private Function AcceleratorSlot(ByVal KeyCode As Integer) As Long
    Dim Code As Long
    Code = KeyCode
    If Code >= 97 And Code <= 122 Then Code = Code - 32

    If Code < 65 Or Code > 90 Then
        AcceleratorSlot = -1
    Else
        AcceleratorSlot = Code - 65
    End If
End Function

Private Sub ClearAccelerators()
    mAccelA = ""
    mAccelB = ""
    mAccelC = ""
    mAccelD = ""
    mAccelE = ""
    mAccelF = ""
    mAccelG = ""
    mAccelH = ""
    mAccelI = ""
    mAccelJ = ""
    mAccelK = ""
    mAccelL = ""
    mAccelM = ""
    mAccelN = ""
    mAccelO = ""
    mAccelP = ""
    mAccelQ = ""
    mAccelR = ""
    mAccelS = ""
    mAccelT = ""
    mAccelU = ""
    mAccelV = ""
    mAccelW = ""
    mAccelX = ""
    mAccelY = ""
    mAccelZ = ""
End Sub

Private Function AcceleratorName(ByVal Slot As Long) As String
    Select Case Slot
        Case 0
            AcceleratorName = mAccelA
        Case 1
            AcceleratorName = mAccelB
        Case 2
            AcceleratorName = mAccelC
        Case 3
            AcceleratorName = mAccelD
        Case 4
            AcceleratorName = mAccelE
        Case 5
            AcceleratorName = mAccelF
        Case 6
            AcceleratorName = mAccelG
        Case 7
            AcceleratorName = mAccelH
        Case 8
            AcceleratorName = mAccelI
        Case 9
            AcceleratorName = mAccelJ
        Case 10
            AcceleratorName = mAccelK
        Case 11
            AcceleratorName = mAccelL
        Case 12
            AcceleratorName = mAccelM
        Case 13
            AcceleratorName = mAccelN
        Case 14
            AcceleratorName = mAccelO
        Case 15
            AcceleratorName = mAccelP
        Case 16
            AcceleratorName = mAccelQ
        Case 17
            AcceleratorName = mAccelR
        Case 18
            AcceleratorName = mAccelS
        Case 19
            AcceleratorName = mAccelT
        Case 20
            AcceleratorName = mAccelU
        Case 21
            AcceleratorName = mAccelV
        Case 22
            AcceleratorName = mAccelW
        Case 23
            AcceleratorName = mAccelX
        Case 24
            AcceleratorName = mAccelY
        Case 25
            AcceleratorName = mAccelZ
    End Select
End Function

Private Sub SetAcceleratorName(ByVal Slot As Long, ByVal Name As String)
    Select Case Slot
        Case 0
            mAccelA = Name
        Case 1
            mAccelB = Name
        Case 2
            mAccelC = Name
        Case 3
            mAccelD = Name
        Case 4
            mAccelE = Name
        Case 5
            mAccelF = Name
        Case 6
            mAccelG = Name
        Case 7
            mAccelH = Name
        Case 8
            mAccelI = Name
        Case 9
            mAccelJ = Name
        Case 10
            mAccelK = Name
        Case 11
            mAccelL = Name
        Case 12
            mAccelM = Name
        Case 13
            mAccelN = Name
        Case 14
            mAccelO = Name
        Case 15
            mAccelP = Name
        Case 16
            mAccelQ = Name
        Case 17
            mAccelR = Name
        Case 18
            mAccelS = Name
        Case 19
            mAccelT = Name
        Case 20
            mAccelU = Name
        Case 21
            mAccelV = Name
        Case 22
            mAccelW = Name
        Case 23
            mAccelX = Name
        Case 24
            mAccelY = Name
        Case 25
            mAccelZ = Name
    End Select
End Sub

Private Sub ResolvePointerTarget(ByVal Control As IOxControl)
    Dim Name As String, Left As IOxControl
    If Not Control Is Nothing Then Name = Control.Core.Name
    If Name <> mHoverName Then
        If Len(mHoverName) > 0 Then Set Left = mForm.ControlByName(mHoverName)
        If Not Left Is Nothing Then
            Left.Core.PointerInside = False
            mPointerRepaint = Left.Core.TracksPointer
        End If
        If Not Control Is Nothing Then Control.Core.PointerInside = True
    End If
    If Control Is Nothing Then
        mHoverName = ""
        mCursorTargetName = ""
        TakeFormPointer
    Else
        mHoverName = Control.Core.Name
        mCursorTargetName = Control.Core.Name
        mCursorPointer = Control.Core.MousePointer
        Set mCursorIcon = Control.Core.MouseIcon
        If mCursorPointer = 0 Then TakeFormPointer
    End If
End Sub

Private Sub TakeFormPointer()
    mCursorPointer = mForm.MousePointer
    Set mCursorIcon = mForm.MouseIcon
End Sub

' THE VBA REDUCE for a drag-drop text drop, routed to the focused control: BeforeDropOrPaste ->
' (if not vetoed) insert + Change -- the same paste path as Ctrl+V, different origin. Returns the
' ordered effect log.
Public Function DispatchDrop(ByVal Text As String) As String
    Dim PreviousEffects As String
    PreviousEffects = BeginEffectLog()
    EnsureInteractionIndex
    If Len(mFocusName) > 0 And Len(Text) > 0 Then
        Dim RoutedControl As IOxControl
        Set RoutedControl = mForm.ControlByName(mFocusName)
        RoutedControl.OnPaste Text, OX_ACTION_PASTE, 0
        Emit "drop:" & mFocusName
        Repaint
    End If
    DispatchDrop = EndEffectLog(PreviousEffects)
End Function

' The visible+enabled form default button's name ("" if none).
Private Function DefaultButtonName() As String
    EnsureInteractionIndex
    DefaultButtonName = mDefaultButtonName
End Function

' The visible+enabled form cancel button's name ("" if none).
Private Function CancelButtonName() As String
    EnsureInteractionIndex
    CancelButtonName = mCancelButtonName
End Function

' The space bar clicks the CommandButton with the focus when it is let go, as in Windows.
Private Sub ReleaseSpace()
    Dim Name As String, Held As IOxControl
    Name = mSpaceName
    mSpaceName = ""
    If Len(Name) = 0 Or Name <> mFocusName Then Exit Sub
    Set Held = mForm.ControlByName(Name)
    Held.Core.Pressed = False
    Repaint
    Held.OnClick
    Emit "click:" & Name
End Sub

' A CommandButton with the focus takes Enter itself (MSForms, CommandButton's Click event).
' Enter on another control that did not consume it activates the default button: move focus to it
' (validation runs on the loser) then fire its Click. A validation veto absorbs the activation.
Private Sub ActivateDefaultButton()
    Dim Name As String
    Name = DefaultButtonName()
    Dim Focused As IOxControl
    If Len(mFocusName) > 0 Then
        Set Focused = mForm.ControlByName(mFocusName)
        If Focused.Core.Kind = oxControlCommandButton Then Name = mFocusName
    End If
    If Len(Name) = 0 Then Exit Sub
    If Name <> mFocusName Then
        If Not TransferFocusTo(Name) Then Exit Sub
    End If
    Dim RoutedControl As IOxControl
    Set RoutedControl = mForm.ControlByName(Name)
    RoutedControl.OnClick
    Emit "click:" & Name
End Sub

' Escape leaves the edited control, enters Cancel, then clicks. TextBox has
' already restored its pending edit; an Exit veto prevents the transfer/click.
Private Sub ActivateCancelButton()
    Dim Name As String
    Name = CancelButtonName()
    If Len(Name) = 0 Then Exit Sub
    If Name <> mFocusName Then
        If Not TransferFocusTo(Name) Then Exit Sub
    End If
    Dim RoutedControl As IOxControl
    Set RoutedControl = mForm.ControlByName(Name)
    RoutedControl.OnClick
    Emit "click:" & Name
End Sub

' Alt+letter focuses then clicks the CommandButton whose caption mnemonic matches.
Private Sub ActivateAccelerator(ByVal KeyCode As Integer)
    EnsureInteractionIndex

    Dim Slot As Long
    Slot = AcceleratorSlot(KeyCode)
    If Slot < 0 Then Exit Sub

    Dim Name As String
    Name = AcceleratorName(Slot)
    If Len(Name) = 0 Then Exit Sub

    Dim RoutedControl As IOxControl
    Set RoutedControl = mForm.ControlByName(Name)
    ' A Label cannot hold the focus: its key goes to the next control in the tab order.
    If RoutedControl.Core.Kind = oxControlLabel Then
        Name = TabTargetAfterLabel(Name)
        If Len(Name) > 0 Then MoveTabFocus Name
        Exit Sub
    End If

    If Name <> mFocusName Then
        If Not TransferFocusTo(Name) Then Exit Sub
    End If
    RoutedControl.OnClick
    Emit "click:" & Name
    UpdateAtOnce RoutedControl
End Sub

' THE VBA REDUCE for character input, routed to the focused control: it raises KeyPress and (a
' TextBox) inserts the text + raises Change. A character whose KeyDown was swallowed is dropped
' (no KeyPress, no Change), matching the oracle swallow linkage. Returns the ordered effect log.
Public Function DispatchChar(ByVal Text As String) As String
    Dim PreviousEffects As String
    PreviousEffects = BeginEffectLog()
    EnsureInteractionIndex
    If Not mForm.Enabled Then
        DispatchChar = EndEffectLog(PreviousEffects)
        Exit Function
    End If
    If mSwallowNextChar Then
        mSwallowNextChar = False
        Emit "char-swallowed"
        DispatchChar = EndEffectLog(PreviousEffects)
        Exit Function
    End If
    If Len(mFocusName) > 0 Then
        Dim RoutedControl As IOxControl
        Set RoutedControl = mForm.ControlByName(mFocusName)
        RoutedControl.OnCharacterInput Text
        Emit "char:" & mFocusName
        Repaint
    ElseIf Len(Text) > 0 Then
        mForm.OnKeyPress AscW(Left$(Text, 1))
    End If
    DispatchChar = EndEffectLog(PreviousEffects)
End Function

' Whether a control takes part in Tab navigation: focusable, a tab stop, visible and enabled
' (ports calcforms-core participates_in_tab_order).
Private Function Participates(ByVal Control As IOxControl) As Boolean
    Dim C As OxControlCore
    Set C = Control.Core
    Participates = C.Focusable And C.TabStop And C.Visible And C.Enabled
End Function

' Initial Show compares siblings before entering a container. A child's local
' TabIndex=0 cannot precede an earlier eligible control on the parent form.
Private Function FirstShowTargetIn(ByVal List As Controls) As String
    Dim I As Long, BestKey As Long, Key As Long
    Dim Control As IOxControl, Candidate As String
    BestKey = 2147483647
    For I = 1 To List.Members.Count
        Set Control = List.Members.Item(I)
        If Control.Core.Visible And Control.Core.Enabled Then
            Candidate = ""
            If Control.HasChildren Then Candidate = FirstShowTargetIn(Control.Children)
            If Len(Candidate) = 0 And Participates(Control) Then Candidate = Control.Core.Name
            If Len(Candidate) > 0 Then
                Key = Control.Core.TabIndex
                If Key < BestKey Then
                    BestKey = Key
                    FirstShowTargetIn = Candidate
                End If
            End If
        End If
    Next I
End Function

' The next (or, with Shift, previous) participating control in tab order after CurrentName,
' wrapping around. Returns "" if there is no other participating control.
Private Function TabTarget(ByVal CurrentName As String, ByVal Shift As Boolean) As String
    EnsureInteractionIndex
    Dim Token As String
    Token = CurrentName
    If mFocusClient And CurrentName = mFocusName Then
        If InStr(mClientStops, "|" & CurrentName & "|") > 0 Then Token = CurrentName & TAB_PAGE_CLIENT
    End If
    TabTarget = TabNeighbor(mTabNames, Token, Shift)
End Function

' The stop that follows a Label in the tab order, or "" when the form has none.
Private Function TabTargetAfterLabel(ByVal LabelName As String) As String
    Dim Names As Collection
    Set Names = New Collection
    CollectTabControls mForm.Controls, Names, LabelName
    If Names.Count > 1 Then TabTargetAfterLabel = TabNeighbor(Names, LabelName, False)
End Function

' Move focus to a tab-list token: a control name, or a MultiPage name with TAB_PAGE_CLIENT. Moving
' between a MultiPage's header and its page client keeps the same control focused (no Exit or
' Enter; the native event order for that step was not measurable, .124).
Private Sub MoveTabFocus(ByVal Token As String)
    Dim Name As String, Client As Boolean
    Name = TokenName(Token)
    Client = IsPageClientToken(Token)
    If Name = mFocusName Then
        SetFocusPart Client
    ElseIf TransferFocusTo(Name) Then
        SetFocusPart Client
        EnterField mForm.ControlByName(Name)
    End If
End Sub

' The Tab key selects the text of the box that it enters (EnterFieldBehavior).
Private Sub EnterField(ByVal Entered As IOxControl)
    Dim Box As TextBox, Combo As ComboBox, Other As Object
    Select Case Entered.Core.Kind
        Case oxControlTextBox
            Set Box = Entered
            Box.EnteredByTab
        Case oxControlComboBox
            Set Combo = Entered
            Combo.EnteredByTab
        Case oxControlOtherField
            Set Other = Entered
            Other.EnteredByTab
    End Select
End Sub

Private Sub SetFocusPart(ByVal Client As Boolean)
    mFocusClient = Client
    If Len(mFocusName) = 0 Then Exit Sub
    Dim Focused As IOxControl
    Set Focused = mForm.ControlByName(mFocusName)
    If Focused.Core.Kind = oxControlMultiPage Then
        Dim Pages As MultiPage
        Set Pages = Focused
        Pages.SetClientFocus Client
    End If
End Sub

' Focus the first (or, with Shift, last) participating control when nothing is focused yet.
Private Sub FocusFirstTab(ByVal Shift As Boolean)
    EnsureInteractionIndex
    If Shift Then
        If Len(mLastTabName) > 0 Then MoveTabFocus mLastTabName
    Else
        If Len(mFirstTabName) > 0 Then MoveTabFocus mFirstTabName
    End If
End Sub

' Transfer focus to NewName with the events that Excel 16.0.20625 raises (DNA Calc dc-3ir9d, f5-events):
'
' - Leaving a changed control asks its BeforeUpdate, then raises AfterUpdate, then asks Exit. A
'   Cancel in BeforeUpdate or Exit keeps the focus: the result is then False.
' - Leaving a Frame or MultiPage raises the container's Exit, not its inner control's. That control
'   stays the container's active one, its update comes after the move, and it exits when the focus
'   next comes into the container elsewhere.
' - Entering raises Enter on each container on the way in, then on the control.
Private Function TransferFocusTo(ByVal NewName As String, Optional ByVal Scrolls As Boolean = True) As Boolean
    Dim OldPath As Collection, NewPath As Collection
    Dim Common As Long, I As Long
    Dim Control As IOxControl, Losing As IOxControl, UpdateLater As Boolean
    Set OldPath = FocusPath(mFocusName)
    Set NewPath = FocusPath(NewName)
    Do While Common < OldPath.Count And Common < NewPath.Count
        If Not OldPath.Item(Common + 1) Is NewPath.Item(Common + 1) Then Exit Do
        Common = Common + 1
    Loop

    If OldPath.Count > Common Then
        Set Losing = OldPath.Item(OldPath.Count)
        Set Control = OldPath.Item(Common + 1)
        If Control Is Losing Then
            If Not UpdateControl(Losing) Then Exit Function
        Else
            UpdateLater = NeedsUpdate(Losing)
        End If
        If ExitControl(Control) Then Exit Function
        If Not Control Is Losing Then Losing.Core.FocusShown = False
    End If

    If Len(mSpaceName) > 0 Then
        Set Control = mForm.ControlByName(mSpaceName)
        If Not Control Is Nothing Then Control.Core.Pressed = False
        mSpaceName = ""
    End If
    mFocusName = NewName
    mFocusClient = False
    If Scrolls And NewPath.Count > 0 Then
        Set Control = NewPath.Item(NewPath.Count)
        Control.Core.ShowInContainers
    End If
    If Common = NewPath.Count And Common > 0 Then SetFocusPart False
    For I = Common + 1 To NewPath.Count
        Set Control = NewPath.Item(I)
        Control.Core.FocusShown = True
        Control.OnEnter
        Emit "enter:" & Control.Core.Name
        ' Code changed it since the focus was last here.
        If I = NewPath.Count And mShown And Control.Core.Changed Then UpdateControl Control
        If I < NewPath.Count Then ExitActiveChild Control, NewPath.Item(I + 1)
    Next I
    For I = 1 To NewPath.Count - 1
        Set Control = NewPath.Item(I)
        Set Losing = NewPath.Item(I + 1)
        Control.Core.ActiveChild = Losing.Core.Name
        ShowClientFocus Control
    Next I
    If UpdateLater Then
        Set Losing = OldPath.Item(OldPath.Count)
        UpdateControl Losing
    End If
    TransferFocusTo = True
End Function

' The form closes: the focused control's change is written (the close box does, Unload does not),
' and then the active control of the form and of each container exits. Nothing can veto that now.
Public Sub CloseFocus(ByVal WriteChange As Boolean)
    Dim Path As Collection, Active As IOxControl
    Set Path = FocusPath(mFocusName)
    If Path.Count > 0 Then
        If WriteChange Then UpdateControl Path.Item(Path.Count)
        Set Active = Path.Item(1)
        If Not Active.HasChildren Then ExitControl Active
    End If
    ExitActiveChildren mForm.Controls
    mFocusName = ""
End Sub

Private Sub ExitActiveChildren(ByVal List As Controls)
    Dim I As Long, Control As IOxControl
    For I = 1 To List.Members.Count
        Set Control = List.Members.Item(I)
        If Control.HasChildren Then
            ExitActiveChild Control, Control
            Control.Core.ActiveChild = ""
            ExitActiveChildren Control.Children
        End If
    Next I
End Sub

' The Frames and MultiPages around the named control, outermost first, then the control itself.
' Empty when there is none.
Private Function FocusPath(ByVal Name As String) As Collection
    Dim Path As Collection
    Set Path = New Collection
    If Len(Name) > 0 Then FindFocusPath mForm.Controls, Name, Path
    Set FocusPath = Path
End Function

Private Function FindFocusPath(ByVal List As Controls, ByVal Name As String, ByVal Path As Collection) As Boolean
    Dim I As Long, Control As IOxControl
    For I = 1 To List.Members.Count
        Set Control = List.Members.Item(I)
        FindFocusPath = (Control.Core.Name = Name)
        If Not FindFocusPath And Control.HasChildren Then
            FindFocusPath = FindFocusPath(Control.Children, Name, Path)
        End If
        If FindFocusPath Then
            If Control.Core.Kind = oxControlPage Then Exit Function
            If Path.Count = 0 Then Path.Add Control Else Path.Add Control, , 1
            Exit Function
        End If
    Next I
End Function

' On a shown form a change by code counts as one by the person (Excel 16.0.20729).
Private Function NeedsUpdate(ByVal Control As IOxControl) As Boolean
    NeedsUpdate = Control.IsDirty
    If mShown And Not NeedsUpdate Then NeedsUpdate = Control.Core.Changed
End Function

' What code set before the form came on the screen counts only for the control that has the focus then.
Private Sub ForgetChanges(ByVal List As Controls, ByVal Focused As String)
    Dim Control As IOxControl
    For Each Control In List.Members
        If Control.Core.Name <> Focused Then Control.Core.Changed = False
        If Control.HasChildren Then ForgetChanges Control.Children, Focused
    Next Control
End Sub

' BeforeUpdate and AfterUpdate of a changed control. False when BeforeUpdate cancelled.
Private Function UpdateControl(ByVal Control As IOxControl) As Boolean
    UpdateControl = True
    If Not NeedsUpdate(Control) Then Exit Function
    Control.Core.UpdateCell
    UpdateControl = Not Control.OnBeforeUpdate()
    Emit "beforeupdate:" & Control.Core.Name
    If Not UpdateControl Then Exit Function
    Control.OnAfterUpdate
    Control.Core.Changed = False
    Emit "afterupdate:" & Control.Core.Name
End Function

' A change by the person to a check control or a list is done with its Click; the other controls
' update when the focus leaves them (Excel 16.0.20625, DNA Calc's frm1 answers).
Private Sub UpdateAtOnce(ByVal Control As IOxControl)
    Select Case Control.Core.Kind
        Case oxControlCheckBox, oxControlOptionButton, oxControlToggleButton, oxControlListBox
            UpdateControl Control
    End Select
End Sub

' True when the Exit handler cancelled.
Private Function ExitControl(ByVal Control As IOxControl) As Boolean
    ExitControl = Control.OnExit()
    Emit "exit:" & Control.Core.Name
End Function

' The focus came back into Container, to Entered: another control that was active there exits now.
Private Sub ExitActiveChild(ByVal Container As IOxControl, ByVal Entered As IOxControl)
    Dim Active As IOxControl
    If Len(Container.Core.ActiveChild) = 0 Then Exit Sub
    If Container.Core.ActiveChild = Entered.Core.Name Then Exit Sub
    Set Active = mForm.ControlByName(Container.Core.ActiveChild)
    If Active Is Nothing Then Exit Sub
    If Active.HasChildren Then Exit Sub
    ExitControl Active
End Sub

' With the focus inside a page, the MultiPage's tabs show no focus line.
Private Sub ShowClientFocus(ByVal Control As IOxControl)
    If Control.Core.Kind <> oxControlMultiPage Then Exit Sub
    Dim Pages As MultiPage
    Set Pages = Control
    Pages.SetClientFocus True
End Sub

' Pure-geometry hit-test over the form's controls (ports calcforms-core hit_test_control_tree):
' the visible+enabled control whose half-open bounds contain the point, highest z-order then
' last-added winning. Returns Nothing on a miss.
Private Function HitTest(ByVal X As Long, ByVal Y As Long) As IOxControl
    If Not mForm.OpenList Is Nothing Then
        If mForm.OpenList.ListHolds(X, Y) Then
            Set HitTest = mForm.OpenList
            Exit Function
        End If
    End If
    Set HitTest = HitTestControls(mForm.Controls, X, Y)
End Function

Private Function HitTestControls(ByVal List As Controls, ByVal X As Long, ByVal Y As Long) As IOxControl
    Dim Best As IOxControl, BestZ As Long
    Dim Control As IOxControl
    For Each Control In List.Members
        If Control.Core.HoldsPoint(X, Y) Then
            ' >= keeps the later control on a z tie (last-added wins, matching the kernel).
            If Best Is Nothing Or Control.Core.ZOrder >= BestZ Then
                Set Best = Control
                BestZ = Control.Core.ZOrder
            End If
        End If
    Next Control
    If Best Is Nothing Then Exit Function
    If Best.HasChildren And Best.Core.ContainsChildHitPoint(X, Y) Then
        Set HitTestControls = HitTestControls(Best.Children, X, Y)
    End If
    If HitTestControls Is Nothing Then Set HitTestControls = Best
End Function

' Clear the armed pressed visual (if any) and log the release.
Private Sub ReleasePressed()
    If Len(mPressedName) = 0 Then Exit Sub
    Dim Ctl As IOxControl
    Set Ctl = mForm.ControlByName(mPressedName)
    Ctl.Core.Pressed = False
    Emit "release:" & mPressedName
    mPressedName = ""
End Sub

' Re-render the form across the CalcForms.Surface boundary (the reducer's RequestRepaint
' effect). The form self-renders the invalidated controls incrementally.
Private Sub Repaint()
    mPointerRepaint = False
    OxProfileMark "vba_before_repaint"
    mForm.Render mDpiX, mDpiY
    OxProfileMark "vba_after_repaint"
    Emit "repaint"
End Sub

Private Sub Emit(ByVal Effect As String)
    If Len(mEffects) > 0 Then mEffects = mEffects & "|"
    mEffects = mEffects & Effect
End Sub

Private Function BeginEffectLog() As String
    BeginEffectLog = mEffects
    mEffects = ""
End Function

Private Function EndEffectLog(ByVal PreviousEffects As String) As String
    EndEffectLog = mEffects
    mEffects = PreviousEffects
End Function
