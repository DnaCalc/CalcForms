Option Explicit
Implements IOxControl

' A button of a ribbon or a toolbar: a picture with its caption beside it, or with Large = True below it.
' Arrow gives it a small arrow that opens a menu. The menu itself is the host's: it opens one at
' ArrowClick, and MenuOpen = True keeps the button looking pressed until it is closed.
' A click takes no focus: the keys stay where the person was typing.

Public Enum exRibbonArrow
    exRibbonArrowNone = 0
    exRibbonArrowOnly = 1 ' the whole button opens the menu
    exRibbonArrowSplit = 2 ' the arrow opens the menu, the rest is a button of its own
End Enum

Private Enum Zone
    zoneNone = 0
    zoneFace = 1
    zoneArrow = 2
End Enum

Public Event Click()
Public Event ArrowClick()
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event Enter()
Public Event [Exit](ByVal Cancel As ReturnBoolean)

Private Const KEY_ENTER As Integer = 13
Private Const KEY_SPACE As Integer = 32
Private Const KEY_DOWN As Integer = 40
Private Const KEY_F4 As Integer = 115
Private Const LARGE_SIDE As Single = 24 ' of the picture
Private Const SMALL_SIDE As Single = 12
Private Const LARGE_FACE As Single = 31.5 ' the height above the caption, or less where two lines need the room
Private Const LINE_ARROW As Single = 9 ' the arrow after the second line
Private Const ARROW_WIDTH As Single = 11.25
Private Const PAD As Single = 3

Private mCore As OxControlCore
Private mCaption As String
Private mLarge As Boolean
Private mArrow As exRibbonArrow
Private mToggle As Boolean
Private mValue As Boolean
Private mMenuOpen As Boolean
Private mMarkColor As Long
Private mPress As Zone
Private mHot As Zone
Private mFocused As Boolean

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    mCore.TakeFocusOnClick = False
    mCore.TracksPointer = True
    mMarkColor = -1
    LayOutCaption
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' --- What it shows ---
' A large button breaks its caption into two lines, at a line end in it or else near its middle.
Public Property Get Caption() As String
    Caption = mCaption
End Property
Public Property Let Caption(ByVal Value As String)
    If mCaption = Value Then Exit Property
    mCaption = Value
    LayOutCaption
End Property

Public Property Get Large() As Boolean
    Large = mLarge
End Property
Public Property Let Large(ByVal Value As Boolean)
    If mLarge = Value Then Exit Property
    mLarge = Value
    LayOutCaption
End Property

' A picture of any size: it is drawn 24 points wide on a large button and 12 on a small one.
Public Property Get Picture() As Variant
    If Not mCore.Picture Is Nothing Then Set Picture = mCore.Picture
End Property
Public Property Let Picture(ByVal Value As Variant)
    mCore.SetPicture Value
End Property
Public Property Set Picture(ByVal Value As Variant)
    mCore.SetPicture Value
End Property

Public Property Get Arrow() As exRibbonArrow
    Arrow = mArrow
End Property
Public Property Let Arrow(ByVal Value As exRibbonArrow)
    If Value < exRibbonArrowNone Or Value > exRibbonArrowSplit Then
        Err.Raise 380, "CalcFormsExtra", "Could not set the Arrow property. Invalid property value"
    End If
    mArrow = Value
    mCore.MarkDirty
End Property

' A color under the picture, red first (&HRRGGBB), as the font color's button has it; -1 for none.
Public Property Get MarkColor() As Long
    MarkColor = mMarkColor
End Property
Public Property Let MarkColor(ByVal Value As Long)
    If mMarkColor = Value Then Exit Property
    mMarkColor = Value
    mCore.MarkDirty
End Property

' With Toggle a click turns the button on and off; Value says which it is.
Public Property Get Toggle() As Boolean
    Toggle = mToggle
End Property
Public Property Let Toggle(ByVal Value As Boolean)
    mToggle = Value
End Property

Public Property Get Value() As Boolean
    Value = mValue
End Property
Public Property Let Value(ByVal NewValue As Boolean)
    If mValue = NewValue Then Exit Property
    mValue = NewValue
    mCore.MarkDirty
End Property

Public Property Get MenuOpen() As Boolean
    MenuOpen = mMenuOpen
End Property
Public Property Let MenuOpen(ByVal Value As Boolean)
    If mMenuOpen = Value Then Exit Property
    mMenuOpen = Value
    mCore.MarkDirty
End Property

' The width that holds the picture, the caption and the arrow. The caption counts once the form has
' been drawn, which measures it.
Public Property Get BestWidth() As Single
    Dim Second As Single
    If mLarge Then
        BestWidth = mCore.TextPartWidth(0)
        Second = mCore.TextPartWidth(1)
        If mArrow <> exRibbonArrowNone And Second > 0 Then Second = Second + LINE_ARROW
        If Second > BestWidth Then BestWidth = Second
        If BestWidth < LARGE_SIDE Then BestWidth = LARGE_SIDE
    Else
        If Not mCore.Picture Is Nothing Then BestWidth = SMALL_SIDE
        If Len(mCaption) > 0 Then BestWidth = BestWidth + mCore.TextPartWidth(0) + PAD
        If mArrow <> exRibbonArrowNone Then BestWidth = BestWidth + ARROW_WIDTH - PAD
    End If
    BestWidth = BestWidth + PAD * 2
End Property

Private Sub LayOutCaption()
    Dim Parts As Collection, At As Long, Before As Long, Middle As Long
    Set Parts = New Collection
    If mLarge Then
        At = InStr(mCaption, vbLf)
        If At = 0 Then
            Middle = Len(mCaption) \ 2 + 1
            Before = InStrRev(mCaption, " ", Middle)
            At = InStr(Middle, mCaption, " ")
            If At = 0 Then
                At = Before
            ElseIf Before > 0 And Middle - Before <= At - Middle Then
                At = Before
            End If
        End If
        If At > 0 Then
            Parts.Add Left$(mCaption, At - 1)
            Parts.Add Mid$(mCaption, At + 1)
        Else
            Parts.Add mCaption
            Parts.Add ""
        End If
    Else
        Parts.Add Replace(mCaption, vbLf, " ")
        Parts.Add ""
    End If
    mCore.SetTextParts Parts
    mCore.MarkDirty
End Sub

' How far down the caption of a large button begins. Fonts differ in the height of a line: two lines of
' Segoe UI are higher than what LARGE_FACE leaves of a button of 54 points, and lost the feet of their letters.
' A point stays free below them, because a page may draw a line up to a pixel lower.
Private Function FaceHeight() As Single
    FaceHeight = mCore.Height - 2 * mCore.TextPartHeight(0) - 1
    If FaceHeight > LARGE_FACE Then FaceHeight = LARGE_FACE
    If FaceHeight < LARGE_SIDE Then FaceHeight = LARGE_SIDE
End Function

' --- Painting ---
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    PaintFaces Surface, X, Y, W, H
    If mLarge Then PaintLarge Surface, X, Y, W, H Else PaintSmall Surface, X, Y, W, H
    If mFocused And mCore.FocusShown Then Surface.StrokeRect X, Y, W, H, OxThemeFocusAdornerColor(), 255, 1
    Surface.CloseNode
End Sub

Private Sub PaintFaces(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single)
    Dim Hot As Zone, Down As Boolean, Face As Single
    If mCore.PointerInside And mCore.Enabled Then Hot = mHot
    If mArrow <> exRibbonArrowSplit Then
        Down = mMenuOpen Or mValue Or (mPress <> zoneNone And Hot <> zoneNone)
        ExPaintFace Surface, X, Y, W, H, Hot <> zoneNone, Down
    ElseIf mLarge Then
        Face = FaceHeight()
        ExPaintFace Surface, X, Y, W, Face, Hot <> zoneNone, mValue Or (mPress = zoneFace And Hot = zoneFace)
        ExPaintFace Surface, X, Y + Face, W, H - Face, Hot <> zoneNone, mMenuOpen
    Else
        ExPaintFace Surface, X, Y, W - ARROW_WIDTH, H, Hot <> zoneNone, mValue Or (mPress = zoneFace And Hot = zoneFace)
        ExPaintFace Surface, X + W - ARROW_WIDTH, Y, ARROW_WIDTH, H, Hot <> zoneNone, mMenuOpen
    End If
End Sub

Private Sub PaintLarge(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single)
    Dim Line As Single, Second As Single, ArrowX As Single, TextY As Single
    Line = mCore.TextPartHeight(0)
    TextY = Y + FaceHeight()
    PaintPicture Surface, X + (W - LARGE_SIDE) / 2, Y + (TextY - Y - LARGE_SIDE) / 2, LARGE_SIDE
    PaintText Surface, 0, X, TextY, W, "center"
    If mArrow = exRibbonArrowNone Then
        PaintText Surface, 1, X, TextY + Line, W, "center"
        Exit Sub
    End If
    ' The arrow follows the second line, or stands alone there.
    Second = mCore.TextPartWidth(1)
    ArrowX = X + W / 2
    If Second > 0 Then
        ' A little more room than was measured: letters on whole pixels can come out wider.
        PaintText Surface, 1, X + (W - Second - LINE_ARROW) / 2, TextY + Line, Second + 2, "left"
        ArrowX = X + (W + Second) / 2 + 1.5
    End If
    ' In the middle of the small letters, which is below the middle of the line.
    ExPaintArrow Surface, mCore, ArrowX, TextY + Line * 1.62
End Sub

Private Sub PaintSmall(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single)
    Dim Room As Single, TextX As Single
    Room = W
    If mArrow <> exRibbonArrowNone Then
        Room = W - ARROW_WIDTH
        ExPaintArrow Surface, mCore, X + W - ARROW_WIDTH / 2, Y + H / 2
    End If
    TextX = X + PAD
    If Not mCore.Picture Is Nothing Then
        If Len(mCaption) = 0 Then TextX = X + (Room - SMALL_SIDE) / 2
        PaintPicture Surface, TextX, Y + (H - SMALL_SIDE) / 2, SMALL_SIDE
        TextX = TextX + SMALL_SIDE + PAD
        If Len(mCaption) = 0 Then Exit Sub
        PaintText Surface, 0, TextX, Y + (H - mCore.TextPartHeight(0)) / 2, X + Room - TextX, "left"
    Else
        PaintText Surface, 0, TextX, Y + (H - mCore.TextPartHeight(0)) / 2, X + Room - PAD - TextX, "center"
    End If
End Sub

Private Sub PaintPicture(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single, ByVal Side As Single)
    If mCore.Picture Is Nothing Then Exit Sub
    OxPaintPicture Surface, mCore.Picture, X, Y, Side, Side, 3, 2, False
    If mMarkColor >= 0 Then Surface.FillRect X, Y + Side - Side / 4, Side, Side / 4, mMarkColor, 255
    If Not mCore.Enabled Then Surface.FillRect X, Y, Side, Side, OxThemeFaceColor(oxControlLabel, False, True), 150
End Sub

Private Sub PaintText(ByVal Surface As OxSceneBuilder, ByVal Part As Long, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal Align As String)
    If Len(mCore.TextPartRunId(Part)) = 0 Or mCore.TextPartWidth(Part) = 0 Then Exit Sub
    OxThemePaintTextRun mCore, Surface, X, Y, W, mCore.TextPartHeight(Part), mCore.TextPartRunId(Part), Align, False, True, False
End Sub

' --- Input ---
Private Function ZoneAt(ByVal X As Single, ByVal Y As Single) As Zone
    If X < 0 Or Y < 0 Or X >= mCore.Width Or Y >= mCore.Height Then Exit Function
    ZoneAt = zoneFace
    If mArrow = exRibbonArrowOnly Then ZoneAt = zoneArrow
    If mArrow <> exRibbonArrowSplit Then Exit Function
    If mLarge Then
        If Y >= FaceHeight() Then ZoneAt = zoneArrow
    ElseIf X >= mCore.Width - ARROW_WIDTH Then
        ZoneAt = zoneArrow
    End If
End Function

Private Sub SetHot(ByVal Value As Zone)
    If mHot = Value Then Exit Sub
    mHot = Value
    mCore.MarkDirty
End Sub

' A menu opens at the press, a button acts at the release.
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    SetHot ZoneAt(X, Y)
    mPress = mHot
    mCore.MarkDirty
    If mPress = zoneArrow Then RaiseEvent ArrowClick
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    SetHot ZoneAt(X, Y)
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Was As Zone
    If Button <> 1 Then Exit Sub
    Was = mPress
    mPress = zoneNone
    mCore.MarkDirty
    If Was = zoneFace And ZoneAt(X, Y) = zoneFace Then Act
End Sub

Private Sub Act()
    If mToggle Then Value = Not mValue
    RaiseEvent Click
End Sub

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    IOxControl_OnKeyDown = Key.Value
    Select Case Key.Value
        Case KEY_ENTER, KEY_SPACE
            mCore.TookKey = True
            If mArrow = exRibbonArrowOnly Then RaiseEvent ArrowClick Else Act
        Case KEY_DOWN, KEY_F4
            If mArrow <> exRibbonArrowNone Then RaiseEvent ArrowClick
    End Select
End Function

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyUp(Key, Shift)
    IOxControl_OnKeyUp = Key.Value
End Function

Private Sub IOxControl_OnEnter()
    mFocused = True
    mCore.MarkDirty
    RaiseEvent Enter
End Sub

Private Function IOxControl_OnExit() As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent [Exit](Cancel)
    IOxControl_OnExit = Cancel.Value
    If Cancel.Value Then Exit Function
    mFocused = False
    mCore.MarkDirty
End Function

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "button"
    If mToggle Then IOxControl_AccessibilityRole = "togglebutton"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    If mToggle Then IOxControl_AccessibilityValue = CStr(mValue)
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
    IOxControl_AccessibilitySelected = mValue
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "invoke"
    If mToggle Then IOxControl_AccessibilityPatterns = "toggle,value"
End Property

' --- What this control has no use for ---
Private Property Get IOxControl_IsDirty() As Boolean
End Property

Private Sub IOxControl_OnAfterUpdate()
End Sub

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

Public Property Get TabStop() As Boolean
    TabStop = mCore.TabStop
End Property
Public Property Let TabStop(ByVal Value As Boolean)
    mCore.TabStop = Value
End Property
