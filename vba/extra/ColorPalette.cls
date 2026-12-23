Option Explicit
Implements IOxControl
Implements IOxDropDown

' Colors to choose from. The palette fills the control, or with DropDown = True the control is a box
' in the chosen color whose arrow opens the palette over the form.

' The person chose something; Value says what. With More Colors, Value stays as it was and only
' MoreClick is raised.
Public Event Click()
Public Event Change()
Public Event MoreClick()
Public Event DropButtonClick()
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event Enter()
Public Event [Exit](ByVal Cancel As ReturnBoolean)

Private Const KEY_ENTER As Integer = 13
Private Const KEY_ESCAPE As Integer = 27
Private Const KEY_SPACE As Integer = 32
Private Const KEY_LEFT As Integer = 37
Private Const KEY_UP As Integer = 38
Private Const KEY_RIGHT As Integer = 39
Private Const KEY_DOWN As Integer = 40
Private Const KEY_F4 As Integer = 115
Private Const BUTTON_WIDTH As Single = 14.5

Private mCore As OxControlCore
Private mView As OxPaletteView
Private mColors As String
Private mColumns As Long
Private mAutomatic As String
Private mNoColor As String
Private mMore As String
Private mAutomaticColor As Long
Private mValue As Long
Private mHot As Long
Private mDropDown As Boolean
Private mOpen As Boolean
Private mListTop As Single ' the open palette's place from the control's top
Private mListLeft As Single
Private mFocused As Boolean
Private mDirty As Boolean

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    Set mView = New OxPaletteView
    mColumns = 10
    mValue = exPaletteNothing
    mHot = exPaletteNothing
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' --- What the palette shows ---
' A section to a line: its head and its colors, separated by tabs. "FFFFFF White" is a color with its name.
Public Property Get Colors() As String
    Colors = mColors
End Property
Public Property Let Colors(ByVal Value As String)
    mView.Read Value
    mColors = Value
    If mValue >= mView.Count Then mValue = exPaletteNothing
    mCore.MarkDirty
End Property

Public Property Get Columns() As Long
    Columns = mColumns
End Property
Public Property Let Columns(ByVal Value As Long)
    If Value < 1 Then Err.Raise 380, "CalcFormsExtra", "Could not set the Columns property. Invalid property value"
    mColumns = Value
    mCore.MarkDirty
End Property

' The rows without a color of their own; an empty caption leaves the row out.
Public Property Get AutomaticCaption() As String
    AutomaticCaption = mAutomatic
End Property
Public Property Let AutomaticCaption(ByVal Value As String)
    mAutomatic = Value
    mCore.MarkDirty
End Property

Public Property Get NoColorCaption() As String
    NoColorCaption = mNoColor
End Property
Public Property Let NoColorCaption(ByVal Value As String)
    mNoColor = Value
    mCore.MarkDirty
End Property

Public Property Get MoreCaption() As String
    MoreCaption = mMore
End Property
Public Property Let MoreCaption(ByVal Value As String)
    mMore = Value
    mCore.MarkDirty
End Property

' The color that Automatic stands for, red first (&HRRGGBB).
Public Property Get AutomaticColor() As Long
    AutomaticColor = mAutomaticColor
End Property
Public Property Let AutomaticColor(ByVal Value As Long)
    mAutomaticColor = Value
    mCore.MarkDirty
End Property

Public Property Get DropDown() As Boolean
    DropDown = mDropDown
End Property
Public Property Let DropDown(ByVal Value As Boolean)
    If Not Value Then SetOpen False
    mDropDown = Value
    mCore.MarkDirty
End Property

' The size that shows the whole palette. A drop-down one opens at this size.
Public Property Get PaletteWidth() As Single
    Dim Ignored As Collection
    Set Ignored = mView.LayOut(mColumns, mAutomatic, mNoColor, mMore)
    PaletteWidth = mView.Width
End Property

Public Property Get PaletteHeight() As Single
    Dim Ignored As Collection
    Set Ignored = mView.LayOut(mColumns, mAutomatic, mNoColor, mMore)
    PaletteHeight = mView.Height
End Property

' --- What is chosen ---
' The color's place among all colors, from 0, or a value of exPalettePart.
Public Property Get Value() As Long
    Value = mValue
End Property
Public Property Let Value(ByVal NewValue As Long)
    If NewValue >= mView.Count Or NewValue < exPaletteNoColor Then
        Err.Raise 380, "CalcFormsExtra", "Could not set the Value property. Invalid property value"
    End If
    If mValue = NewValue Then Exit Property
    mValue = NewValue
    mCore.MarkDirty
    RaiseEvent Change
End Property

' The chosen color, red first: -1 without one.
Public Property Get Color() As Long
    Color = -1
    If mValue >= 0 Then Color = mView.ColorOf(mValue)
    If mValue = exPaletteAutomatic Then Color = mAutomaticColor
End Property

Public Property Get Text() As String
    Text = TextOf(mValue)
End Property

Private Function TextOf(ByVal Id As Long) As String
    If Id >= 0 Then TextOf = mView.NameOf(Id)
    If Id = exPaletteAutomatic Then TextOf = mAutomatic
    If Id = exPaletteNoColor Then TextOf = mNoColor
    If Id = exPaletteMore Then TextOf = mMore
End Function

Private Sub Choose(ByVal Id As Long)
    If Id = exPaletteNothing Or mCore.Locked Then Exit Sub
    If Id = exPaletteMore Then
        RaiseEvent MoreClick
        Exit Sub
    End If
    If mValue <> Id Then
        mDirty = True
        Value = Id
    End If
    RaiseEvent Click
End Sub

' --- The open palette ---
Public Property Get DropDownOpen() As Boolean
    DropDownOpen = mOpen
End Property

Public Sub CloseDropDown()
    SetOpen False
End Sub

Private Sub SetOpen(ByVal Value As Boolean)
    If mOpen = Value Or (Value And Not mDropDown) Then Exit Sub
    mOpen = Value
    mHot = exPaletteNothing
    If Value Then mHot = mValue
    mCore.MarkDirty
    mCore.NoteList Me
    RaiseEvent DropButtonClick
End Sub

Private Property Get IOxDropDown_DropDownOpen() As Boolean
    IOxDropDown_DropDownOpen = mOpen
End Property

Private Property Get IOxDropDown_ListNodeId() As Long
    IOxDropDown_ListNodeId = mCore.NodeId * 1000 + 910
End Property

' Below the box, or above it where there is more room; it moves left at the form's right edge.
Private Sub IOxDropDown_PrepareText(ByVal FormHeight As Single)
    Dim Texts As Collection, Parts As Collection, I As Long, Below As Single
    Set Texts = mView.LayOut(mColumns, mAutomatic, mNoColor, mMore)
    Set Parts = New Collection
    Parts.Add Text
    For I = 1 To Texts.Count
        Parts.Add Texts.Item(I)
    Next I
    mCore.SetTextParts Parts
    mListTop = mCore.Height
    Below = FormHeight - mCore.PaintTop - mCore.Height
    If mView.Height > Below And mCore.PaintTop > Below Then mListTop = -mView.Height
    If mCore.PaintTop + mListTop < 0 Then mListTop = -mCore.PaintTop
End Sub

Private Sub IOxDropDown_PaintList(ByVal Surface As OxSceneBuilder, ByVal FormWidth As Single, ByVal FormHeight As Single)
    Dim X As Single, Y As Single
    mListLeft = 0
    If mCore.PaintLeft + mView.Width > FormWidth Then mListLeft = FormWidth - mView.Width - mCore.PaintLeft
    If mCore.PaintLeft + mListLeft < 0 Then mListLeft = -mCore.PaintLeft
    X = mCore.PaintLeft + mListLeft
    Y = mCore.PaintTop + mListTop
    Surface.OpenNodeClipped mCore.NodeId * 1000 + 910, True, 0, 2000000000, X, Y, mView.Width, mView.Height, _
        True, X, Y, mView.Width, mView.Height
    Surface.FillRect X, Y, mView.Width, mView.Height, OxThemeFaceColor(oxControlTextBox, False, True), 255
    mView.Paint Surface, mCore, X, Y, 0, mValue, mHot, mAutomaticColor
    Surface.StrokeRect X, Y, mView.Width, mView.Height, OxThemeBorderColor(), 255, 0.75
    Surface.CloseNode
End Sub

Private Function IOxDropDown_ListHolds(ByVal X As Single, ByVal Y As Single) As Boolean
    If Not mOpen Then Exit Function
    X = X - mCore.PaintLeft - mListLeft
    Y = Y - mCore.PaintTop - mListTop
    IOxDropDown_ListHolds = X >= 0 And X < mView.Width And Y >= 0 And Y < mView.Height
End Function

Private Sub IOxDropDown_CloseDropDown()
    SetOpen False
End Sub

' --- Painting ---
Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, ShowsText As Boolean
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    If Not mDropDown Then
        mView.Paint Surface, mCore, X, Y, 0, mValue, mHot, mAutomaticColor
        Surface.CloseNode
        Exit Sub
    End If
    OxThemePaintControlFrame mCore, Surface
    ShowsText = mValue = exPaletteNoColor Or mValue = exPaletteAutomatic
    If mValue >= 0 Then
        mView.PaintColor Surface, X + 3, Y + 3, W - BUTTON_WIDTH - 4.5, H - 6, mView.ColorOf(mValue), mCore.Enabled
    ElseIf ShowsText Then
        mView.PaintText Surface, mCore, 0, X + 4.5, Y, W - BUTTON_WIDTH - 4.5, H
    End If
    PaintArrow Surface, X + W - BUTTON_WIDTH / 2 - 0.5, Y + H / 2
    If mFocused And mCore.FocusShown Then
        Surface.StrokeRect X, Y, W, H, OxThemeFocusAdornerColor(), 255, 1
    End If
    Surface.CloseNode
End Sub

Private Sub PaintArrow(ByVal Surface As OxSceneBuilder, ByVal X As Single, ByVal Y As Single)
    Dim I As Long
    For I = 0 To 3
        Surface.FillRect X - 2.625 + I * 0.75, Y - 1.5 + I * 0.75, 5.25 - I * 1.5, 0.75, OxThemeResolveText(mCore), 255
    Next I
End Sub

' --- Input ---
' The part under a point of the control's own coordinates.
Private Function PartUnder(ByVal X As Single, ByVal Y As Single) As Long
    PartUnder = exPaletteNothing
    If Not mDropDown Then
        PartUnder = mView.PartAt(X, Y)
    ElseIf mOpen Then
        PartUnder = mView.PartAt(X - mListLeft, Y - mListTop)
    End If
End Function

Private Sub SetHot(ByVal Id As Long)
    If mHot = Id Then Exit Sub
    mHot = Id
    mCore.MarkDirty
End Sub

Private Function OverList(ByVal X As Single, ByVal Y As Single) As Boolean
    OverList = IOxDropDown_ListHolds(X + mCore.PaintLeft, Y + mCore.PaintTop)
End Function

Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    If mDropDown And Not OverList(X, Y) Then
        SetOpen Not mOpen
    Else
        SetHot PartUnder(X, Y)
    End If
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDropDown And Not mOpen Then Exit Sub
    SetHot PartUnder(X, Y)
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Id As Long
    If Button <> 1 Then Exit Sub
    Id = PartUnder(X, Y)
    If Id = exPaletteNothing Then Exit Sub
    SetOpen False
    Choose Id
End Sub

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    IOxControl_OnKeyDown = Key.Value
    If mDropDown And Not mOpen Then
        Select Case Key.Value
            Case KEY_F4, KEY_DOWN, KEY_SPACE: SetOpen True
        End Select
        Exit Function
    End If
    Select Case Key.Value
        Case KEY_LEFT: GoToward -1, 0
        Case KEY_RIGHT: GoToward 1, 0
        Case KEY_UP: GoToward 0, -1
        Case KEY_DOWN: GoToward 0, 1
        Case KEY_F4: SetOpen False
        Case KEY_ESCAPE
            If mOpen Then mCore.TookKey = True
            SetOpen False
        Case KEY_ENTER, KEY_SPACE
            If mOpen Then PickHot
    End Select
End Function

Private Sub PickHot()
    Dim Id As Long
    Id = mHot
    mCore.TookKey = True
    SetOpen False
    Choose Id
End Sub

' An arrow key marks the next part of an open palette, and chooses in one that fills the control.
Private Sub GoToward(ByVal DX As Long, ByVal DY As Long)
    Dim From As Long, Id As Long
    From = mHot
    If Not mOpen Then From = mValue
    Id = mView.Neighbour(From, DX, DY)
    If Id = From Then Exit Sub
    If mOpen Or Id = exPaletteMore Then SetHot Id Else Choose Id
End Sub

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
    SetOpen False
    mFocused = False
    mCore.MarkDirty
End Function

Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = IIf(mDropDown, "combobox", "listbox")
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = Text
    If mOpen Then IOxControl_AccessibilityValue = TextOf(mHot)
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "value"
End Property

Private Property Get IOxControl_IsDirty() As Boolean
    IOxControl_IsDirty = mDirty
End Property

Private Sub IOxControl_OnAfterUpdate()
    mDirty = False
End Sub

' --- What this control has no use for ---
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

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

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

Public Property Get TabStop() As Boolean
    TabStop = mCore.TabStop
End Property
Public Property Let TabStop(ByVal Value As Boolean)
    mCore.TabStop = Value
End Property
