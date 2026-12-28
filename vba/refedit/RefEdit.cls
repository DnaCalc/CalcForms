Option Explicit
Implements IOxControl
Implements IOxCellBound

' Excel's RefEdit: a text box for a reference, with a button at its end that folds the form away while
' the person points at cells. The library is called RefEdit too, so that a workbook's code finds
' RefEdit.RefEdit.
'
' The control knows no sheet. The host sees that it has the focus, gives it what the person pointed at
' (TakePick), and folds the form while Folded is True. Without such a host it is a text box, and its
' button only raises DropButtonClick.

Public Event Change()
Public Event DropButtonClick()
Public Event DblClick(Cancel As Boolean)
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
' The code of a key is a plain Integer here, not an MSForms.ReturnInteger as in the other controls.
Public Event KeyDown(KeyCode As Integer, ByVal Shift As Integer)
Public Event KeyUp(KeyCode As Integer, ByVal Shift As Integer)
Public Event KeyPress(KeyAscii As Integer)
Public Event BeforeDropOrPaste(Cancel As Boolean, ByVal Action As Integer, ByVal Shift As Integer)
' Excel 16 raises neither of these two, also after the text has changed.
Public Event BeforeUpdate(ByVal Cancel As ReturnBoolean)
Public Event AfterUpdate()
Public Event Enter()
Public Event [Exit](ByVal Cancel As ReturnBoolean)

Private Const BUTTON_WIDTH As Single = 14.5
' The 250 pixels at 96 dots per inch that Excel 16.0.20729 gives the box of a folded form.
Private Const FOLDED_WIDTH As Single = 187.5

Private mCore As OxControlCore
Private mEditor As TextBox ' has the caret and the selection, over the same core values
Private mFocused As Boolean
Private mEditDirty As Boolean
Private mFolded As Boolean
' While the form is folded to this box it is wider, and before the other controls. These are its own values then.
Private mSpread As Boolean
Private mKeepsWidth As Boolean
Private mOwnLeft As Single
Private mOwnWidth As Single
Private mOwnZOrder As Long
Private mPressed As Boolean ' the mouse went down on the button
Private mDropButtonStyle As Long
Private mShowDropButtonWhen As Long
Private mIMEMode As Long
Private mAutoTab As Boolean
Private mAutoWordSelect As Boolean
Private mSelectionMargin As Boolean
Private mDragBehavior As Long
Private mEnterFieldBehavior As Long

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOtherField
    mCore.Width = 72
    mCore.Height = 18
    Set mEditor = OxCreateControl("Forms.TextBox.1", "Editor")
    mDropButtonStyle = fmDropButtonStyleReduce
    mShowDropButtonWhen = fmShowDropButtonWhenAlways
    mSelectionMargin = True
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

' --- What the host uses ---
' The person pressed the button, and the form is to show only this box. The host clears it.
Public Property Get Folded() As Boolean
    Folded = mFolded
End Property
Public Property Let Folded(ByVal Value As Boolean)
    If mFolded <> Value Then SetFolded Value
End Property

' The folded box has no margin before its text.
Private Sub SetFolded(ByVal Value As Boolean)
    mFolded = Value
    mEditor.SelectionMargin = mSelectionMargin And Not mFolded
    If mFolded Then Spread Else Gather
    mCore.MarkDirty
End Sub

' A host that gives the box its place in the folded form itself says so.
Public Property Let KeepsWidth(ByVal Value As Boolean)
    mKeepsWidth = Value
End Property

Private Sub Spread()
    Dim Room As Single, Wide As Single
    If mSpread Or mKeepsWidth Or mCore.Container Is Nothing Then Exit Sub
    Room = mCore.Container.InsideWidth
    Wide = FOLDED_WIDTH
    If Wide > Room Then Wide = Room
    If Wide <= mCore.Width Then Exit Sub
    mSpread = True
    mOwnLeft = mCore.Left
    mOwnWidth = mCore.Width
    mOwnZOrder = mCore.ZOrder
    mCore.Width = Wide
    If mOwnLeft + Wide > Room Then mCore.Left = Room - Wide
    mCore.ZOrder = 1000000
End Sub

Private Sub Gather()
    If Not mSpread Then Exit Sub
    mSpread = False
    mCore.Left = mOwnLeft
    mCore.Width = mOwnWidth
    mCore.ZOrder = mOwnZOrder
End Sub

' What a host needs for pointing, separated by tabs: 1 while folded, the start and length of the selection, the
' box's place on the form (left, top, width and height in thousandths of a point), and the text.
Public Property Get PickState() As String
    PlaceEditor
    PickState = IIf(mFolded, "1", "0") & vbTab & mEditor.SelStart & vbTab & mEditor.SelLength & vbTab & _
        CLng(mCore.PaintLeft * 1000) & vbTab & CLng(mCore.PaintTop * 1000) & vbTab & _
        CLng(mCore.Width * 1000) & vbTab & CLng(mCore.Height * 1000) & vbTab & mCore.DisplayText
End Property

' The text after the person pointed at cells, and where the caret stands in it. It counts as typed.
Public Sub TakePick(ByVal NewText As String, ByVal Caret As Long)
    If mCore.Locked Or Not mCore.Enabled Then Exit Sub
    PlaceEditor
    ApplyUserText NewText
    PlaceEditor
    mEditor.SelStart = Caret
    mEditor.SelLength = 0
    mCore.MarkDirty
End Sub

' --- Drawing ---
Private Function ButtonShown() As Boolean
    ButtonShown = mShowDropButtonWhen = fmShowDropButtonWhenAlways Or _
        (mShowDropButtonWhen = fmShowDropButtonWhenFocus And mFocused)
End Function

Private Function ButtonWidth() As Single
    If ButtonShown() Then ButtonWidth = BUTTON_WIDTH
End Function

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    PlaceEditor
    Surface.OpenNode mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, _
        mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, mCore.Visible
    OxThemePaintControlFrame mCore, Surface
    If ButtonShown() Then PaintButton Surface
    If mFocused And mCore.FocusShown And OxIsFlat() Then
        Surface.StrokeRect mCore.PaintLeft, mCore.PaintTop, mCore.Width, mCore.Height, OxThemeFocusAdornerColor(), 255, 1
    End If
    mEditor.PaintUnderText Surface
    Surface.CloseNode
    mEditor.PaintText Surface
End Sub

Private Sub PaintButton(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, Ink As Long, I As Long
    X = mCore.PaintLeft + mCore.Width - BUTTON_WIDTH
    Y = mCore.PaintTop + 1.5
    W = BUTTON_WIDTH - 1
    H = mCore.Height - 2.5
    If W < 4 Or H < 4 Then Exit Sub
    Surface.FillRect X, Y, W, H, OxThemeFaceColor(oxControlCommandButton, mPressed, mCore.Enabled), 255
    If Not OxIsFlat() Then
        Surface.DrawEdge X, Y, W, H, IIf(mPressed, "sunken", "raised"), OxThemeEdgeLight(), OxThemeEdgeShadow()
    End If
    Ink = OxThemeResolveText(mCore)
    X = X + W / 2
    Y = mCore.PaintTop + mCore.Height / 2
    Select Case mDropButtonStyle
        Case fmDropButtonStyleArrow
            For I = 0 To 3
                Surface.FillRect X - 2.625 + I * 0.75, Y - 1.5 + I * 0.75, 5.25 - I * 1.5, 0.75, Ink, 255
            Next I
        Case fmDropButtonStyleEllipsis
            For I = -1 To 1
                Surface.FillRect X - 0.5 + I * 3, Y + 1.5, 1, 1, Ink, 255
            Next I
        Case fmDropButtonStyleReduce
            If OxIsFlat() Then
                ' The arrow that folds a dialog, and back.
                Surface.FillRect X - 0.375, Y - 3, 0.75, 6.75, Ink, 255
                For I = 1 To 3
                    Surface.FillRect X - 0.375 - I * 0.75, FoldedY(Y, I), 0.75, 0.75, Ink, 255
                    Surface.FillRect X - 0.375 + I * 0.75, FoldedY(Y, I), 0.75, 0.75, Ink, 255
                Next I
            Else
                Surface.FillRect X - 3, Y + 1.5, 6, 1.5, Ink, 255
            End If
    End Select
End Sub

Private Function FoldedY(ByVal Y As Single, ByVal I As Long) As Single
    FoldedY = Y - 3 + I * 0.75
    If mFolded Then FoldedY = Y + 3 - I * 0.75
End Function

' The editor has the place, the look and the text of the box.
Private Sub PlaceEditor()
    Dim Edit As OxControlCore
    Set Edit = mEditor.Core
    Edit.NodeId = mCore.NodeId
    Edit.Left = mCore.PaintLeft
    Edit.Top = mCore.PaintTop
    Edit.Width = mCore.Width - ButtonWidth()
    Edit.Height = mCore.Height
    Edit.Enabled = mCore.Enabled
    Edit.Locked = mCore.Locked
    Edit.ForeColor = mCore.ForeColor
    Edit.TextAlign = mCore.TextAlign
    Edit.FontSize = mCore.FontSize
    Edit.FocusShown = mCore.FocusShown
    If mEditor.Text <> mCore.DisplayText Then
        mEditor.Text = mCore.DisplayText
        mEditor.SelStart = Len(mCore.DisplayText)
        mEditor.SelLength = 0
    End If
    Edit.RunId = mCore.RunId
    Edit.MeasuredWidth = mCore.MeasuredWidth
    Edit.MeasuredHeight = mCore.MeasuredHeight
    Edit.CaretStopsMilliPtCsv = mCore.CaretStopsMilliPtCsv
End Sub

Private Property Get IOxControl_HasChildren() As Boolean
    IOxControl_HasChildren = False
End Property

Private Property Get IOxControl_Children() As Controls
    Set IOxControl_Children = Nothing
End Property

Public Property Get Name() As String
    Name = mCore.Name
End Property

Public Property Get Left() As Single
    Left = IIf(mSpread, mOwnLeft, mCore.Left)
End Property
Public Property Let Left(ByVal Value As Single)
    If mSpread Then mOwnLeft = mCore.Twips(Value) Else mCore.Left = mCore.Twips(Value)
End Property

Public Property Get Top() As Single
    Top = mCore.Top
End Property
Public Property Let Top(ByVal Value As Single)
    mCore.Top = mCore.Twips(Value)
End Property

Public Property Get Width() As Single
    Width = IIf(mSpread, mOwnWidth, mCore.Width)
End Property
Public Property Let Width(ByVal Value As Single)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the Width property. Invalid property value"
    If mSpread Then mOwnWidth = mCore.Twips(Value) Else mCore.Width = mCore.Twips(Value)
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

Public Property Get Text() As String
    mCore.FollowCells
    Text = mCore.DisplayText
End Property
Public Property Let Text(ByVal Value As String)
    If mCore.DisplayText = Value Then Exit Property
    mCore.DisplayText = Value
    mCore.MarkDirty
    mCore.KeepCell
    RaiseEvent Change
End Property

Public Property Get Value() As Variant
    Value = Text
End Property
Attribute Value.VB_UserMemId = 0
Public Property Let Value(ByVal NewValue As Variant)
    Text = NewValue & ""
End Property

' --- What the person does ---
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Editor As IOxControl
    RaiseEvent MouseDown(Button, Shift, X, Y)
    If Button <> 1 Then Exit Sub
    If X >= mCore.Width - ButtonWidth() Then
        mPressed = True
        mCore.MarkDirty
        Exit Sub
    End If
    PlaceEditor
    Set Editor = mEditor
    Editor.OnMouseDown Button, Shift, X, Y
    mCore.MarkDirty
End Sub

Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mPressed And Button = 1 Then
        mPressed = False
        mCore.MarkDirty
        If X >= mCore.Width - ButtonWidth() And X < mCore.Width And Y >= 0 And Y < mCore.Height Then PressButton
    End If
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

' Enter or Escape while only the box shows, which its code hears as a character without a key.
Public Sub Unfold(ByVal KeyAscii As Integer)
    RaiseEvent KeyPress(KeyAscii)
    Folded = False
End Sub

Private Sub PressButton()
    SetFolded Not mFolded
    RaiseEvent DropButtonClick
End Sub

Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Editor As IOxControl
    RaiseEvent MouseMove(Button, Shift, X, Y)
    If (Button And 1) = 0 Or mPressed Then Exit Sub
    PlaceEditor
    Set Editor = mEditor
    Editor.OnMouseMove Button, Shift, X, Y
    mCore.MarkDirty
End Sub

Private Function IOxControl_OnDblClick(ByVal X As Single, ByVal Y As Single) As Boolean
    Dim Cancel As Boolean
    ' The second of two quick presses on the button is one more press.
    If X >= mCore.Width - ButtonWidth() Then
        mPressed = True
        Exit Function
    End If
    RaiseEvent DblClick(Cancel)
    IOxControl_OnDblClick = Cancel
End Function

Private Sub IOxControl_OnClick()
End Sub

Private Property Get IOxControl_SupportsClick() As Boolean
End Property

Private Property Get IOxControl_HasPressedVisual() As Boolean
End Property

Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    RaiseEvent KeyDown(KeyCode, Shift)
    If KeyCode = vbKeyF4 Then
        If Not mFolded Then PressButton
    ElseIf KeyCode <> 0 Then
        EditKey KeyCode, Shift
    End If
    IOxControl_OnKeyDown = KeyCode
End Function

Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    RaiseEvent KeyUp(KeyCode, Shift)
    IOxControl_OnKeyUp = KeyCode
End Function

Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
    If Len(Text) = 0 Then Exit Sub
    Dim KeyAscii As Integer
    KeyAscii = AscW(Text)
    RaiseEvent KeyPress(KeyAscii)
    If KeyAscii = 0 Or mCore.Locked Then Exit Sub
    If Len(Text) = 1 Then Text = ChrW$(KeyAscii)
    EnterText Text
End Sub

' Typed or pasted text, where the caret is.
Private Sub EnterText(ByVal Text As String)
    PlaceEditor
    mEditor.InsertText Text
    TakeEdit
End Sub

Private Sub EditKey(ByVal KeyCode As Integer, ByVal Shift As Integer)
    Dim Editor As IOxControl, Ignored As Integer
    PlaceEditor
    Set Editor = mEditor
    Ignored = Editor.OnKeyDown(KeyCode, Shift)
    TakeEdit
    If mEditor.Core.Dirty Then mCore.MarkDirty
    mEditor.Core.ClearDirty
End Sub

Private Sub TakeEdit()
    If mEditor.Text <> mCore.DisplayText Then ApplyUserText mEditor.Text
End Sub

Private Sub ApplyUserText(ByVal NewText As String)
    If mCore.DisplayText = NewText Then Exit Sub
    mCore.DisplayText = NewText
    mEditDirty = True
    mCore.MarkDirty
    mCore.KeepCell
    RaiseEvent Change
End Sub

Private Sub IOxControl_OnEnter()
    If Not mFocused Then
        mFocused = True
        TellEditorFocus True
        mCore.MarkDirty
    End If
    RaiseEvent Enter
End Sub

Private Function IOxControl_OnExit() As Boolean
    Dim Cancel As ReturnBoolean
    Set Cancel = New ReturnBoolean
    RaiseEvent [Exit](Cancel)
    IOxControl_OnExit = Cancel.Value
    If Cancel.Value Or Not mFocused Then Exit Function
    mFocused = False
    SetFolded False
    TellEditorFocus False
End Function

Private Sub TellEditorFocus(ByVal Focused As Boolean)
    Dim Editor As IOxControl, Ignored As Boolean
    Set Editor = mEditor
    If Focused Then
        Editor.OnEnter
    Else
        Ignored = Editor.OnExit()
    End If
End Sub

Private Function IOxControl_OnBeforeUpdate() As Boolean
End Function

Private Sub IOxControl_OnAfterUpdate()
    mEditDirty = False
End Sub

Private Property Get IOxControl_IsDirty() As Boolean
    IOxControl_IsDirty = mEditDirty
End Property

Private Property Get IOxControl_IsDefault() As Boolean
End Property

Private Property Get IOxControl_IsCancel() As Boolean
End Property

Private Property Get IOxControl_AcceleratorKey() As String
End Property

Private Function IOxControl_TryKeyboardActivate(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal HasDefaultButton As Boolean) As Boolean
End Function

Private Function IOxControl_OnPaste(ByVal Text As String, ByVal Action As Integer, ByVal Shift As Integer) As Boolean
    Dim Cancel As Boolean
    IOxControl_OnPaste = True
    RaiseEvent BeforeDropOrPaste(Cancel, Action, Shift)
    ' In Excel 16.0.20729 the text goes in even where the event sets Cancel.
    If Not mCore.Locked Then EnterText mCore.FirstLine(Text)
End Function

Private Function IOxControl_OnCopy() As String
    PlaceEditor
    IOxControl_OnCopy = mEditor.SelText
End Function

Private Function IOxControl_OnCut() As String
    Dim Editor As IOxControl
    PlaceEditor
    Set Editor = mEditor
    IOxControl_OnCut = Editor.OnCut()
    TakeEdit
End Function

' --- The clipboard in code. Copy and Cut take the selected text. ---
Public Sub Copy()
    Dim Text As String
    Text = IOxControl_OnCopy()
    If Len(Text) > 0 Then mCore.PutOnClipboard Text
End Sub

Public Sub Cut()
    Dim Text As String
    Text = IOxControl_OnCut()
    If Len(Text) > 0 Then mCore.PutOnClipboard Text
End Sub

Public Sub Paste()
    Dim Text As String
    If mCore.TakeFromClipboard(Text) Then IOxControl_OnPaste Text, fmActionPaste, 0
End Sub

Public Property Get CurX() As Long
    PlaceEditor
    CurX = mEditor.CurX
End Property
Public Property Let CurX(ByVal Value As Long)
    PlaceEditor
    mEditor.CurX = Value
    mCore.MarkDirty
End Property

Public Property Get CurY() As Long
    PlaceEditor
    CurY = mEditor.CurY
End Property

Public Property Get CanPaste() As Boolean
    Dim Text As String
    If Not mCore.Locked Then CanPaste = mCore.TakeFromClipboard(Text)
End Property

' --- For a screen reader ---
Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "textbox"
End Property

Private Property Get IOxControl_AccessibilityName() As String
    IOxControl_AccessibilityName = mCore.Name
End Property

Private Property Get IOxControl_AccessibilityValue() As String
    IOxControl_AccessibilityValue = Text
End Property

Private Property Get IOxControl_AccessibilitySelected() As Boolean
End Property

Private Property Get IOxControl_AccessibilitySelectionStart() As Long
    IOxControl_AccessibilitySelectionStart = SelStart
End Property

Private Property Get IOxControl_AccessibilitySelectionLength() As Long
    IOxControl_AccessibilitySelectionLength = SelLength
End Property

Private Property Get IOxControl_AccessibilitySelectionText() As String
    IOxControl_AccessibilitySelectionText = SelText
End Property

Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "TextPattern,ValuePattern"
End Property

Private Property Get IOxControl_AccessibilityRowCount() As Long
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
End Property

Private Sub IOxCellBound_TakeRows(ByVal Value As Variant)
End Sub

Private Property Get IOxCellBound_CellValue() As Variant
    IOxCellBound_CellValue = Value
End Property

Private Function IOxCellBound_TakeCell(ByVal Value As Variant) As Boolean
    If mCore.DisplayText = Value & "" Then Exit Function
    mCore.DisplayText = Value & ""
    mCore.MarkDirty
    IOxCellBound_TakeCell = True
End Function

Private Sub IOxCellBound_RaiseChange()
    RaiseEvent Change
End Sub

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

Public Property Get HelpContextID() As Long
    HelpContextID = mCore.HelpContextID
End Property
Public Property Let HelpContextID(ByVal Value As Long)
    mCore.HelpContextID = Value
End Property

Public Property Get TabStop() As Boolean
    TabStop = mCore.TabStop
End Property
Public Property Let TabStop(ByVal Value As Boolean)
    mCore.TabStop = Value
End Property

Public Property Get TabIndex() As Integer
    TabIndex = mCore.TabIndexValue
End Property
Public Property Let TabIndex(ByVal Value As Integer)
    mCore.TabIndexValue = Value
End Property

Public Property Get Font() As Font
    Set Font = mCore.FontObject()
End Property
Public Property Set Font(ByVal Value As Font)
    mCore.FontObject().Assign Value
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

Public Property Get ForeColor() As Long
    ForeColor = mCore.ForeColorValue
End Property
Public Property Let ForeColor(ByVal Value As Long)
    mCore.ForeColor = Value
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

' Excel's control has it as every control does. It has no rows to show.
Public Property Get RowSource() As String
    RowSource = mCore.RowSource
End Property
Public Property Let RowSource(ByVal Value As String)
    mCore.RowSource = Value
End Property

Public Property Get ControlSource() As String
    ControlSource = mCore.ControlSource
End Property
Public Property Let ControlSource(ByVal Value As String)
    mCore.ControlSource = Value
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

Public Property Get Object() As Object
    Set Object = Me
End Property

Public Property Get FontName() As String
    FontName = mCore.FontObject().Name
End Property
Public Property Let FontName(ByVal Value As String)
    mCore.FontObject().Name = Value
End Property

Public Property Get FontSize() As Currency
    FontSize = mCore.FontObject().Size
End Property
Public Property Let FontSize(ByVal Value As Currency)
    mCore.FontObject().Size = Value
End Property

Public Property Get FontBold() As Boolean
    FontBold = mCore.FontObject().Bold
End Property
Public Property Let FontBold(ByVal Value As Boolean)
    mCore.FontObject().Bold = Value
End Property

Public Property Get FontItalic() As Boolean
    FontItalic = mCore.FontObject().Italic
End Property
Public Property Let FontItalic(ByVal Value As Boolean)
    mCore.FontObject().Italic = Value
End Property

Public Property Get FontUnderline() As Boolean
    FontUnderline = mCore.FontObject().Underline
End Property
Public Property Let FontUnderline(ByVal Value As Boolean)
    mCore.FontObject().Underline = Value
End Property

Public Property Get FontStrikethru() As Boolean
    FontStrikethru = mCore.FontObject().Strikethrough
End Property
Public Property Let FontStrikethru(ByVal Value As Boolean)
    mCore.FontObject().Strikethrough = Value
End Property

Public Property Get FontWeight() As Integer
    FontWeight = mCore.FontObject().Weight
End Property
Public Property Let FontWeight(ByVal Value As Integer)
    mCore.FontObject().Weight = Value
End Property

Public Property Get AutoSize() As Boolean
    AutoSize = mCore.AutoSize
End Property
Public Property Let AutoSize(ByVal Value As Boolean)
    mCore.AutoSize = Value
End Property

Public Property Get BackStyle() As Long
    BackStyle = mCore.BackStyle
End Property
Public Property Let BackStyle(ByVal Value As Long)
    mCore.BackStyle = Value
End Property

Public Property Get Locked() As Boolean
    Locked = mCore.Locked
End Property
Public Property Let Locked(ByVal Value As Boolean)
    mCore.Locked = Value
End Property

Public Property Get TextAlign() As Long
    TextAlign = mCore.TextAlign
End Property
Public Property Let TextAlign(ByVal Value As Long)
    mCore.TextAlign = Value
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

Public Property Get IMEMode() As Long
    IMEMode = mIMEMode
End Property
Public Property Let IMEMode(ByVal Value As Long)
    mIMEMode = Value
End Property

Public Property Get AutoTab() As Boolean
    AutoTab = mAutoTab
End Property
Public Property Let AutoTab(ByVal Value As Boolean)
    mAutoTab = Value
End Property

Public Property Get AutoWordSelect() As Boolean
    AutoWordSelect = mAutoWordSelect
End Property
Public Property Let AutoWordSelect(ByVal Value As Boolean)
    mAutoWordSelect = Value
End Property

Public Property Get SelectionMargin() As Boolean
    SelectionMargin = mSelectionMargin
End Property
Public Property Let SelectionMargin(ByVal Value As Boolean)
    mSelectionMargin = Value
    SetFolded mFolded
End Property

Public Property Get DragBehavior() As Long
    DragBehavior = mDragBehavior
End Property
Public Property Let DragBehavior(ByVal Value As Long)
    mDragBehavior = Value
End Property

Public Property Get EnterFieldBehavior() As Long
    EnterFieldBehavior = mEnterFieldBehavior
End Property
Public Property Let EnterFieldBehavior(ByVal Value As Long)
    mEnterFieldBehavior = Value
End Property

Public Property Get MaxLength() As Long
    MaxLength = mEditor.MaxLength
End Property
Public Property Let MaxLength(ByVal Value As Long)
    mEditor.MaxLength = Value
End Property

Public Property Get HideSelection() As Boolean
    HideSelection = mEditor.HideSelection
End Property
Public Property Let HideSelection(ByVal Value As Boolean)
    mEditor.HideSelection = Value
    mCore.MarkDirty
End Property

Public Property Get PasswordChar() As String
    PasswordChar = mEditor.PasswordChar
End Property
Public Property Let PasswordChar(ByVal Value As String)
    mEditor.PasswordChar = Value
    mCore.MarkDirty
End Property

Public Property Get MultiLine() As Boolean
    MultiLine = mEditor.MultiLine
End Property
Public Property Let MultiLine(ByVal Value As Boolean)
    mEditor.MultiLine = Value
    mCore.MarkDirty
End Property

Public Property Get ScrollBars() As Long
    ScrollBars = mEditor.ScrollBars
End Property
Public Property Let ScrollBars(ByVal Value As Long)
    mEditor.ScrollBars = Value
    mCore.MarkDirty
End Property

Public Property Get WordWrap() As Boolean
    WordWrap = mEditor.WordWrap
End Property
Public Property Let WordWrap(ByVal Value As Boolean)
    mEditor.WordWrap = Value
    mCore.MarkDirty
End Property

Public Property Get IntegralHeight() As Boolean
    IntegralHeight = mEditor.IntegralHeight
End Property
Public Property Let IntegralHeight(ByVal Value As Boolean)
    mEditor.IntegralHeight = Value
    mCore.MarkDirty
End Property

Public Property Get TabKeyBehavior() As Boolean
    TabKeyBehavior = mEditor.TabKeyBehavior
End Property
Public Property Let TabKeyBehavior(ByVal Value As Boolean)
    mEditor.TabKeyBehavior = Value
    mCore.MarkDirty
End Property

Public Property Get EnterKeyBehavior() As Boolean
    EnterKeyBehavior = mEditor.EnterKeyBehavior
End Property
Public Property Let EnterKeyBehavior(ByVal Value As Boolean)
    mEditor.EnterKeyBehavior = Value
    mCore.MarkDirty
End Property

Public Property Get CurLine() As Long
    CurLine = mEditor.CurLine
End Property
Public Property Let CurLine(ByVal Value As Long)
    mEditor.CurLine = Value
    mCore.MarkDirty
End Property

Public Property Get BoundValue() As Variant
    BoundValue = Value
End Property
Public Property Let BoundValue(ByVal NewValue As Variant)
    Value = NewValue
End Property

Public Property Get TextLength() As Long
    TextLength = Len(mCore.DisplayText)
End Property

Public Property Get LineCount() As Long
    PlaceEditor
    LineCount = mEditor.LineCount
End Property

Public Property Get SelStart() As Long
    PlaceEditor
    SelStart = mEditor.SelStart
End Property
Public Property Let SelStart(ByVal Value As Long)
    PlaceEditor
    mEditor.SelStart = Value
    mCore.MarkDirty
End Property

Public Property Get SelLength() As Long
    PlaceEditor
    SelLength = mEditor.SelLength
End Property
Public Property Let SelLength(ByVal Value As Long)
    PlaceEditor
    mEditor.SelLength = Value
    mCore.MarkDirty
End Property

Public Property Get SelText() As String
    PlaceEditor
    SelText = mEditor.SelText
End Property
Public Property Let SelText(ByVal Value As String)
    PlaceEditor
    mEditor.SelText = Value
    Text = mEditor.Text
End Property

' How the button looks, and when it shows.
Public Property Get DropButtonStyle() As fmDropButtonStyle
    DropButtonStyle = mDropButtonStyle
End Property
Public Property Let DropButtonStyle(ByVal Value As fmDropButtonStyle)
    If Value < 0 Or Value > 3 Then Err.Raise 380, "RefEdit", "Could not set the DropButtonStyle property. Invalid property value."
    mDropButtonStyle = Value
    mCore.MarkDirty
End Property

Public Property Get ShowDropButtonWhen() As fmShowDropButtonWhen
    ShowDropButtonWhen = mShowDropButtonWhen
End Property
Public Property Let ShowDropButtonWhen(ByVal Value As fmShowDropButtonWhen)
    If Value < 0 Or Value > 2 Then Err.Raise 380, "RefEdit", "Could not set the ShowDropButtonWhen property. Invalid property value."
    mShowDropButtonWhen = Value
    mCore.MarkDirty
End Property

' The Tab key entered the box.
Public Sub EnteredByTab()
    If mEnterFieldBehavior <> 0 Then Exit Sub
    PlaceEditor
    mEditor.SelStart = 0
    mEditor.SelLength = Len(mCore.DisplayText)
    mCore.MarkDirty
End Sub
