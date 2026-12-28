Option Explicit

' Shared state and behavior for every CalcForms control.
'
' Controls compose exactly one OxControlCore and expose it through
' IOxControl.Core. This is how the object model gets "inheritance" without VBA
' class inheritance: common identity, geometry, flags, the generic display text,
' dirty tracking, and the host-invalidation seam all live here once, so each
' concrete control stays thin (typed sugar properties + native events only).
'
' Geometry is in points (MSForms units). Controls render this core directly into
' stable Scene nodes; no Rust control model materializes or owns the control state.

Private mName As String
Private mKind As OxControlKind
Private mLeft As Single
Private mTop As Single
Private mWidth As Single
Private mHeight As Single
Private mZOrder As Long
Private mInvalidatedSet As Long
Private mVisible As Boolean
Private mEnabled As Boolean
Private mFocusable As Boolean
Private mTabStop As Boolean
Private mTabIndex As Long
' Intrinsic capability descriptor. These are the control-policy facts OxInteractionManager reads
' through the OxReducer facade for routing/activation decisions; concrete controls may still carry
' dynamic state such as CommandButton.Default, but the kind-level axes live here once.
Private mSupportsClick As Boolean
Private mHasPressedVisual As Boolean
Private mAcceptsTextEditing As Boolean
Private mAcceptsPaste As Boolean
Private mValueEditable As Boolean
Private mToggleable As Boolean
Private mAcceleratorEligible As Boolean
Private mDefaultButtonEligible As Boolean
Private mCancelButtonEligible As Boolean
Private mMousePointer As Long
Private mDisplayText As String
Private mAccelerator As String
Private mAcceleratorAt As Long
Private mRowTextInset As Single
Private mDialogText As Boolean
Private mDirty As Boolean
' Transient interaction visual: True while a press is armed on this control (mouse-down
' inside a pressable control until the matching up). Render-affecting (the classic theme
' paints a pressed CommandButton/CheckBox face), so a change marks the control dirty. Owned
' by OxInteractionManager through the OxReducer facade, never by user code; not persisted form state.
Private mPressed As Boolean
Private Const OX_DATA_OBJECT As String = "new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}"
Private mHost As IOxControlHost
Private mOwner As IOxControl
Private mPeerControls As Controls
Private mNodeId As Long
Private mBackColor As Long
Private mForeColor As Long
Private mBorderColor As Long
Private mSpecialEffect As fmSpecialEffect
Private mBorderStyle As fmBorderStyle
Private mFontSize As Single
Private mFontName As String
Private mFont As Font
' The font's bold 1, italic 2, underline 4 and strikethrough 8, and the surface's number for it all; 0 = to be asked.
Private mFontStyle As Long
Private mLocked As Boolean
Private mBackStyle As Long
Private mTextAlign As Long
Private mMaskChar As String
Private mPointer As Long ' the public MousePointer; mMousePointer is the one its default stands for
Private mTakeFocusOnClick As Boolean
Private mTracksPointer As Boolean
Private mPointerInside As Boolean
' The control used the key that it was just given: it does no navigation or activation as well.
Private mTookKey As Boolean
Private mFontId As Long
Private mFontOutOfSync As Boolean
Private mTag As String
Private mControlTipText As String
Private mHelpContextID As Long
Private mTabPeers As Controls
Public Designed As Boolean
Private mAutoSize As Boolean
Private mPicture As OxPicture
Private mMouseIcon As OxPicture
Private mPicturePosition As Long
Private mPictureSizeMode As Long
Private mPictureAlignment As Long
Private mPictureTiling As Boolean
' Transient per-render scratch: the content-hash text-run id the measure pre-pass
' obtained from CalcForms.Surface.MeasureBatch (a decimal u64 as a String, since it does
' not fit a Long). Set each render, read by OxControlPaint; never persisted state.
Private mRunId As String
Private mTextParts As Collection
Private mWordWrap As Boolean
Private mPartRunIds() As String
Private mPartWidths() As Single
Private mPartHeights() As Single
' Transient per-render scratch: the caption's measured size in points (advance width,
' and ascent+descent height), from the MeasureBatch result. The layout pass reads
' these to shrink-wrap an AutoSize control before it paints.
Private mMeasuredWidth As Single
Private mMeasuredHeight As Single
Private mCaretStopsMilliPtCsv As String
Private mRenderOffsetX As Single
Private mRenderOffsetY As Single
Private mRenderParentId As Long
Private mFocusShown As Boolean
Private mActiveChild As String
Private mRowSource As String
Private mControlSource As String
Private mCellAtOnce As Boolean
Private mCellSeen As Boolean
Private mCellText As String
Private mFollowing As Boolean
Private mChanged As Boolean ' the value changed, by the person or by code, since the last AfterUpdate
Private mHasChildClip As Boolean
Private mChildClipLeft As Single
Private mChildClipTop As Single
Private mChildClipRight As Single
Private mChildClipBottom As Single

' Called by the concrete control's Class_Initialize with its intrinsic kind. Sets
' the per-kind appearance defaults from [MS-OFORMS] s5.6: morph controls (TextBox)
' default Sunken; Form/Label/Image default Flat. CommandButton is not a morph
' control and has no MS-OFORMS SpecialEffect; CalcForms gives its button face a
' Raised default. The color band starts at oxColorAuto (theme-resolved).
Private Sub Class_Initialize()
    Set mHost = Nothing
    Set mOwner = Nothing
    Set mPeerControls = Nothing
    Set mTextParts = Nothing
End Sub

Public Sub Init(ByVal Kind As OxControlKind)
    mKind = Kind
    mVisible = True
    mEnabled = True
    mZOrder = 0
    mTabIndex = 0
    mSupportsClick = False
    mHasPressedVisual = False
    mAcceptsTextEditing = False
    mAcceptsPaste = False
    mValueEditable = False
    mToggleable = False
    mAcceleratorEligible = False
    mDefaultButtonEligible = False
    mCancelButtonEligible = False
    mMousePointer = 0
    mDisplayText = ""
    mWordWrap = (Kind <> oxControlCommandButton)
    mAccelerator = ""
    mAcceleratorAt = 0
    mRowTextInset = 6.75
    mNodeId = 0
    mBackColor = oxColorAuto
    mForeColor = oxColorAuto
    mBorderColor = oxColorAuto
    mBorderStyle = fmBorderStyleNone
    ' MSForms default font is 8pt (Microsoft Sans Serif / Tahoma).
    mFontSize = 8
    mFontName = "Tahoma"
    mFontStyle = 0
    mFontId = 1
    mLocked = False
    mBackStyle = 1
    mTextAlign = 1
    mMaskChar = ""
    mPointer = 0
    mTakeFocusOnClick = True
    mTookKey = False
    Set mFont = Nothing
    mFontOutOfSync = False
    mTag = ""
    mControlTipText = ""
    mHelpContextID = 0
    Set mTabPeers = Nothing
    mAutoSize = False
    Set mPicture = Nothing
    Set mMouseIcon = Nothing
    mPicturePosition = 7
    mPictureSizeMode = 0
    mPictureAlignment = 2
    mPictureTiling = False
    mPressed = False
    mRunId = ""
    mMeasuredWidth = 0
    mMeasuredHeight = 0
    mCaretStopsMilliPtCsv = ""
    mRenderOffsetX = 0
    mRenderOffsetY = 0
    mRenderParentId = 0
    mFocusShown = True
    mActiveChild = ""
    mHasChildClip = False
    mChildClipLeft = 0
    mChildClipTop = 0
    mChildClipRight = 0
    mChildClipBottom = 0

    Select Case Kind
        Case oxControlLabel
            mFocusable = False
            mTabStop = False
            mSupportsClick = True
            mAcceleratorEligible = True
            mSpecialEffect = fmSpecialEffectFlat
        Case oxControlCommandButton
            mFocusable = True
            mTabStop = True
            mSupportsClick = True
            mHasPressedVisual = True
            mAcceleratorEligible = True
            mDefaultButtonEligible = True
            mCancelButtonEligible = True
            mSpecialEffect = fmSpecialEffectRaised
        Case oxControlTextBox
            mFocusable = True
            mTabStop = True
            mAcceptsTextEditing = True
            mAcceptsPaste = True
            mValueEditable = True
            mMousePointer = 3
            mSpecialEffect = fmSpecialEffectSunken
        Case oxControlListBox
            mFocusable = True
            mTabStop = True
            mSupportsClick = True
            mValueEditable = True
            mSpecialEffect = fmSpecialEffectSunken
        Case oxControlComboBox, oxControlOtherField
            mFocusable = True
            mTabStop = True
            mSupportsClick = True
            mAcceptsTextEditing = True
            mAcceptsPaste = True
            mValueEditable = True
            mMousePointer = 3
            mSpecialEffect = fmSpecialEffectSunken
        Case oxControlFrame
            mFocusable = False
            mTabStop = True
            mSpecialEffect = fmSpecialEffectEtched
        Case oxControlImage
            mFocusable = False
            mTabStop = False
            mSupportsClick = True
            mSpecialEffect = fmSpecialEffectFlat
        Case oxControlSpinButton
            mFocusable = True
            mTabStop = True
            mHasPressedVisual = True
            mValueEditable = True
            mSpecialEffect = fmSpecialEffectRaised
        Case oxControlScrollBar
            mFocusable = True
            mTabStop = True
            mHasPressedVisual = True
            mValueEditable = True
            mSpecialEffect = fmSpecialEffectRaised
        Case oxControlTabStrip
            mFocusable = True
            mTabStop = True
            mValueEditable = True
            mSpecialEffect = fmSpecialEffectFlat
        Case oxControlMultiPage
            mFocusable = True
            mTabStop = True
            mValueEditable = True
            mSpecialEffect = fmSpecialEffectFlat
        Case oxControlPage
            mFocusable = False
            mTabStop = False
            mSpecialEffect = fmSpecialEffectFlat
        Case oxControlToggleButton
            mFocusable = True
            mTabStop = True
            mSupportsClick = True
            mAcceleratorEligible = True
            mHasPressedVisual = True
            mValueEditable = True
            mToggleable = True
            mSpecialEffect = fmSpecialEffectSunken
        Case oxControlOther
            mFocusable = True
            mTabStop = True
            mSupportsClick = True
            mHasPressedVisual = True
            mValueEditable = True
            mSpecialEffect = fmSpecialEffectSunken
        Case oxControlOptionButton
            mFocusable = True
            mTabStop = True
            mSupportsClick = True
            mAcceleratorEligible = True
            mHasPressedVisual = True
            mValueEditable = True
            mToggleable = True
            mSpecialEffect = fmSpecialEffectSunken
        Case Else
            mFocusable = True
            mTabStop = True
            If Kind = oxControlCheckBox Then
                mAcceleratorEligible = True
                mSupportsClick = True
                mHasPressedVisual = True
                mValueEditable = True
                mToggleable = True
            End If
            mSpecialEffect = fmSpecialEffectSunken
    End Select
End Sub

' Called by the container when the control is added, wiring the invalidation seam.
Public Sub Bind(ByVal Host As IOxControlHost, ByVal Owner As IOxControl)
    Set mHost = Host
    Set mOwner = Owner
End Sub

' Called when a control is structurally removed from its form. Held references may still exist,
' but they no longer invalidate the removed form or its interaction indexes.
Public Sub Unbind()
    mInvalidatedSet = 0
    Set mHost = Nothing
    Set mOwner = Nothing
    Set mPeerControls = Nothing
End Sub

' The control's form is closed for good.
Friend Sub Dissolve()
    Unbind
    Set mTabPeers = Nothing
    If Not mFont Is Nothing Then mFont.Attach Nothing
End Sub

Public Property Get PeerControls() As Controls
    Set PeerControls = mPeerControls
End Property
Public Property Set PeerControls(ByVal Value As Controls)
    Set mPeerControls = Value
End Property

Public Property Get Kind() As OxControlKind
    Kind = mKind
End Property

Public Property Get Name() As String
    Name = mName
End Property
Public Property Let Name(ByVal Value As String)
    If mName <> Value Then
        mName = Value
        MarkInteractionDirty
    End If
End Property

' A new name from code: only a control that code has added takes one (Excel 16.0.20729).
Friend Sub Rename(ByVal Value As String)
    If Designed Then Err.Raise 382, "CalcForms", "Could not set the Name property. Can not set property at runtime. "
    Name = Value
End Sub

Public Property Get Left() As Single
    Left = mLeft
End Property
Public Property Let Left(ByVal Value As Single)
    If mLeft <> Value Then
        mLeft = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

Public Property Get Top() As Single
    Top = mTop
End Property
Public Property Let Top(ByVal Value As Single)
    If mTop <> Value Then
        mTop = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

Public Property Get PaintLeft() As Single
    PaintLeft = mLeft + mRenderOffsetX
End Property

Public Property Get PaintTop() As Single
    PaintTop = mTop + mRenderOffsetY
End Property

Public Sub SetRenderOffset(ByVal OffsetX As Single, ByVal OffsetY As Single)
    mRenderOffsetX = OffsetX
    mRenderOffsetY = OffsetY
End Sub

Public Sub SetRenderParentId(ByVal ParentId As Long)
    mRenderParentId = ParentId
End Sub

Public Property Get PaintParentId() As Long
    PaintParentId = mRenderParentId
End Property

Public Sub SetChildClipMargins( _
        ByVal LeftMargin As Single, ByVal TopMargin As Single, _
        ByVal RightMargin As Single, ByVal BottomMargin As Single)
    If mHasChildClip And mChildClipLeft = LeftMargin And mChildClipTop = TopMargin And _
            mChildClipRight = RightMargin And mChildClipBottom = BottomMargin Then Exit Sub
    mHasChildClip = True
    mChildClipLeft = LeftMargin
    mChildClipTop = TopMargin
    mChildClipRight = RightMargin
    mChildClipBottom = BottomMargin
    MarkInteractionDirty
End Sub

Public Property Get ChildClipLeft() As Single
    ChildClipLeft = PaintLeft + mChildClipLeft
End Property

Public Property Get ChildClipTop() As Single
    ChildClipTop = PaintTop + mChildClipTop
End Property

Public Property Get ChildClipWidth() As Single
    ChildClipWidth = mWidth - mChildClipLeft - mChildClipRight
    If ChildClipWidth < 1 Then ChildClipWidth = 1
End Property

Public Property Get ChildClipHeight() As Single
    ChildClipHeight = mHeight - mChildClipTop - mChildClipBottom
    If ChildClipHeight < 1 Then ChildClipHeight = 1
End Property

' Whether the pointer at this place is over the control and the control takes it.
Friend Function HoldsPoint(ByVal X As Single, ByVal Y As Single) As Boolean
    If Not (mVisible And mEnabled) Then Exit Function
    If X < mLeft + mRenderOffsetX Or Y < mTop + mRenderOffsetY Then Exit Function
    HoldsPoint = X < mLeft + mRenderOffsetX + mWidth And Y < mTop + mRenderOffsetY + mHeight
End Function

Public Function ContainsChildHitPoint(ByVal X As Single, ByVal Y As Single) As Boolean
    If Not mHasChildClip Then
        ContainsChildHitPoint = True
        Exit Function
    End If
    ContainsChildHitPoint = _
        (X >= ChildClipLeft) And (X < ChildClipLeft + ChildClipWidth) _
        And (Y >= ChildClipTop) And (Y < ChildClipTop + ChildClipHeight)
End Function

Public Property Get Width() As Single
    Width = mWidth
End Property
Public Property Let Width(ByVal Value As Single)
    If mWidth <> Value Then
        mWidth = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

Public Property Get Height() As Single
    Height = mHeight
End Property
Public Property Let Height(ByVal Value As Single)
    If mHeight <> Value Then
        mHeight = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

Public Property Get ZOrder() As Long
    ZOrder = mZOrder
End Property
Public Property Let ZOrder(ByVal Value As Long)
    If mZOrder <> Value Then
        mZOrder = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

Public Property Get Visible() As Boolean
    Visible = mVisible
End Property
Public Property Let Visible(ByVal Value As Boolean)
    If mVisible <> Value Then
        mVisible = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

Public Property Get Enabled() As Boolean
    Enabled = mEnabled
End Property
Public Property Let Enabled(ByVal Value As Boolean)
    If mEnabled <> Value Then
        mEnabled = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

Public Property Get Focusable() As Boolean
    Focusable = mFocusable
End Property
Public Property Let Focusable(ByVal Value As Boolean)
    If mFocusable <> Value Then
        mFocusable = Value
        MarkInteractionDirty
    End If
End Property

Public Property Get TabStop() As Boolean
    TabStop = mTabStop
End Property
Public Property Let TabStop(ByVal Value As Boolean)
    If mTabStop <> Value Then
        mTabStop = Value
        MarkInteractionDirty
    End If
End Property

Public Property Get TabIndex() As Long
    TabIndex = mTabIndex
End Property
Public Property Let TabIndex(ByVal Value As Long)
    If mTabIndex <> Value Then
        mTabIndex = Value
        MarkInteractionDirty
    End If
End Property

Public Property Get SupportsClick() As Boolean
    SupportsClick = mSupportsClick
End Property

Public Property Get HasPressedVisual() As Boolean
    HasPressedVisual = mHasPressedVisual
End Property

Public Property Get AcceptsTextEditing() As Boolean
    AcceptsTextEditing = mAcceptsTextEditing
End Property

Public Property Get AcceptsPaste() As Boolean
    AcceptsPaste = mAcceptsPaste
End Property

Public Property Get ValueEditable() As Boolean
    ValueEditable = mValueEditable
End Property

Public Property Get Toggleable() As Boolean
    Toggleable = mToggleable
End Property

Public Property Get AcceleratorEligible() As Boolean
    AcceleratorEligible = mAcceleratorEligible
End Property

Public Property Get DefaultButtonEligible() As Boolean
    DefaultButtonEligible = mDefaultButtonEligible
End Property

Public Property Get CancelButtonEligible() As Boolean
    CancelButtonEligible = mCancelButtonEligible
End Property

Public Property Get MousePointer() As Long
    MousePointer = mMousePointer
    If mPointer <> 0 Then MousePointer = mPointer
End Property
Public Property Let MousePointer(ByVal Value As Long)
    CheckMousePointer Value
    mPointer = Value
    MarkInteractionDirty
End Property

' The picture that is the mouse pointer over the control where MousePointer is fmMousePointerCustom.
Public Property Get MouseIcon() As OxPicture
    Set MouseIcon = SomePicture(mMouseIcon)
End Property
Public Sub SetMouseIcon(ByVal Value As Variant)
    Set mMouseIcon = ReadMouseIcon(Value)
    MarkInteractionDirty
End Sub

Public Property Get PointerValue() As Long
    PointerValue = mPointer
End Property

' The person cannot change a locked control's value; code can.
Public Property Get Locked() As Boolean
    Locked = mLocked
End Property
Public Property Let Locked(ByVal Value As Boolean)
    mLocked = Value
End Property

' 0 is transparent: what lies behind the control shows through.
Public Property Get BackStyle() As Long
    BackStyle = mBackStyle
End Property
Public Property Let BackStyle(ByVal Value As Long)
    If Value <> 0 And Value <> 1 Then Err.Raise 380, "CalcForms", "Could not set the BackStyle property. Invalid property value."
    If mBackStyle = Value Then Exit Property
    mBackStyle = Value
    MarkDirty
End Property

' 1 left, 2 center, 3 right.
Public Property Get TextAlign() As Long
    TextAlign = mTextAlign
End Property
Public Property Let TextAlign(ByVal Value As Long)
    If Value < 1 Or Value > 3 Then Err.Raise 380, "CalcForms", "Could not set the TextAlign property. Invalid property value."
    If mTextAlign = Value Then Exit Property
    mTextAlign = Value
    MarkDirty
End Property

Friend Property Get AlignName() As String
    AlignName = Choose(mTextAlign, "left", "center", "right")
End Property

' The part of the free room that lies left of the text.
Friend Property Get AlignShare() As Single
    AlignShare = (mTextAlign - 1) / 2
End Property

' What stands in for each letter of a password box; "" shows the text.
Public Property Get MaskChar() As String
    MaskChar = mMaskChar
End Property
Public Property Let MaskChar(ByVal Value As String)
    Value = Mid$(Value, 1, 1)
    If mMaskChar = Value Then Exit Property
    mMaskChar = Value
    MarkDirty
End Property

' The text as it is drawn and as assistive technology hears it.
Friend Property Get ShownText() As String
    ShownText = mDisplayText
    If Len(mMaskChar) > 0 Then ShownText = String$(Len(mDisplayText), mMaskChar)
End Property

Public Property Get TakeFocusOnClick() As Boolean
    TakeFocusOnClick = mTakeFocusOnClick
End Property
Public Property Let TakeFocusOnClick(ByVal Value As Boolean)
    mTakeFocusOnClick = Value
End Property

' A control that looks different under the pointer sets TracksPointer: it is then painted again when
' the pointer comes and goes.
Public Property Get TracksPointer() As Boolean
    TracksPointer = mTracksPointer
End Property
Public Property Let TracksPointer(ByVal Value As Boolean)
    mTracksPointer = Value
End Property

Public Property Get PointerInside() As Boolean
    PointerInside = mPointerInside
End Property
Friend Property Let PointerInside(ByVal Value As Boolean)
    If mPointerInside = Value Then Exit Property
    mPointerInside = Value
    If mTracksPointer Then MarkDirty
End Property

Public Property Let TookKey(ByVal Value As Boolean)
    mTookKey = Value
End Property
Friend Function TakeTookKey() As Boolean
    TakeTookKey = mTookKey
    mTookKey = False
End Function

' The Frame, page or form that holds the control.
Public Property Get Container() As Object
    Set Container = mHost
End Property

' A list of the control opened or closed: the form that holds the control draws it from now on.
Public Sub NoteList(ByVal List As IOxDropDown)
    Dim Holder As Object, Form As UserForm
    Set Holder = mHost
    Do Until Holder Is Nothing
        If TypeOf Holder Is UserForm Then
            Set Form = Holder
            Form.NoteList List
            Exit Do
        End If
        Set Holder = Holder.Core.Container
    Loop
End Sub

' The ZOrder method: before every other control, or behind them.
Public Sub SendTo(ByVal Position As Variant)
    If IsMissing(Position) Then Position = 0
    ZOrder = OxNextZOrder(CLng(Position) = 0)
End Sub

Public Function CapabilityDescriptor() As String
    CapabilityDescriptor = _
        "kind=" & KindName() & _
        ";focusable=" & CStr(mFocusable) & _
        ";tabstop=" & CStr(mTabStop) & _
        ";click=" & CStr(mSupportsClick) & _
        ";pressed=" & CStr(mHasPressedVisual) & _
        ";text=" & CStr(mAcceptsTextEditing) & _
        ";paste=" & CStr(mAcceptsPaste) & _
        ";value=" & CStr(mValueEditable) & _
        ";toggle=" & CStr(mToggleable) & _
        ";accelerator=" & CStr(mAcceleratorEligible) & _
        ";default=" & CStr(mDefaultButtonEligible) & _
        ";cancel=" & CStr(mCancelButtonEligible) & _
        ";cursor=" & CStr(mMousePointer)
End Function

Friend Function KindName() As String
    Select Case mKind
        Case oxControlLabel
            KindName = "Label"
        Case oxControlTextBox
            KindName = "TextBox"
        Case oxControlCommandButton
            KindName = "CommandButton"
        Case oxControlCheckBox
            KindName = "CheckBox"
        Case oxControlListBox
            KindName = "ListBox"
        Case oxControlFrame
            KindName = "Frame"
        Case oxControlImage
            KindName = "Image"
        Case oxControlSpinButton
            KindName = "SpinButton"
        Case oxControlScrollBar
            KindName = "ScrollBar"
        Case oxControlTabStrip
            KindName = "TabStrip"
        Case oxControlMultiPage
            KindName = "MultiPage"
        Case oxControlPage
            KindName = "Page"
        Case oxControlToggleButton
            KindName = "ToggleButton"
        Case oxControlOptionButton
            KindName = "OptionButton"
        Case oxControlComboBox
            KindName = "ComboBox"
        Case oxControlOther, oxControlOtherField
            KindName = "Control"
        Case Else
            KindName = "Unknown"
    End Select
End Function

' Generic render text projected by each control (Label/CommandButton Caption,
' TextBox Text). Keeping it on the core lets the runtime read display text
' uniformly without switching on control kind.
Public Property Get DisplayText() As String
    DisplayText = mDisplayText
End Property
Public Property Let DisplayText(ByVal Value As String)
    If mDisplayText <> Value Then
        mDisplayText = Value
        BreakCaption
        MarkDirty
        If mAcceleratorEligible Or mAutoSize Then MarkInteractionDirty
    End If
End Property

Friend Property Get Accelerator() As String
    Accelerator = mAccelerator
End Property
Friend Property Let Accelerator(ByVal Value As String)
    Value = Left$(Value, 1)
    If mAccelerator = Value Then Exit Property
    mAccelerator = Value
    MarkDirty
    MarkInteractionDirty
End Property

' The place in the caption of the letter to underline, from 1: for a host whose captions mark it. 0
' underlines the first letter that is the access key, as MSForms does.
Public Property Get AcceleratorAt() As Long
    AcceleratorAt = mAcceleratorAt
End Property
Public Property Let AcceleratorAt(ByVal Value As Long)
    If mAcceleratorAt = Value Then Exit Property
    mAcceleratorAt = Value
    MarkDirty
End Property

' The place of the underlined letter in one of the measured parts, from 1, or 0. Part 0 is the whole
' caption, and the parts after it are its pieces in turn.
Friend Function UnderlinedIn(ByVal Part As Long) As Long
    Dim I As Long, At As Long
    If Len(mAccelerator) = 0 Then Exit Function
    At = mAcceleratorAt
    If At = 0 Then At = InStr(1, UCase$(mDisplayText), UCase$(mAccelerator))
    For I = 1 To Part - 1
        At = At - Len(MeasureText(I))
    Next I
    If At > 0 And At <= Len(MeasureText(Part)) Then UnderlinedIn = At
End Function

' How far the text of a list's row stands from the row's left edge, in points.
Public Property Get RowTextInset() As Single
    RowTextInset = mRowTextInset
End Property
Public Property Let RowTextInset(ByVal Value As Single)
    If mRowTextInset = Value Then Exit Property
    mRowTextInset = Value
    MarkDirty
End Property

' Whether texts stand as in the dialogs of Windows: one that is wider than its button starts at the left edge and loses
' only its end, a label's text stands two pixels higher, and the rows of a list are as low as Tahoma's in any font.
Public Property Get DialogText() As Boolean
    DialogText = mDialogText
End Property
Public Property Let DialogText(ByVal Value As Boolean)
    If mDialogText = Value Then Exit Property
    mDialogText = Value
    MarkDirty
End Property

' Font size in points (MSForms units; default 8). Part of the text-run identity, so a
' change re-measures and re-renders.
Public Property Get FontSize() As Single
    FontSize = mFontSize
End Property
Public Property Let FontSize(ByVal Value As Single)
    If mFontSize <> Value Then
        mFontSize = Value
        mFontOutOfSync = True
        MarkDirty
        If mAutoSize Then MarkInteractionDirty
    End If
End Property

' Font family name. It also takes part in the ListBox whole-row snap (row metrics differ by family).
Friend Property Get FontName() As String
    FontName = mFontName
End Property

' The control's Font object (Name, Size, Bold, ...). It mirrors this core's name and size and tells the
' core when a write changes either, so FontSize stays the single source the painters read.
Public Function FontObject() As Font
    If mFont Is Nothing Then
        Set mFont = New Font
        mFont.Attach Me
    End If
    If mFontOutOfSync Then
        mFont.Sync mFontName, mFontSize
        mFontOutOfSync = False
    End If
    Set FontObject = mFont
End Function

' The number under which the surface knows the font's name and style.
Public Function FontIdOn(ByVal Surface As Object) As Long
    If mFontId = 0 Then mFontId = Surface.FontId(mFontName, mFontStyle)
    FontIdOn = mFontId
End Function

Friend Sub NoteFontChanged(ByVal Source As Font)
    Dim Changed As Boolean, Style As Long
    Style = -Source.Bold - 2 * Source.Italic - 4 * Source.Underline - 8 * Source.Strikethrough
    If mFontStyle <> Style Then
        mFontStyle = Style
        If mAutoSize Then MarkInteractionDirty
        Changed = True
    End If
    If mFontName <> Source.Name Then
        mFontName = Source.Name
        Changed = True
    End If
    ' A size of 0 is kept by the Font object (native) but never reaches the painters.
    If CSng(Source.Size) > 0 And mFontSize <> CSng(Source.Size) Then
        mFontSize = CSng(Source.Size)
        If mAutoSize Then MarkInteractionDirty
        Changed = True
    End If
    If Not Changed Then Exit Sub
    mFontId = 0
    MarkDirty
    ' A list that takes its container's font as it comes there has no owner yet, and no height to snap.
    If mKind = oxControlListBox And Not mOwner Is Nothing Then
        Dim List As ListBox
        Set List = mOwner
        List.FontChanged
    End If
End Sub

' IControl members shared by every control (Tag, ControlTipText, HelpContextID, TabIndex).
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

Public Property Get HelpContextID() As Long
    HelpContextID = mHelpContextID
End Property
Public Property Let HelpContextID(ByVal Value As Long)
    mHelpContextID = Value
End Property

' Public TabIndex: a write moves the control to that position among its container's tab-slot controls and
' renumbers the rest (native, round 14); a value past the last slot goes last, a negative one is error 380.
Public Property Get TabIndexValue() As Integer
    TabIndexValue = mTabIndex
End Property
Public Property Let TabIndexValue(ByVal Value As Integer)
    If Value < 0 Then Err.Raise 380, "CalcForms", "Could not set the TabIndex property. Invalid property value"
    If mTabPeers Is Nothing Then
        TabIndex = Value
    Else
        mTabPeers.MoveTabIndex Me, Value
    End If
End Property

Friend Sub SetTabPeers(ByVal Peers As Controls)
    Set mTabPeers = Peers
End Sub

' Left/Top/Width/Height are held in twips (1/20 point) like MSForms: the public setters round to it.
Public Function Twips(ByVal Value As Single) As Single
    Twips = Int(Value * 20! + 0.5) / 20!
End Function

' The form's Zoom (percent) as seen through the host chain; 100 when the control has no form.
Friend Function HostZoom() As Long
    If mHost Is Nothing Then
        HostZoom = 100
    Else
        HostZoom = mHost.Zoom
    End If
End Function

' Nothing without a picture.
Public Property Get Picture() As OxPicture
    Set Picture = mPicture
End Property
Public Sub SetPicture(ByVal Value As Variant)
    Set mPicture = ReadPicture(Value)
    MarkDirty
End Sub

' fmPicturePosition, 0 to 12: where a caption's picture stands. 7 is above it, in the middle.
Public Property Get PicturePosition() As Long
    PicturePosition = mPicturePosition
End Property
Public Property Let PicturePosition(ByVal Value As Long)
    If Value < 0 Or Value > 12 Then Err.Raise 380, "CalcForms", "Could not set the PicturePosition property. Invalid property value."
    mPicturePosition = Value
    MarkDirty
End Property

' fmPictureSizeMode: 0 clip, 1 stretch, 3 zoom.
Public Property Get PictureSizeMode() As Long
    PictureSizeMode = mPictureSizeMode
End Property
Public Property Let PictureSizeMode(ByVal Value As Long)
    If Value <> 0 And Value <> 1 And Value <> 3 Then Err.Raise 380, "CalcForms", "Could not set the PictureSizeMode property. Invalid property value."
    mPictureSizeMode = Value
    MarkDirty
End Property

' fmPictureAlignment: 0 top left, 1 top right, 2 centre, 3 bottom left, 4 bottom right.
Public Property Get PictureAlignment() As Long
    PictureAlignment = mPictureAlignment
End Property
Public Property Let PictureAlignment(ByVal Value As Long)
    If Value < 0 Or Value > 4 Then Err.Raise 380, "CalcForms", "Could not set the PictureAlignment property. Invalid property value."
    mPictureAlignment = Value
    MarkDirty
End Property

Public Property Get PictureTiling() As Boolean
    PictureTiling = mPictureTiling
End Property
Public Property Let PictureTiling(ByVal Value As Boolean)
    mPictureTiling = Value
    MarkDirty
End Property

' AutoSize (MSForms): when True, the control shrink-wraps its caption — the layout pass
' derives Width/Height from the measured run plus padding before it paints. A font-size
' or caption change re-measures and re-fits.
Public Property Get AutoSize() As Boolean
    AutoSize = mAutoSize
End Property
Public Property Let AutoSize(ByVal Value As Boolean)
    If mAutoSize <> Value Then
        mAutoSize = Value
        MarkDirty
        MarkInteractionDirty
    End If
End Property

' Transient render scratch (see the field comment): the text-run id string the measure
' pre-pass stamped this frame. Not dirty-tracked — it is derived render output.
Public Property Get RunId() As String
    RunId = mRunId
End Property
Public Property Let RunId(ByVal Value As String)
    mRunId = Value
End Property

' Whether a caption goes on to another line where it does not fit.
Friend Property Get WordWrap() As Boolean
    WordWrap = mWordWrap
End Property
Friend Property Let WordWrap(ByVal Value As Boolean)
    If mWordWrap = Value Then Exit Property
    mWordWrap = Value
    BreakCaption
    MarkDirty
End Property

' A caption that may take more than one line is measured whole, as part 0, and then word by word:
' each word, each space between words and each line break is a part.
Private Sub BreakCaption()
    Select Case mKind
        Case oxControlLabel, oxControlCommandButton, oxControlCheckBox, oxControlOptionButton, oxControlToggleButton
        Case Else
            Exit Sub
    End Select
    Dim Breaks As Boolean
    Breaks = InStr(1, mDisplayText, vbCr) > 0 Or InStr(1, mDisplayText, vbLf) > 0
    If Not Breaks And Not (mWordWrap And (InStr(1, mDisplayText, " ") > 0 Or InStr(1, mDisplayText, vbTab) > 0)) Then
        DropTextParts
        Exit Sub
    End If
    Dim Parts As Collection, I As Long, Ch As String, Token As String, Space As Boolean, WasSpace As Boolean
    Set Parts = New Collection
    Parts.Add mDisplayText
    I = 1
    Do While I <= Len(mDisplayText)
        Ch = Mid$(mDisplayText, I, 1)
        If Ch = vbCr Or Ch = vbLf Then
            If Len(Token) > 0 Then Parts.Add Token
            Token = ""
            If Ch = vbCr And Mid$(mDisplayText, I + 1, 1) = vbLf Then
                Ch = vbCrLf
                I = I + 1
            End If
            Parts.Add Ch
        Else
            Space = (Ch = " " Or Ch = vbTab)
            If Len(Token) > 0 And Space <> WasSpace Then
                Parts.Add Token
                Token = ""
            End If
            Token = Token & Ch
            WasSpace = Space
        End If
        I = I + 1
    Loop
    If Len(Token) > 0 Then Parts.Add Token
    SetTextParts Parts
End Sub

' Controls with separate rows/captions supply independent text fragments. The
' form measures all fragments in its existing single batch; layout stays here
' in VBA and Rust receives only ordinary text runs.
Public Sub SetTextParts(ByVal Parts As Collection)
    Set mTextParts = Parts
    Dim Count As Long
    Count = Parts.Count
    If Count < 1 Then Count = 1
    ReDim mPartRunIds(0 To Count - 1)
    ReDim mPartWidths(0 To Count - 1)
    ReDim mPartHeights(0 To Count - 1)
End Sub

' The text is measured whole again.
Friend Sub DropTextParts()
    Set mTextParts = Nothing
End Sub

Friend Property Get MeasureTextCount() As Long
    If Not mTextParts Is Nothing Then
        MeasureTextCount = mTextParts.Count
    ElseIf Len(mDisplayText) > 0 Or mKind = oxControlTextBox Or mKind = oxControlOtherField Then
        MeasureTextCount = 1
    End If
End Property

Friend Function MeasureText(ByVal Index As Long) As String
    If mTextParts Is Nothing Then
        MeasureText = ShownText
    Else
        MeasureText = CStr(mTextParts.Item(Index + 1))
    End If
End Function

Friend Sub SetMeasuredText(ByVal Index As Long, ByVal Id As String, _
        ByVal W As Single, ByVal H As Single, ByVal CaretStops As String)
    If Not mTextParts Is Nothing Then
        mPartRunIds(Index) = Id
        mPartWidths(Index) = W
        mPartHeights(Index) = H
    End If
    If Index = 0 Then
        mRunId = Id
        mMeasuredWidth = W
        mMeasuredHeight = H
        mCaretStopsMilliPtCsv = CaretStops
    End If
End Sub

Public Function TextPartRunId(ByVal Index As Long) As String
    TextPartRunId = mPartRunIds(Index)
End Function

Public Function TextPartWidth(ByVal Index As Long) As Single
    TextPartWidth = mPartWidths(Index)
End Function

Public Function TextPartHeight(ByVal Index As Long) As Single
    TextPartHeight = mPartHeights(Index)
End Function

' Render-internal geometry write for the AutoSize layout pass: set Width/Height WITHOUT
' MarkDirty, because shrink-wrap bounds are render-DERIVED, not user/handler state.
' Routing them through the dirty channel would leave the control dirty after every render,
' so the runtime's sync_properties would see a phantom dirty for an untouched AutoSize
' control. (Mirrors how RunId is set — render output, not tracked state.)
Public Sub SetAutoSizeBounds(ByVal NewWidth As Single, ByVal NewHeight As Single)
    If mWidth <> NewWidth Or mHeight <> NewHeight Then
        mWidth = NewWidth
        mHeight = NewHeight
        MarkInteractionDirty
    End If
End Sub

' Transient render scratch: the caption's measured size (points), set by the measure
' pre-pass, read by the AutoSize layout pass.
Public Property Get MeasuredWidth() As Single
    MeasuredWidth = mMeasuredWidth
End Property
Public Property Let MeasuredWidth(ByVal Value As Single)
    mMeasuredWidth = Value
End Property
Public Property Get MeasuredHeight() As Single
    MeasuredHeight = mMeasuredHeight
End Property
Public Property Let MeasuredHeight(ByVal Value As Single)
    mMeasuredHeight = Value
End Property

Public Property Get CaretStopsMilliPtCsv() As String
    CaretStopsMilliPtCsv = mCaretStopsMilliPtCsv
End Property
Public Property Let CaretStopsMilliPtCsv(ByVal Value As String)
    mCaretStopsMilliPtCsv = Value
End Property

' Stable, control-derived scene identity (the kernel's NodeId). Assigned once by
' the container at Add time and never reused, so a repaint diffs by identity rather
' than array position. The form/root is always node 0; controls intern nonzero ids.
Public Property Get NodeId() As Long
    NodeId = mNodeId
End Property
Public Property Let NodeId(ByVal Value As Long)
    mNodeId = Value
End Property

' --- Appearance band (owned in VBA; the kernel never sees control appearance) ---
' Colors are CalcForms 0xRRGGBB Longs, or oxColorAuto to defer to the theme. (The
' OLE_COLOR 0x80000000 system-index form and Surface.ResolveSysColor land with the
' system-color crossing; until then the classic theme supplies concrete colors.)
Public Property Get BackColor() As Long
    BackColor = mBackColor
End Property
Public Property Let BackColor(ByVal Value As Long)
    If mBackColor <> Value Then
        mBackColor = Value
        MarkDirty
    End If
End Property

Public Property Get ForeColor() As Long
    ForeColor = mForeColor
End Property
Public Property Let ForeColor(ByVal Value As Long)
    If mForeColor <> Value Then
        mForeColor = Value
        MarkDirty
    End If
End Property

Public Property Get BorderColor() As Long
    BorderColor = mBorderColor
End Property
Public Property Let BorderColor(ByVal Value As Long)
    If mBorderColor <> Value Then
        mBorderColor = Value
        MarkDirty
    End If
End Property

' The colors as the controls' own properties give them: MSForms' default until one is set.
Public Property Get BackColorValue() As Long
    BackColorValue = mBackColor
    If mBackColor <> oxColorAuto Then Exit Property
    Select Case mKind
        Case oxControlTextBox, oxControlListBox, oxControlComboBox, oxControlOtherField: BackColorValue = &H80000005
        Case Else: BackColorValue = &H8000000F
    End Select
End Property

Public Property Get ForeColorValue() As Long
    ForeColorValue = mForeColor
    If mForeColor <> oxColorAuto Then Exit Property
    Select Case mKind
        Case oxControlTextBox, oxControlListBox, oxControlComboBox, oxControlOtherField: ForeColorValue = &H80000008
        Case Else: ForeColorValue = &H80000012
    End Select
End Property

Public Property Get BorderColorValue() As Long
    BorderColorValue = mBorderColor
    If mBorderColor = oxColorAuto Then BorderColorValue = &H80000006
End Property

Public Property Get SpecialEffect() As fmSpecialEffect
    SpecialEffect = mSpecialEffect
End Property
Public Property Let SpecialEffect(ByVal Value As fmSpecialEffect)
    If mSpecialEffect <> Value Then
        mSpecialEffect = Value
        MarkDirty
    End If
End Property

Public Property Get BorderStyle() As fmBorderStyle
    BorderStyle = mBorderStyle
End Property
Public Property Let BorderStyle(ByVal Value As fmBorderStyle)
    If mBorderStyle <> Value Then
        mBorderStyle = Value
        MarkDirty
    End If
End Property

' Transient pressed visual (see the field comment). Set by OxInteractionManager on mouse-down
' inside a pressable control and cleared on the matching up. A change is render-affecting, so it
' marks the control dirty (guarded so a no-op write does not invalidate).
Public Property Get Pressed() As Boolean
    Pressed = mPressed
End Property
Public Property Let Pressed(ByVal Value As Boolean)
    If mPressed <> Value Then
        mPressed = Value
        MarkDirty
    End If
End Property

Public Property Get Dirty() As Boolean
    Dirty = mDirty
End Property

Public Sub ClearDirty()
    mDirty = False
End Sub

' The number of its form's set of invalidated controls that this control was last put in.
Friend Property Get InvalidatedSet() As Long
    InvalidatedSet = mInvalidatedSet
End Property
Friend Property Let InvalidatedSet(ByVal Value As Long)
    mInvalidatedSet = Value
End Property

' Flag the control as needing repaint and notify the host (if bound). Render
' affecting setters above call this; the runtime drains host invalidations.
Public Sub MarkDirty()
    mDirty = True
    If Not mHost Is Nothing Then
        mHost.OnControlInvalidated mOwner
    End If
End Sub

' A container passes a child's change up as the child's own, so that only the child is painted again.
' A child that was never painted has no place in the scene yet: then the container is painted.
Friend Sub PassInvalidated(ByVal Child As IOxControl)
    If mHost Is Nothing Or Child.Core.PaintParentId = 0 Then
        MarkDirty
    Else
        mHost.OnControlInvalidated Child
    End If
End Sub

' Every container around the control scrolls so far that it is in view.
Friend Sub ShowInContainers()
    Dim Owner As IOxControlContainer
    If mHost Is Nothing Then Exit Sub
    Set Owner = mHost
    Owner.ShowControl mOwner
End Sub

' The SetFocus method of every control.
Public Sub SetFocus()
    If mHost Is Nothing Then Err.Raise 91, "CalcForms", "The control is not on a form"
    mHost.OnFocusRequested mOwner
End Sub

' --- The clipboard, for Copy, Cut, Paste and CanPaste in code ---
' It is the clipboard of MSForms.DataObject, so the host decides whether that is the person's own.
Public Sub PutOnClipboard(ByVal Text As String)
    Dim Data As Object
    Set Data = CreateObject(OX_DATA_OBJECT)
    Data.SetText Text
    Data.PutInClipboard
End Sub

' A box of one line takes what comes before the first line end (Excel 16.0.20729).
Public Function FirstLine(ByVal Text As String) As String
    Dim At As Long
    FirstLine = Text
    At = InStr(FirstLine, vbCr)
    If At > 0 Then FirstLine = Left$(FirstLine, At - 1)
    At = InStr(FirstLine, vbLf)
    If At > 0 Then FirstLine = Left$(FirstLine, At - 1)
End Function

' False when the clipboard holds no text.
Public Function TakeFromClipboard(ByRef Text As String) As Boolean
    Dim Data As Object
    Set Data = CreateObject(OX_DATA_OBJECT)
    Data.GetFromClipboard
    If Not Data.GetFormat(1) Then Exit Function
    Text = Data.GetText(1)
    TakeFromClipboard = True
End Function

' False while the focus is outside the Frame or MultiPage page whose active control this is: such a
' control had no Exit, so it still counts as entered, but shows no caret or focus line.
Public Property Get FocusShown() As Boolean
    FocusShown = mFocusShown
End Property
Public Property Let FocusShown(ByVal Value As Boolean)
    If mFocusShown <> Value Then
        mFocusShown = Value
        MarkDirty
    End If
End Property

' The name of the control that last had the focus inside this container.
Friend Property Get ActiveChild() As String
    ActiveChild = mActiveChild
End Property
Friend Property Let ActiveChild(ByVal Value As String)
    mActiveChild = Value
End Property

' RowSource and ControlSource (Excel 16.0.20625, DNA Calc dc-3ir9d f6-values): the control follows
' its cells while the form is loaded. A source that cannot be read raises 380 and changes nothing.
Public Property Get RowSource() As String
    RowSource = mRowSource
End Property
Public Property Let RowSource(ByVal Value As String)
    Dim Cells As Variant, Bound As IOxCellBound
    If Len(Value) > 0 Then
        If Not ReadCells(Value, Cells) Then RaiseBadSource "RowSource"
    End If
    mRowSource = Value
    Set Bound = mOwner
    Bound.TakeRows Cells
End Property

Public Property Get ControlSource() As String
    ControlSource = mControlSource
End Property
Public Property Let ControlSource(ByVal Value As String)
    Dim Cell As Variant
    If Len(Value) > 0 Then
        If Not ReadCells(Value, Cell) Then RaiseBadSource "ControlSource"
    End If
    mControlSource = Value
    mCellSeen = False
    If Len(Value) > 0 Then FollowCell Cell
End Property

Private Sub RaiseBadSource(ByVal Name As String)
    Err.Raise 380, "CalcForms", "Could not set the " & Name & " property. Invalid property value."
End Sub

' The sources of a saved form. Cells that cannot be read are no error there.
Public Sub LoadSources(ByVal Rows As String, ByVal Cell As String)
    mRowSource = Rows
    mControlSource = Cell
    mCellSeen = False
    FollowCells
End Sub

' Its cells went elsewhere, with rows or columns that were inserted or deleted: they have what they had.
Public Sub MoveSources(ByVal Rows As String, ByVal Cell As String)
    mRowSource = Rows
    mControlSource = Cell
End Sub

' Bring the rows and the value up to date with their cells.
Public Sub FollowCells()
    Dim Cells As Variant, Bound As IOxCellBound
    If mFollowing Or (Len(mRowSource) = 0 And Len(mControlSource) = 0) Then Exit Sub
    mFollowing = True
    If Len(mRowSource) > 0 Then
        If ReadCells(mRowSource, Cells) Then
            Set Bound = mOwner
            Bound.TakeRows Cells
        End If
    End If
    If Len(mControlSource) > 0 Then
        If ReadCells(mControlSource, Cells) Then
            If FollowCell(Cells) And mHost.RaisesEvents() Then
                Set Bound = mOwner
                mFollowing = False
                Bound.RaiseChange
            End If
        End If
    End If
    mFollowing = False
End Sub

Private Function FollowCell(ByVal Value As Variant) As Boolean
    Dim Bound As IOxCellBound, Text As String
    If IsArray(Value) Then Value = Value(LBound(Value, 1), LBound(Value, 2))
    If IsError(Value) Then Exit Function
    Text = Value & ""
    If mCellSeen And mCellText = Text Then Exit Function
    mCellSeen = True
    mCellText = Text
    Set Bound = mOwner
    FollowCell = Bound.TakeCell(Value)
End Function

' The person changed the control: its cell takes the value, before BeforeUpdate.
Friend Sub UpdateCell()
    Dim Bound As IOxCellBound, Value As Variant
    If Len(mControlSource) = 0 Then Exit Sub
    Set Bound = mOwner
    Value = Bound.CellValue
    mCellSeen = True
    mCellText = Value & ""
    If Not mHost Is Nothing Then mHost.WriteCells mControlSource, Value
End Sub

Public Property Get Changed() As Boolean
    Changed = mChanged
End Property
Public Property Let Changed(ByVal Value As Boolean)
    mChanged = Value
End Property

' A control on a worksheet: its cell takes every new value at once, also one that code sets.
Public Property Get CellAtOnce() As Boolean
    CellAtOnce = mCellAtOnce
End Property
Public Property Let CellAtOnce(ByVal Value As Boolean)
    mCellAtOnce = Value
End Property

' The control has a new value, and its Change event comes next.
Public Sub KeepCell()
    Dim Bound As IOxCellBound
    If Not mFollowing Then mChanged = True
    If mFollowing Or Not mCellAtOnce Or Len(mControlSource) = 0 Then Exit Sub
    Set Bound = mOwner
    If mCellSeen And mCellText = Bound.CellValue & "" Then Exit Sub
    UpdateCell
End Sub

Friend Function ReadCells(ByVal Address As String, ByRef Value As Variant) As Boolean
    ReadCells = PassReadCells(Address, False, Value)
End Function

' The row above the RowSource, for column heads. Empty without one.
Friend Function HeadCells() As Variant
    Dim Value As Variant
    If Len(mRowSource) = 0 Then Exit Function
    If PassReadCells(mRowSource, True, Value) Then HeadCells = Value
End Function

' What a control on a worksheet has beside the members of its class: the sheet answers for it, as Excel does.
' A control on a form has none of them.
Friend Function SheetValue(ByVal Member As String) As Variant
    Dim Value As Variant
    AskSheet Member, vbGet, Value
    If IsObject(Value) Then Set SheetValue = Value Else SheetValue = Value
End Function

Friend Sub PutSheetValue(ByVal Member As String, ByVal Value As Variant)
    AskSheet Member, vbLet, Value
End Sub

Friend Sub CallSheet(ByVal Member As String)
    Dim Value As Variant
    AskSheet Member, vbMethod, Value
End Sub

Private Sub AskSheet(ByVal Member As String, ByVal Kind As Long, ByRef Value As Variant)
    Dim Form As UserForm, Done As Boolean
    If Not mHost Is Nothing Then
        If TypeOf mHost Is UserForm Then
            Set Form = mHost
            Form.AskSheet mName, Member, Kind, Value, Done
            If Done Then Exit Sub
            If IsArray(Value) Then Err.Raise Value(0), "CalcForms", Value(1)
        End If
    End If
    Err.Raise 438, "CalcForms", "Object doesn't support this property or method"
End Sub

Friend Function PassReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant) As Boolean
    If Not mHost Is Nothing Then PassReadCells = mHost.ReadCells(Address, Heads, Value)
End Function

Friend Function PassWriteCells(ByVal Address As String, ByVal Value As Variant) As Boolean
    If Not mHost Is Nothing Then PassWriteCells = mHost.WriteCells(Address, Value)
End Function

Friend Function PassRaisesEvents() As Boolean
    If Not mHost Is Nothing Then PassRaisesEvents = mHost.RaisesEvents()
End Function

Friend Function PassFormControls() As Controls
    If Not mHost Is Nothing Then Set PassFormControls = mHost.FormControls()
End Function

Friend Function AllocateNodeId() As Long
    If mHost Is Nothing Then Err.Raise 91, "CalcForms", "Container has no form host"
    AllocateNodeId = mHost.AllocateNodeId()
End Function

Friend Sub PassFocusRequest(ByVal Child As IOxControl)
    If mHost Is Nothing Then Err.Raise 91, "CalcForms", "The control is not on a form"
    mHost.OnFocusRequested Child
End Sub

' Flag routing/tab/cursor/activation caches as stale without implying the pixels changed.
Public Sub MarkInteractionDirty()
    If Not mHost Is Nothing Then
        mHost.OnInteractionInvalidated mOwner
    End If
End Sub
