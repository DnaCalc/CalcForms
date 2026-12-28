Option Explicit

' CalcForms object-model shared declarations and the control factory.
'
' This module is the single extension point for intrinsic controls: adding a new
' control means writing one class module that Implements IOxControl and adding one
' Case to OxKindFromProgId/OxCreateControl. Nothing else in the framework changes. See
' docs/specs/RENDERING_ARCHITECTURE.md (§5) for the authoring recipe.
'
' The public creation surface is Forms 2.0: callers use Controls.Add with a ProgID
' ("Forms.Label.1"). OxControlKind below is CalcForms-INTERNAL machinery (it drives
' OxControlCore's per-kind appearance defaults and the ProgID->class factory); VBA authors
' never name it.

Public Enum OxControlKind
    oxControlLabel = 0
    oxControlTextBox = 1
    oxControlCommandButton = 2
    oxControlCheckBox = 3
    oxControlListBox = 4
    oxControlFrame = 5
    oxControlImage = 6
    oxControlSpinButton = 7
    oxControlToggleButton = 8
    oxControlOptionButton = 9
    oxControlComboBox = 10
    oxControlScrollBar = 11
    oxControlTabStrip = 12
    oxControlMultiPage = 13
    oxControlPage = 14
    oxControlOther = 15 ' of another library (Controls.AddControl)
    oxControlOtherField = 16 ' the same, with a text that the person types; it has EnteredByTab
End Enum

' The constants of the Forms 2.0 library, all as its type library declares them
' (fm20_typelib_facts.v1.json, oxforms-jbjp.2). VBA owns the SpecialEffect -> generic EdgeEffect
' mapping; the Rust kernel only knows the generic edge (it never learns "TextBox").
Public Enum fmDropEffect
    fmDropEffectNone = 0
    fmDropEffectCopy = 1
    fmDropEffectMove = 2
    fmDropEffectCopyOrMove = 3
End Enum

Public Enum fmAction
    fmActionCut = 0
    fmActionCopy = 1
    fmActionPaste = 2
    fmActionDragDrop = 3
End Enum

Public Enum fmMode
    fmModeInherit = -2
    fmModeOn = -1
    fmModeOff = 0
End Enum

Public Enum fmMousePointer
    fmMousePointerDefault = 0
    fmMousePointerArrow = 1
    fmMousePointerCross = 2
    fmMousePointerIBeam = 3
    fmMousePointerSizeNESW = 6
    fmMousePointerSizeNS = 7
    fmMousePointerSizeNWSE = 8
    fmMousePointerSizeWE = 9
    fmMousePointerUpArrow = 10
    fmMousePointerHourGlass = 11
    fmMousePointerNoDrop = 12
    fmMousePointerAppStarting = 13
    fmMousePointerHelp = 14
    fmMousePointerSizeAll = 15
    fmMousePointerCustom = 99
End Enum

Public Enum fmScrollBars
    fmScrollBarsNone = 0
    fmScrollBarsHorizontal = 1
    fmScrollBarsVertical = 2
    fmScrollBarsBoth = 3
End Enum

Public Enum fmScrollAction
    fmScrollActionNoChange = 0
    fmScrollActionLineUp = 1
    fmScrollActionLineDown = 2
    fmScrollActionPageUp = 3
    fmScrollActionPageDown = 4
    fmScrollActionBegin = 5
    fmScrollActionEnd = 6
    _fmScrollActionAbsoluteChange = 7
    fmScrollActionPropertyChange = 8
    fmScrollActionControlRequest = 9
    fmScrollActionFocusRequest = 10
End Enum

Public Enum fmCycle
    fmCycleAllForms = 0
    fmCycleCurrentForm = 2
End Enum

Public Enum fmZOrder
    fmZOrderFront = 0
    fmZOrderBack = 1
End Enum

Public Enum fmBorderStyle
    fmBorderStyleNone = 0
    fmBorderStyleSingle = 1
End Enum

Public Enum fmTextAlign
    fmTextAlignLeft = 1
    fmTextAlignCenter = 2
    fmTextAlignRight = 3
End Enum

Public Enum fmAlignment
    fmAlignmentLeft = 0
    fmAlignmentRight = 1
End Enum

Public Enum fmBorders
    fmBordersNone = 0
    fmBordersBox = 1
    fmBordersLeft = 2
    fmBordersTop = 3
End Enum

Public Enum fmBackStyle
    fmBackStyleTransparent = 0
    fmBackStyleOpaque = 1
End Enum

Public Enum fmButtonStyle
    fmButtonStylePushButton = 0
    fmButtonStyleToggleButton = 1
End Enum

Public Enum fmPicPosition
    fmPicPositionCenter = 0
    fmPicPositionTopLeft = 1
    fmPicPositionTopCenter = 2
    fmPicPositionTopRight = 3
    fmPicPositionCenterLeft = 4
    fmPicPositionCenterRight = 5
    fmPicPositionBottomLeft = 6
    fmPicPositionBottomCenter = 7
    fmPicPositionBottomRight = 8
End Enum

Public Enum fmVerticalScrollBarSide
    fmVerticalScrollBarSideRight = 0
    fmVerticalScrollBarSideLeft = 1
End Enum

Public Enum fmLayoutEffect
    fmLayoutEffectNone = 0
    fmLayoutEffectInitiate = 1
    _fmLayoutEffectRespond = 2
End Enum

Public Enum fmSpecialEffect
    fmSpecialEffectFlat = 0
    fmSpecialEffectRaised = 1
    fmSpecialEffectSunken = 2
    fmSpecialEffectEtched = 3
    fmSpecialEffectBump = 6
End Enum

Public Enum fmDragState
    fmDragStateEnter = 0
    fmDragStateLeave = 1
    fmDragStateOver = 2
End Enum

Public Enum fmPictureSizeMode
    fmPictureSizeModeClip = 0
    fmPictureSizeModeStretch = 1
    fmPictureSizeModeZoom = 3
End Enum

Public Enum fmPictureAlignment
    fmPictureAlignmentTopLeft = 0
    fmPictureAlignmentTopRight = 1
    fmPictureAlignmentCenter = 2
    fmPictureAlignmentBottomLeft = 3
    fmPictureAlignmentBottomRight = 4
End Enum

Public Enum fmButtonEffect
    fmButtonEffectFlat = 0
    fmButtonEffectSunken = 2
End Enum

Public Enum fmOrientation
    fmOrientationAuto = -1
    fmOrientationVertical = 0
    fmOrientationHorizontal = 1
End Enum

Public Enum fmSnapPoint
    fmSnapPointTopLeft = 0
    fmSnapPointTopCenter = 1
    fmSnapPointTopRight = 2
    fmSnapPointCenterLeft = 3
    fmSnapPointCenter = 4
    fmSnapPointCenterRight = 5
    fmSnapPointBottomLeft = 6
    fmSnapPointBottomCenter = 7
    fmSnapPointBottomRight = 8
End Enum

Public Enum fmPicturePosition
    fmPicturePositionLeftTop = 0
    fmPicturePositionLeftCenter = 1
    fmPicturePositionLeftBottom = 2
    fmPicturePositionRightTop = 3
    fmPicturePositionRightCenter = 4
    fmPicturePositionRightBottom = 5
    fmPicturePositionAboveLeft = 6
    fmPicturePositionAboveCenter = 7
    fmPicturePositionAboveRight = 8
    fmPicturePositionBelowLeft = 9
    fmPicturePositionBelowCenter = 10
    fmPicturePositionBelowRight = 11
    fmPicturePositionCenter = 12
End Enum

Public Enum fmDisplayStyle
    fmDisplayStyleText = 1
    fmDisplayStyleList = 2
    fmDisplayStyleCombo = 3
    fmDisplayStyleCheckBox = 4
    fmDisplayStyleOptionButton = 5
    fmDisplayStyleToggle = 6
    fmDisplayStyleDropList = 7
End Enum

Public Enum fmShowListWhen
    fmShowListWhenNever = 0
    fmShowListWhenButton = 1
    fmShowListWhenFocus = 2
    fmShowListWhenAlways = 3
End Enum

Public Enum fmShowDropButtonWhen
    fmShowDropButtonWhenNever = 0
    fmShowDropButtonWhenFocus = 1
    fmShowDropButtonWhenAlways = 2
End Enum

Public Enum fmMultiSelect
    fmMultiSelectSingle = 0
    fmMultiSelectMulti = 1
    fmMultiSelectExtended = 2
End Enum

Public Enum fmListStyle
    fmListStylePlain = 0
    fmListStyleOption = 1
End Enum

Public Enum fmEnterFieldBehavior
    fmEnterFieldBehaviorSelectAll = 0
    fmEnterFieldBehaviorRecallSelection = 1
End Enum

Public Enum fmDragBehavior
    fmDragBehaviorDisabled = 0
    fmDragBehaviorEnabled = 1
End Enum

Public Enum fmMatchEntry
    fmMatchEntryFirstLetter = 0
    fmMatchEntryComplete = 1
    fmMatchEntryNone = 2
End Enum

Public Enum fmDropButtonStyle
    fmDropButtonStylePlain = 0
    fmDropButtonStyleArrow = 1
    fmDropButtonStyleEllipsis = 2
    fmDropButtonStyleReduce = 3
End Enum

Public Enum fmStyle
    fmStyleDropDownCombo = 0
    fmStyleDropDownList = 2
End Enum

Public Enum fmTabOrientation
    fmTabOrientationTop = 0
    fmTabOrientationBottom = 1
    fmTabOrientationLeft = 2
    fmTabOrientationRight = 3
End Enum

Public Enum fmTabStyle
    fmTabStyleTabs = 0
    fmTabStyleButtons = 1
    fmTabStyleNone = 2
End Enum

Public Enum fmIMEMode
    fmIMEModeNoControl = 0
    fmIMEModeOn = 1
    fmIMEModeOff = 2
    fmIMEModeDisable = 3
    fmIMEModeHiragana = 4
    fmIMEModeKatakana = 5
    fmIMEModeKatakanaHalf = 6
    fmIMEModeAlphaFull = 7
    fmIMEModeAlpha = 8
    fmIMEModeHangulFull = 9
    fmIMEModeHangul = 10
    fmIMEModeHanziFull = 11
    fmIMEModeHanzi = 12
End Enum

Public Enum fmTransitionEffect
    fmTransitionEffectNone = 0
    fmTransitionEffectCoverUp = 1
    fmTransitionEffectCoverRightUp = 2
    fmTransitionEffectCoverRight = 3
    fmTransitionEffectCoverRightDown = 4
    fmTransitionEffectCoverDown = 5
    fmTransitionEffectCoverLeftDown = 6
    fmTransitionEffectCoverLeft = 7
    fmTransitionEffectCoverLeftUp = 8
    fmTransitionEffectPushUp = 9
    fmTransitionEffectPushRight = 10
    fmTransitionEffectPushDown = 11
    fmTransitionEffectPushLeft = 12
End Enum

Public Enum fmListBoxStyles
    _fmListBoxStylesNone = 0
    _fmListBoxStylesListBox = 1
    _fmListBoxStylesComboBox = 2
End Enum

Public Enum fmRepeatDirection
    _fmRepeatDirectionHorizontal = 0
    _fmRepeatDirectionVertical = 1
End Enum

Public Enum fmEnAutoSize
    _fmEnAutoSizeNone = 0
    _fmEnAutoSizeHorizontal = 1
    _fmEnAutoSizeVertical = 2
    _fmEnAutoSizeBoth = 3
End Enum

' Sentinel for the BackColor/ForeColor/BorderColor band meaning "no explicit
' override; resolve from the theme at paint time". Distinct from any 0xRRGGBB
' value and from the 0x80000000 OLE_COLOR system-index flag.
Public Const oxColorAuto As Long = -1

' The CalcForms.Surface.MeasureBatch wire contract (oxforms-98v): ONE VBA->Rust crossing
' measures every text run a frame needs. A request and a result are typed records, so the
' free-form caption rides as a native String field (never packed/escaped/length-prefixed)
' and the metrics return as typed Longs (no VBA-side string parsing). The field order and
' kinds MUST match the Rust-side VbaRecordLayouts in
' crates/calcforms-calcvba-adapter/src/surface.rs; the VBA library and the renderer are
' co-versioned, so the two layouts change together in one commit (no on-wire versioning).
' Underlined is the place of the letter to underline, from 1, or 0. Metrics are 1/1000 pt integers. RunId is the content-hash u64 as a decimal token (it does
' not fit a Long), which VBA re-emits verbatim into the patch's DrawText run.
Public Type OxMeasureRequest
    FontId As Long
    SizeMilliPt As Long
    Caption As String
    Underlined As Long
    FontEmRounding As Long
End Type

Public Type OxMeasureResult
    RunId As String
    AdvanceMilliPt As Long
    AscentMilliPt As Long
    DescentMilliPt As Long
    LineGapMilliPt As Long
    CaretStopsMilliPtCsv As String
End Type

Private gOxProfileChecked As Boolean
Private gOxAuditChecked As Boolean
Private gOxAuditEnabled As Boolean
Private gOxProfileEnabled As Boolean
Private gOxProfileSurface As Object

' The last place that a ZOrder method gave in front of, and behind, all other controls.
Private mFrontZ As Long

Public Function OxNextZOrder(ByVal ToFront As Boolean) As Long
    mFrontZ = mFrontZ + 1
    OxNextZOrder = mFrontZ
    If Not ToFront Then OxNextZOrder = -mFrontZ
End Function

' Map a Forms 2.0 control ProgID ("Forms.Label.1") to the internal kind. Unknown -> -1.
' Case-insensitive, like real MSForms Controls.Add. The currently implemented intrinsic
' subset is Label, TextBox, CommandButton, CheckBox, OptionButton, ListBox, ComboBox,
' Frame, Image, SpinButton, ScrollBar, TabStrip, MultiPage/Page, and ToggleButton.
Public Function OxKindFromProgId(ByVal ProgId As String) As OxControlKind
    Select Case LCase$(ProgId)
        Case "forms.label.1"
            OxKindFromProgId = oxControlLabel
        Case "forms.textbox.1"
            OxKindFromProgId = oxControlTextBox
        Case "forms.commandbutton.1"
            OxKindFromProgId = oxControlCommandButton
        Case "forms.checkbox.1"
            OxKindFromProgId = oxControlCheckBox
        Case "forms.listbox.1"
            OxKindFromProgId = oxControlListBox
        Case "forms.combobox.1"
            OxKindFromProgId = oxControlComboBox
        Case "forms.frame.1"
            OxKindFromProgId = oxControlFrame
        Case "forms.image.1"
            OxKindFromProgId = oxControlImage
        Case "forms.spinbutton.1"
            OxKindFromProgId = oxControlSpinButton
        Case "forms.scrollbar.1"
            OxKindFromProgId = oxControlScrollBar
        Case "forms.tabstrip.1"
            OxKindFromProgId = oxControlTabStrip
        Case "forms.multipage.1"
            OxKindFromProgId = oxControlMultiPage
        Case "forms.togglebutton.1"
            OxKindFromProgId = oxControlToggleButton
        Case "forms.optionbutton.1"
            OxKindFromProgId = oxControlOptionButton
        Case Else
            OxKindFromProgId = -1
    End Select
End Function

' Create an unparented control for a Forms 2.0 ProgID with its Name assigned. The caller
' (Controls.Add) registers it on the form afterwards. Returns Nothing for an unknown ProgID.
' Makes the controls of another library; see OxReducer.KnowControls.
Public gOxOtherControls As IOxControlMaker

Public Sub CheckMousePointer(ByVal Value As Long)
    If (Value < 0 Or Value > 15) And Value <> fmMousePointerCustom Then Err.Raise 380, "CalcForms", "Could not set the MousePointer property. Invalid property value.  Enter a value between 0 and 15."
End Sub

' The picture that a property was given, or Nothing.
Public Function ReadPicture(ByVal Value As Variant) As OxPicture
    Dim Reader As OxPicture
    Set Reader = New OxPicture
    Set ReadPicture = Reader.Read(Value)
End Function

' MouseIcon, and Picture of all but forms, frames and images, give a picture without an image, never Nothing (Excel 16.0.20729).
Public Function SomePicture(ByVal Picture As OxPicture) As OxPicture
    Set SomePicture = Picture
    If Picture Is Nothing Then Set SomePicture = New OxPicture
End Function

' The picture that a MouseIcon property was given: an icon or a cursor.
Public Function ReadMouseIcon(ByVal Value As Variant) As OxPicture
    Set ReadMouseIcon = ReadPicture(Value)
    If ReadMouseIcon Is Nothing Then Exit Function
    If ReadMouseIcon.Kind <> 3 Then Err.Raise 485, "CalcForms", "Could not set the MouseIcon property. The picture type is not valid."
End Function

Public Function OxCreateControl(ByVal ProgId As String, ByVal Name As String) As IOxControl
    Dim Control As IOxControl

    Select Case OxKindFromProgId(ProgId)
        Case oxControlLabel
            Set Control = New Label
        Case oxControlTextBox
            Set Control = New TextBox
        Case oxControlCommandButton
            Set Control = New CommandButton
        Case oxControlCheckBox
            Set Control = New CheckBox
        Case oxControlListBox
            Set Control = New ListBox
        Case oxControlComboBox
            Set Control = New ComboBox
        Case oxControlFrame
            Set Control = New Frame
        Case oxControlImage
            Set Control = New Image
        Case oxControlSpinButton
            Set Control = New SpinButton
        Case oxControlScrollBar
            Set Control = New ScrollBar
        Case oxControlTabStrip
            Set Control = New TabStrip
        Case oxControlMultiPage
            Set Control = New MultiPage
        Case oxControlToggleButton
            Set Control = New ToggleButton
        Case oxControlOptionButton
            Set Control = New OptionButton
        Case Else
            If Not gOxOtherControls Is Nothing Then Set Control = gOxOtherControls.MakeControl(ProgId)
    End Select

    If Not Control Is Nothing Then
        Control.Core.Name = Name
    End If

    Set OxCreateControl = Control
End Function

' Profiling-only phase marker for W009 performance attribution. Normal runs do
' not cross to Rust at all; the ignored perf harness opts in with
' CALCFORMS_PROFILE_TIMINGS.
Public Function OxProfileEnabled() As Boolean
    If Not gOxProfileChecked Then
        gOxProfileEnabled = OxSwitchIsSet("CALCFORMS_PROFILE_TIMINGS")
        gOxProfileChecked = True
    End If
    OxProfileEnabled = gOxProfileEnabled
End Function

' Test-only audit of the invalidation prediction: when CALCFORMS_AUDIT_INVALIDATION is set,
' every incremental UserForm.Render is followed by a full re-render of every control, and a
' resident scene that differs from the incrementally patched one is reported through
' Surface.ProfileMark as "audit-stale:..." (a dirty link some setter did not follow).
Public Function OxAuditEnabled() As Boolean
    If Not gOxAuditChecked Then
        gOxAuditEnabled = OxSwitchIsSet("CALCFORMS_AUDIT_INVALIDATION")
        gOxAuditChecked = True
    End If
    OxAuditEnabled = gOxAuditEnabled
End Function

Private Function OxSwitchIsSet(ByVal Name As String) As Boolean
    Dim Surface As Object
    Set Surface = CreateObject("CalcForms.Surface")
    OxSwitchIsSet = Surface.SwitchIsSet(Name)
End Function

Public Sub OxProfileMark(ByVal Name As String)
    If Not OxProfileEnabled() Then Exit Sub
    If gOxProfileSurface Is Nothing Then
        Set gOxProfileSurface = CreateObject("CalcForms.Surface")
    End If
    gOxProfileSurface.ProfileMark (Name)
End Sub
