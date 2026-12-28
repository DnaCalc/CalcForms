Option Explicit
Implements IOxControlHost
Implements IOxControlContainer

Public Event Click()
Public Event DblClick(ByVal Cancel As ReturnBoolean)
Public Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
' The form gets the keys while no control has the focus.
Public Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
Public Event KeyPress(ByVal KeyAscii As ReturnInteger)
Public Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)

' For OxInteractionManager, which moves the focus and sets Accepted. The form keeps no reference to it.
Public Event FocusRequested(ByVal Control As IOxControl, ByRef Accepted As Boolean, ByRef Kept As Boolean)

' The host's cells for RowSource and ControlSource. The handler sets Done when it could.
' Heads asks for the row above the address instead, for column heads.
Public Event ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant, ByRef Done As Boolean)
Public Event WriteCells(ByVal Address As String, ByVal Value As Variant, ByRef Done As Boolean)
' A control on a worksheet has members of the sheet's: Kind is that of CallByName. Without Done, Value may be an array of
' the error's number and text.
Public Event SheetMember(ByVal Control As String, ByVal Member As String, ByVal Kind As Long, ByRef Value As Variant, ByRef Done As Boolean)
Public Event Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)

Friend Sub OnClick()
    RaiseEvent Click
End Sub

Friend Sub OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseMove(Button, Shift, X, Y)
End Sub

Friend Sub OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

' The key as the handler left it: 0 when the handler took it.
Friend Function OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyDown(Key, Shift)
    OnKeyDown = Key.Value
End Function

Friend Sub OnKeyPress(ByVal KeyAscii As Integer)
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyAscii
    RaiseEvent KeyPress(Key)
End Sub

Friend Sub OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer)
    Dim Key As ReturnInteger
    Set Key = New ReturnInteger
    Key.Value = KeyCode
    RaiseEvent KeyUp(Key, Shift)
End Sub

Friend Sub OnDblClick()
    RaiseEvent DblClick(New ReturnBoolean)
End Sub

Friend Sub OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
End Sub

' MSForms-shaped UserForm container. Owns the control set and is the host the
' controls notify on change. A user form (or, later, the .frm loader) builds its
' controls the Forms 2.0 way -- Controls.Add by ProgID -- which creates the control and
' calls RegisterControl here to wire its invalidation seam + assign its NodeId. The runtime
' enumerates Controls to materialize the tree and drains InvalidatedControls for repaints.

Private mName As String
Private mCaption As String
Private mLeft As Single
Private mTop As Single
Private mWidth As Single
Private mHeight As Single
Private mControls As Controls
Private mInvalidated As Collection
Private mInvalidatedSet As Long ' counts the sets, from 1
Private mNextNodeId As Long
Private mLastSceneToken As String
Private mInteractionRevision As Long
Private mByName As Collection ' the controls that ControlByName has found
Private mListBoxes As Collection ' the list boxes, as they stood at the revision mListsRevision
Private mListsRevision As Long
Private mStructureDirty As Boolean
' Incremental render state (oxforms-rq5.2): once a resident scene exists, Render emits an
' incremental patch (Upsert only the invalidated controls; the kernel retains the rest)
' against mLastSceneToken instead of a full rebuild. mSuspendDepth gates the
' SuspendLayout/ResumeLayout coalescing band.
Private mHasResident As Boolean
Private mSuspendDepth As Long

' The single UI font id v1 registers (Microsoft Sans Serif / Tahoma). RegisterFont and
' multiple faces land later; until then every run measures against this one face id.
' MUST equal the Rust-side FONT_ID the backend registers the face under (calcforms-bootstrap
' `FONT_ID`, and the FontTable the rasterizer resolves against) — otherwise the run's
' font id would miss the FontTable and captions would be silently dropped. The end-to-end
' glyph-coverage test `vba_self_render_rasterizes_captions_through_the_real_shaper` pins it.

' Sentinel SubmitPatch returns when an incremental patch's base no longer matches the
' resident frame; the form self-heals to a full rebuild. MUST equal the adapter's
' STALE_BASE_SENTINEL (surface.rs). See RENDERING_ARCHITECTURE.md §16.
Private Const OX_STALE_SENTINEL As String = "STALE"

' The scroll bars, over all controls but the open list. Controls have ids from 1 on, and only 900 to
' 999 of each thousand are for parts.
Private Const BARS_NODE As Long = 902

Private mZoom As Long
Private mBackColor As Long
Private mPicture As OxPicture
Private mPictureSizeMode As Long
Private mPictureAlignment As Long
Private mPictureTiling As Boolean
Private mScroller As OxScroller
Private mEnabled As Boolean
Private mMousePointer As Long
Private mMouseIcon As OxPicture ' shown where MousePointer is fmMousePointerCustom
Private mBorderColor As Long
Private mBorderStyle As Long
Private mSpecialEffect As Long

' Kept for code that reads them back; they change nothing yet.
Private mForeColor As Long
Private mFont As Font
Private mCycle As Long
Private mDrawBuffer As Long
Private mInitialized As Boolean

' The ComboBox whose list is open. The list lies over all controls of the form.
Private mOpenList As IOxDropDown
Private mIsShown As Boolean

Private Sub Class_Initialize()
    mZoom = 100
    mBackColor = &H8000000F
    mPictureAlignment = 2
    Set mScroller = New OxScroller
    mEnabled = True
    mBorderColor = &H80000012
    mForeColor = &H80000012
    Set mFont = New Font
    mFont.HoldAsForm
    mDrawBuffer = 32000
    mInitialized = False
    mWidth = 240
    mHeight = 180
    Set mControls = Nothing
    Set mInvalidated = Nothing
    Set mControls = New Controls
    mControls.Bind Me
    ClearInvalidations
    Set mByName = New Collection
    ' Node 0 is reserved for the form/root; controls intern from 1 upward. The id
    ' is a stable per-control serial (assigned once at Add, never reused), so a
    ' repaint diffs by identity rather than array position.
    mNextNodeId = 1
End Sub

' Bind a control to this form as its invalidation host and assign its stable NodeId.
' Called by Controls.Add (the Forms 2.0 creation path); the Controls collection owns
' tracking, the form owns identity + the host seam.
Public Sub RegisterControl(ByVal Control As IOxControl)
    If Not mFont.IsPlain Then Control.Core.FontObject().Assign mFont
    Control.Core.Bind Me, Control
    Control.Core.NodeId = IOxControlHost_AllocateNodeId()
    mStructureDirty = True
    RecordInteractionInvalidated Control
End Sub

' Called by Controls.Remove. The removed control keeps its stable NodeId as historical identity
' but loses its host binding, so later writes through a stale user reference cannot dirty this
' form. The next render is a full rebuild because the root child list changed.
Public Sub UnregisterControl(ByVal Control As IOxControl)
    Control.Core.Unbind
    mStructureDirty = True
    RecordInteractionInvalidated Control
End Sub

' The form is closed for good. It and its controls hold each other, so without this none of them would
' ever be released. Controls that code still holds stay usable, on no form.
Public Sub Dissolve()
    mInitialized = False
    Set mOpenList = Nothing
    ClearInvalidations
    Set mByName = New Collection
    Set mListBoxes = Nothing
    mControls.Dissolve
    mStructureDirty = True
End Sub

' The Forms 2.0 Controls collection: callers create controls with
' Controls.Add "Forms.Label.1", "Name".
Public Property Get Controls() As Controls
Attribute Controls.VB_UserMemId = 0
    Set Controls = mControls
End Property

Public Function ControlByName(ByVal Name As String) As IOxControl
    On Error Resume Next
    Set ControlByName = mByName.Item(Name)
    On Error GoTo 0
    If Not ControlByName Is Nothing Then
        If ControlByName.Core.Name = Name And ControlByName.Core.PassFormControls() Is mControls Then Exit Function
        mByName.Remove Name
    End If
    Set ControlByName = ControlByNameIn(mControls, Name)
    If Len(Name) > 0 And Not ControlByName Is Nothing Then mByName.Add ControlByName, Name
End Function

Public Function HasControl(ByVal Name As String) As Boolean
    Dim Found As IOxControl
    Set Found = ControlByName(Name)
    HasControl = Not Found Is Nothing
End Function

' Pages have names too, which Controls does not know.
Private Function ControlByNameIn(ByVal List As Controls, ByVal Name As String) As IOxControl
    Dim Control As IOxControl
    For Each Control In List.Members
        If Control.Core.Name = Name Then
            Set ControlByNameIn = Control
            Exit Function
        End If
    Next Control
    For Each Control In List.Members
        If Control.HasChildren Then
            Set ControlByNameIn = ControlByNameIn(Control.Children, Name)
            If Not ControlByNameIn Is Nothing Then Exit Function
        End If
    Next Control
End Function

Public Property Get Count() As Long
    Count = mControls.Count
End Property

' Controls whose render-affecting state changed since the last drain. The runtime
' reads this to schedule repaints, then calls ClearInvalidations.
Public Property Get InvalidatedControls() As Collection
    Set InvalidatedControls = mInvalidated
End Property

Public Sub ClearInvalidations()
    Set mInvalidated = New Collection
    mInvalidatedSet = mInvalidatedSet + 1
End Sub

' The next painting draws the whole form.
Public Sub Repaint()
    mStructureDirty = True
End Sub

' Coalesce a bulk multi-setter update into a single re-emit (MSForms shape). While
' suspended, render-affecting setters still mark their control dirty (Core.Dirty) but the
' host is not notified, so no control is scheduled mid-update; ResumeLayout re-derives the
' invalidation set from the dirty controls once. Reentrant-safe via a depth counter.
Public Sub SuspendLayout()
    mSuspendDepth = mSuspendDepth + 1
End Sub

Public Sub ResumeLayout()
    If mSuspendDepth > 0 Then mSuspendDepth = mSuspendDepth - 1
    If mSuspendDepth = 0 Then
        Dim I As Long
        Dim Control As IOxControl
        For I = 1 To mControls.Members.Count
            Set Control = mControls.Members.Item(I)
            If Control.Core.Dirty Then RecordInvalidated Control
        Next I
    End If
End Sub

' Record a control in the invalidation set, once: the control keeps the number of the set that it was
' put in, so that an incremental patch carries one node per changed control.
Private Sub RecordInvalidated(ByVal Control As IOxControl)
    If Control.HasChildren Then mStructureDirty = True
    If Not mOpenList Is Nothing Then mStructureDirty = True
    If Control.Core.InvalidatedSet = mInvalidatedSet Then Exit Sub
    Control.Core.InvalidatedSet = mInvalidatedSet
    mInvalidated.Add Control
End Sub

' Build a FULL-rebuild ScenePatch for the whole form: the root/form node (its background
' fill plus the controls' paint-order child list) followed by every control measuring,
' laying out, and painting itself into its own node. The single batched payload
' CalcForms.Surface.SubmitPatch consumes -- it crosses the boundary exactly once. BaseToken
' is the resident frame token BeginScene returned. Render uses this for the first frame
' and the STALE self-heal; render_scene_probe_form drives it directly.
Public Function BuildScenePatch( _
        ByVal BaseToken As String, _
        ByVal Builder As OxSceneBuilder, _
        ByVal Surface As Object, _
        ByVal DpiX As Long, _
        ByVal DpiY As Long) As String
    OxProfileMark "vba_build_full_patch_start"
    Builder.BeginPatch BaseToken, CLng(mWidth), CLng(mHeight), DpiX, DpiY

    Dim I As Long
    Dim Control As IOxControl

    ' Root/form node: client background plus the controls' paint-order children.
    Builder.OpenNode 0, False, 0, 0, 0, 0, mWidth, mHeight, True
    For I = 1 To mControls.Members.Count
        Set Control = mControls.Members.Item(I)
        Builder.AddChild Control.Core.NodeId
    Next I
    mScroller.Place mWidth, mHeight
    If mScroller.ShowsHorizontal Or mScroller.ShowsVertical Then Builder.AddChild BARS_NODE
    If Not mOpenList Is Nothing Then Builder.AddChild mOpenList.ListNodeId
    Builder.FillRect 0, 0, mWidth, mHeight, OxThemeSceneColor(mBackColor), 255
    If Not mPicture Is Nothing Then
        OxPaintPicture Builder, mPicture, 0, 0, mWidth, mHeight, mPictureSizeMode, mPictureAlignment, mPictureTiling
    End If
    PaintEdge Builder
    Builder.CloseNode

    ' Measure every caption in ONE batched crossing, then lay out + paint each control.
    EmitControls mControls.Members, Builder, Surface
    If mScroller.ShowsHorizontal Or mScroller.ShowsVertical Then
        Builder.OpenNode BARS_NODE, True, 0, 1999999999, 0, 0, mWidth, mHeight, True
        mScroller.Paint Builder, 0, 0
        Builder.CloseNode
    End If
    If Not mOpenList Is Nothing Then mOpenList.PaintList Builder, mWidth, mHeight

    BuildScenePatch = Builder.ToPatchJson()
    OxProfileMark "vba_after_build_full_patch"
End Function

Private Sub PaintEdge(ByVal Builder As OxSceneBuilder)
    Dim EdgeName As String
    EdgeName = OxThemeEdgeName(mSpecialEffect)
    If Len(EdgeName) > 0 Then
        OxThemeDrawEdge Builder, 0, 0, mWidth, mHeight, EdgeName
    ElseIf mBorderStyle = fmBorderStyleSingle Then
        Builder.StrokeRect 0, 0, mWidth, mHeight, OxThemeSceneColor(mBorderColor), 255, 0.75
    End If
End Sub

' Emit a set of controls into the builder in two passes that share one batched text-measure
' crossing (oxforms-98v). Pass 1 (MeasureControls) crosses CalcForms.Surface.MeasureBatch ONCE
' for every caption in the set; pass 2 (PaintControls) lays out + paints each control with no
' further crossing. A control's emitted node is byte-identical to the old per-control path, so
' an incremental patch still reaches the same resident scene a full rebuild would (determinism
' invariant (c), RENDERING_ARCHITECTURE.md §10) -- only the measure FAN-OUT changed (N crossings
' -> 1). Both BuildScenePatch (all controls) and RenderIncremental (the invalidated set) use it.
Private Sub EmitControls( _
        ByVal List As Collection, ByVal Builder As OxSceneBuilder, ByVal Surface As Object)
    OxProfileMark "vba_emit_controls_start"
    Dim MeasureList As Collection
    Set MeasureList = New Collection
    AddControlsRecursive List, MeasureList
    PrepareText MeasureList
    MeasureControls MeasureList, Surface
    Set MeasureList = BoxesOfLines(MeasureList)
    If MeasureList.Count > 0 Then MeasureControls MeasureList, Surface
    OxProfileMark "vba_after_measure_controls"
    PaintControls List, Builder
    OxProfileMark "vba_after_paint_controls"
End Sub

Private Sub PrepareText(ByVal List As Collection)
    Dim I As Long, Control As IOxControl, Drop As IOxDropDown, Rows As ListBox
    For I = 1 To List.Count
        Set Control = List.Item(I)
        If Control.Core.Kind = oxControlTextBox Then
            Control.Core.DropTextParts
        ElseIf Control.Core.Kind = oxControlListBox Then
            Set Rows = Control
            Rows.PrepareText
        End If
        If TypeOf Control Is IOxDropDown Then
            Set Drop = Control
            Drop.PrepareText mHeight
        End If
    Next I
End Sub

' The MultiLine text boxes: their lines follow from the measure of the whole text, and are then
' measured themselves.
Private Function BoxesOfLines(ByVal List As Collection) As Collection
    Dim I As Long, Control As IOxControl, Box As TextBox
    Set BoxesOfLines = New Collection
    For I = 1 To List.Count
        Set Control = List.Item(I)
        If Control.Core.Kind = oxControlTextBox Then
            Set Box = Control
            If Box.LayOutPieces() Then BoxesOfLines.Add Control
        End If
    Next I
End Function

Private Sub AddControlsRecursive(ByVal Source As Collection, ByVal Target As Collection)
    Dim I As Long
    Dim Control As IOxControl
    For I = 1 To Source.Count
        Set Control = Source.Item(I)
        Target.Add Control
        If Control.HasChildren Then AddControlsRecursive Control.Children.Members, Target
    Next I
End Sub

' Pass 1 -- measure: stamp each text control's content-hash run id + measured size from a
' SINGLE CalcForms.Surface.MeasureBatch crossing (the §8 measure step, batched per §6). Captions
' ride to Rust as native String record fields and metrics return as typed Longs (OxMeasureRequest
' / OxMeasureResult in CalcFormsModel) -- no string packing or parsing. Controls with no caption
' need no measurement (empty run, zero size), except TextBox: an empty field still
' needs the real font line height for its caret. If no control needs metrics,
' no crossing happens.
Private Sub MeasureControls(ByVal List As Collection, ByVal Surface As Object)
    Dim I As Long, Control As IOxControl, TextCount As Long, Part As Long
    Dim Core As OxControlCore
    For I = 1 To List.Count
        Set Control = List.Item(I)
        Set Core = Control.Core
        If Core.MeasureTextCount > 0 Then
            TextCount = TextCount + Core.MeasureTextCount
        Else
            Control.Core.RunId = ""
            Control.Core.MeasuredWidth = 0
            Control.Core.MeasuredHeight = 0
            Control.Core.CaretStopsMilliPtCsv = ""
        End If
    Next I
    If TextCount = 0 Then Exit Sub

    Dim Reqs() As OxMeasureRequest
    ReDim Reqs(0 To TextCount - 1)
    Dim J As Long
    For I = 1 To List.Count
        Set Control = List.Item(I)
        Set Core = Control.Core
        For Part = 0 To Core.MeasureTextCount - 1
            Reqs(J).FontId = Core.FontIdOn(Surface)
            Reqs(J).SizeMilliPt = CLng(Core.FontSize * 1000)
            Reqs(J).Caption = Core.MeasureText(Part)
            Reqs(J).Underlined = Core.UnderlinedIn(Part)
            Reqs(J).FontEmRounding = FontEmRoundingFor(Control)
            J = J + 1
        Next Part
    Next I

    Dim Res() As OxMeasureResult
    Res = Surface.MeasureBatch((Reqs))

    J = 0
    For I = 1 To List.Count
        Set Control = List.Item(I)
        Set Core = Control.Core
        For Part = 0 To Core.MeasureTextCount - 1
            Core.SetMeasuredText Part, Res(J).RunId, Res(J).AdvanceMilliPt / 1000, _
                (Res(J).AscentMilliPt + Res(J).DescentMilliPt) / 1000, Res(J).CaretStopsMilliPtCsv
            J = J + 1
        Next Part
    Next I
End Sub

' Native root edit sites round to the nearest pixel with midpoint values down.
' Nested container drawing keeps nearest rounding. Surface receives a generic option.
Private Function FontEmRoundingFor(ByVal Control As IOxControl) As Long
    Dim Core As OxControlCore
    Set Core = Control.Core
    Select Case Core.Kind
        Case oxControlTextBox
            Dim I As Long, Root As IOxControl
            For I = 1 To mControls.Members.Count
                Set Root = mControls.Members.Item(I)
                If Root.Core.NodeId = Core.NodeId Then
                    FontEmRoundingFor = 1
                    Exit Function
                End If
            Next I
    End Select
End Function

' Pass 2 -- layout + paint: no crossing. An AutoSize control with a caption shrink-wraps its
' measured run (measured size + 4pt/3pt insets per side = +8pt/+6pt total), written WITHOUT
' MarkDirty (see SetAutoSizeBounds) so a re-render leaves no phantom dirty. Then it emits its node.
Private Sub PaintControls(ByVal List As Collection, ByVal Builder As OxSceneBuilder)
    Dim I As Long, Control As IOxControl, TextWidth As Single, TextHeight As Single
    For I = 1 To List.Count
        Set Control = List.Item(I)
        ' A control inside a container keeps the place that its container gave it.
        If Control.Core.PaintParentId = 0 Then
            If Control.Core.AutoSize And Len(Control.Core.DisplayText) > 0 And Control.Core.Picture Is Nothing Then
                ' With WordWrap the lines are those that the width gives. A button leaves 6 points around
                ' its text (Excel's answers of 23 December); the others are not measured yet.
                If Control.Core.Kind = oxControlCommandButton Then
                    OxCaptionSize Control.Core, Control.Core.Width - 8, TextWidth, TextHeight
                    Control.Core.SetAutoSizeBounds TextWidth + 12, TextHeight + 12
                Else
                    OxCaptionSize Control.Core, 1000000, TextWidth, TextHeight
                    Control.Core.SetAutoSizeBounds TextWidth + 8, TextHeight + 6
                End If
            End If
            Control.Core.SetRenderOffset -mScroller.Left, -mScroller.Top
        End If
        Control.Render Builder

        ' The control's current state is now committed to the resident scene, so it is no
        ' longer dirty. Clearing it here (the render path) keeps Core.Dirty meaning "changed
        ' since last emitted" -- which is what ResumeLayout's dirty re-derive assumes. Without
        ' this, a render-only flow (no runtime dispatch, which is the only other ClearDirty
        ' caller) would let Core.Dirty accumulate, so each later ResumeLayout band would
        ' re-invalidate every control ever changed.
        Control.Core.ClearDirty
    Next I
End Sub

' The form is on the screen, and so is each control that code adds from here on.
Public Sub PrepareShown()
    mIsShown = True
    PrepareShownControls
End Sub

Private Sub PrepareShownControls()
    Dim Item As Object, ListControl As ListBox
    If mListBoxes Is Nothing Or mListsRevision <> mInteractionRevision Then
        Set mListBoxes = New Collection
        CollectListBoxes mControls
        mListsRevision = mInteractionRevision
    End If
    For Each Item In mListBoxes
        Set ListControl = Item
        ListControl.PrepareFirstShow
    Next Item
End Sub

Private Sub CollectListBoxes(ByVal List As Controls)
    Dim Control As IOxControl
    For Each Control In List.Members
        If Control.Core.Kind = oxControlListBox Then mListBoxes.Add Control
        If Control.HasChildren Then CollectListBoxes Control.Children
    Next Control
End Sub

' Re-render across the CalcForms.Surface boundary -- the Re-render the runtime invokes each
' frame (RENDERING_ARCHITECTURE.md §16). The form self-renders: it knows its own size, so
' it drives the crossing itself. First frame (no resident scene) is a full rebuild against
' a fresh BeginScene; afterwards each frame emits an INCREMENTAL patch carrying only the
' invalidated controls against the resident token (oxforms-rq5.2) -- one control change
' crosses as a one-node patch (the §6 crossing budget), and an unchanged frame does no
' crossing at all. A stale base self-heals to a full rebuild.
'
' Scope note: the incremental path covers per-CONTROL changes (every render-affecting
' OxControlCore setter calls MarkDirty -> the control is invalidated -> re-emitted). A
' structural change (control Add/Remove or render-derived AutoSize root membership effects)
' forces a full rebuild so the root/form node's child list and the retained Scene agree.
Public Sub Render(ByVal DpiX As Long, ByVal DpiY As Long)
    If mIsShown Then PrepareShownControls
    OxProfileMark "vba_render_start"
    Dim Surface As Object
    Set Surface = CreateObject("CalcForms.Surface")

    If Not mHasResident Or mStructureDirty Then
        OxProfileMark "vba_render_full_start"
        RenderFull Surface, DpiX, DpiY
    ElseIf mInvalidated.Count > 0 Then
        OxProfileMark "vba_render_incremental_start"
        If RenderIncremental(Surface, DpiX, DpiY) = OX_STALE_SENTINEL Then
            ' The resident base drifted (e.g. the surface was re-initialized): rebuild.
            OxProfileMark "vba_render_stale_full_start"
            RenderFull Surface, DpiX, DpiY
        End If
    Else
        ' Nothing changed since the last frame: no crossing, no new resident revision.
        OxProfileMark "vba_render_noop"
        Exit Sub
    End If

    ClearInvalidations
    If OxAuditEnabled() Then AuditIncremental Surface, DpiX, DpiY
    OxProfileMark "vba_after_render"
End Sub

' Test-only (CALCFORMS_AUDIT_INVALIDATION): re-render EVERY control and compare the resulting
' frame token with the one the incremental patch reached. A difference means a control changed
' without being invalidated -- a missed dirty link that would leave a stale node on screen.
Private Sub AuditIncremental(ByVal Surface As Object, ByVal DpiX As Long, ByVal DpiY As Long)
    Dim Predicted As String
    Predicted = mLastSceneToken
    RenderFull Surface, DpiX, DpiY
    If mLastSceneToken <> Predicted Then
        Surface.ProfileMark "audit-stale:" & mName & ":" & Predicted & "<>" & mLastSceneToken
    Else
        Surface.ProfileMark "audit-ok"
    End If
End Sub

' Full rebuild against a fresh BeginScene base; (re)establishes the resident scene. Used
' for the first frame and the STALE self-heal.
Private Sub RenderFull(ByVal Surface As Object, ByVal DpiX As Long, ByVal DpiY As Long)
    Dim BaseToken As String
    BaseToken = Surface.BeginScene(CLng(mWidth), CLng(mHeight), (DpiX), (DpiY))

    Dim Builder As OxSceneBuilder
    Set Builder = New OxSceneBuilder
    mLastSceneToken = Surface.SubmitPatch( _
        BuildScenePatch(BaseToken, Builder, Surface, DpiX, DpiY))
    mHasResident = True
    mStructureDirty = False
End Sub

' Incremental patch against the resident token: Upsert only the invalidated controls. The
' root and unchanged controls are unmentioned, so the kernel RETAINS them. Returns the new
' frame token, or OX_STALE_SENTINEL if the base no longer matched (the caller rebuilds).
Private Function RenderIncremental( _
        ByVal Surface As Object, ByVal DpiX As Long, ByVal DpiY As Long) As String
    Dim Builder As OxSceneBuilder
    Set Builder = New OxSceneBuilder
    OxProfileMark "vba_build_incremental_patch_start"
    Builder.BeginPatch mLastSceneToken, CLng(mWidth), CLng(mHeight), DpiX, DpiY

    EmitControls mInvalidated, Builder, Surface

    Dim NewToken As String
    OxProfileMark "vba_before_incremental_to_json"
    NewToken = Surface.SubmitPatch(Builder.ToPatchJson())
    OxProfileMark "vba_after_incremental_submit"
    If NewToken <> OX_STALE_SENTINEL Then mLastSceneToken = NewToken
    RenderIncremental = NewToken
End Function

Public Property Get LastSceneToken() As String
    LastSceneToken = mLastSceneToken
End Property

' Monotonic routing-policy revision. OxInteractionManager compares this before using cached
' tab/default/cancel/accelerator/cursor maps, so property-side effects and runtime
' add/remove work through the same host seam as rendering invalidation.
Public Property Get InteractionRevision() As Long
    InteractionRevision = mInteractionRevision
End Property

' UserForm.Zoom (percent, 10 to 400, default 100). Controls read it through the host chain: the
' ListBox row height and whole-row snap are measured at the form's zoom.
Public Property Get Zoom() As Integer
    Zoom = mZoom
End Property
Public Property Let Zoom(ByVal Value As Integer)
    If Value < 10 Or Value > 400 Then Err.Raise 380, "UserForm", "Could not set the Zoom property. Invalid property value"
    If mZoom = Value Then Exit Property
    mZoom = Value
    mStructureDirty = True
End Property

Public Property Get Name() As String
    Name = mName
End Property
Public Property Let Name(ByVal Value As String)
    mName = Value
End Property

Public Property Get Caption() As String
    Caption = mCaption
End Property
Public Property Let Caption(ByVal Value As String)
    mCaption = Value
End Property

Public Property Get BackColor() As Long
    BackColor = mBackColor
End Property
Public Property Let BackColor(ByVal Value As Long)
    mBackColor = Value
    mStructureDirty = True
End Property

Public Property Get Left() As Single
    Left = mLeft
End Property
Public Property Let Left(ByVal Value As Single)
    mLeft = Value
End Property

Public Property Get Top() As Single
    Top = mTop
End Property
Public Property Let Top(ByVal Value As Single)
    mTop = Value
End Property

Public Property Get Width() As Single
    Width = mWidth
End Property
Public Property Let Width(ByVal Value As Single)
    ' Held in twips, with the native minimum (102pt, round 14).
    Value = Int(Value * 20! + 0.5) / 20!
    If Value < 102 Then Value = 102
    mWidth = Value
    mStructureDirty = True
End Property

Public Property Get Height() As Single
    Height = mHeight
End Property
Public Property Let Height(ByVal Value As Single)
    ' Held in twips, with the native minimum (29.25pt, the caption and borders, round 14).
    Value = Int(Value * 20! + 0.5) / 20!
    If Value < 29.25 Then Value = 29.25
    mHeight = Value
    mStructureDirty = True
End Property

' Client size: the form's pixel size (rounded to the nearest pixel at 96 dpi) less the borders (16px across)
' and the caption plus borders (39px down), as native Excel 16.0.20527 reports it.
Public Property Get InsideWidth() As Single
    InsideWidth = (Int(mWidth * 96! / 72! + 0.5) - 16) * 0.75!
    If InsideWidth < 0 Then InsideWidth = 0
End Property

Public Property Get InsideHeight() As Single
    InsideHeight = (Int(mHeight * 96! / 72! + 0.5) - 39) * 0.75!
    If InsideHeight < 0 Then InsideHeight = 0
End Property

' --- IOxControlHost ---
' A control's render-affecting state changed. While a SuspendLayout band is open the
' notification is dropped (the control's Core.Dirty is still set, so ResumeLayout picks it
' up); otherwise it is recorded once (deduped by NodeId).
Private Sub IOxControlHost_OnControlInvalidated(ByVal Control As IOxControl)
    If mSuspendDepth = 0 Then
        RecordInvalidated Control
    ElseIf Control.Core.PaintParentId <> 0 Then
        ' ResumeLayout looks at the form's own controls only.
        mStructureDirty = True
    End If
End Sub

Private Sub IOxControlHost_OnFocusRequested(ByVal Control As IOxControl)
    Dim Accepted As Boolean, Kept As Boolean
    RaiseEvent FocusRequested(Control, Accepted, Kept)
    If Not Accepted Then
        Err.Raise 2110, "CalcForms", "Can't move focus to the control because it is invisible, not enabled, or of a type that does not accept the focus."
    End If
    If Kept Then Err.Raise -2147467259, "CalcForms", "Unspecified error."
End Sub

Private Function IOxControlHost_Zoom() As Long
    IOxControlHost_Zoom = mZoom
End Function

Private Function IOxControlHost_AllocateNodeId() As Long
    ' Slots 900..999 in each block belong to control-local paint parts.
    If mNextNodeId Mod 1000 >= 900 Then mNextNodeId = (mNextNodeId \ 1000 + 1) * 1000
    If mNextNodeId > 2147482 Then Err.Raise 6, "CalcForms", "Form node capacity exceeded"
    IOxControlHost_AllocateNodeId = mNextNodeId
    mNextNodeId = mNextNodeId + 1
End Function

Private Sub IOxControlHost_OnInteractionInvalidated(ByVal Control As IOxControl)
    RecordInteractionInvalidated Control
End Sub

Private Sub IOxControlContainer_RegisterControl(ByVal Control As IOxControl)
    RegisterControl Control
End Sub

Private Sub IOxControlContainer_ShowControl(ByVal Control As IOxControl)
    mScroller.Place mWidth, mHeight
    If mScroller.AskView(Control.Core.Left, Control.Core.Top, Control.Core.Width, Control.Core.Height) Then DoScroll
End Sub

Private Sub IOxControlContainer_UnregisterControl(ByVal Control As IOxControl)
    UnregisterControl Control
End Sub

Private Sub RecordInteractionInvalidated(ByVal Control As IOxControl)
    mInteractionRevision = mInteractionRevision + 1
End Sub

Friend Sub AskSheet(ByVal Control As String, ByVal Member As String, ByVal Kind As Long, ByRef Value As Variant, ByRef Done As Boolean)
    RaiseEvent SheetMember(Control, Member, Kind, Value, Done)
End Sub

Private Function IOxControlHost_ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant) As Boolean
    Dim Done As Boolean
    RaiseEvent ReadCells(Address, Heads, Value, Done)
    IOxControlHost_ReadCells = Done
End Function

Private Function IOxControlHost_WriteCells(ByVal Address As String, ByVal Value As Variant) As Boolean
    Dim Done As Boolean
    RaiseEvent WriteCells(Address, Value, Done)
    IOxControlHost_WriteCells = Done
End Function

Private Function IOxControlHost_RaisesEvents() As Boolean
    IOxControlHost_RaisesEvents = mInitialized
End Function

Private Function IOxControlHost_FormControls() As Controls
    Set IOxControlHost_FormControls = mControls
End Function

' The controls that are there now come from the designer: Controls.Remove refuses them.
Public Sub MarkDesigned()
    Dim Control As IOxControl
    For Each Control In mControls
        Control.Core.Designed = True
    Next Control
End Sub

' The host calls this when the form's Initialize has run.
Public Sub MarkInitialized()
    mInitialized = True
End Sub

' Every control follows its cells.
Public Sub FollowCells()
    FollowCellsIn mControls
End Sub

Private Sub FollowCellsIn(ByVal List As Controls)
    Dim I As Long, Control As IOxControl
    For I = 1 To List.Members.Count
        Set Control = List.Members.Item(I)
        Control.Core.FollowCells
        If Control.HasChildren Then FollowCellsIn Control.Children
    Next I
End Sub

Public Property Get OpenList() As IOxDropDown
    Set OpenList = mOpenList
End Property

Public Sub NoteList(ByVal List As IOxDropDown)
    If List.DropDownOpen Then
        If Not mOpenList Is Nothing Then
            If Not mOpenList Is List Then mOpenList.CloseDropDown
        End If
        Set mOpenList = List
    ElseIf mOpenList Is List Then
        Set mOpenList = Nothing
    End If
    mStructureDirty = True
End Sub

Public Property Get Picture() As Variant
    Set Picture = mPicture
End Property
Public Property Let Picture(ByVal Value As Variant)
    ShowPicture Value
End Property
Public Property Set Picture(ByVal Value As Variant)
    ShowPicture Value
End Property
Private Sub ShowPicture(ByVal Value As Variant)
    Dim Reader As OxPicture
    Set Reader = New OxPicture
    Set mPicture = Reader.Read(Value)
    mStructureDirty = True
End Sub

Public Property Get PictureSizeMode() As Long
    PictureSizeMode = mPictureSizeMode
End Property
Public Property Let PictureSizeMode(ByVal Value As Long)
    mPictureSizeMode = Value
    mStructureDirty = True
End Property

Public Property Get PictureAlignment() As Long
    PictureAlignment = mPictureAlignment
End Property
Public Property Let PictureAlignment(ByVal Value As Long)
    mPictureAlignment = Value
    mStructureDirty = True
End Property

Public Property Get PictureTiling() As Boolean
    PictureTiling = mPictureTiling
End Property
Public Property Let PictureTiling(ByVal Value As Boolean)
    mPictureTiling = Value
    mStructureDirty = True
End Property

' --- The mouse on the form's own scroll bars ---
Friend Function BarHolds(ByVal X As Single, ByVal Y As Single) As Boolean
    BarHolds = mScroller.Holds(X, Y)
End Function

Friend Sub PressBar(ByVal X As Single, ByVal Y As Single)
    If mScroller.AskPress(X, Y) Then DoScroll
End Sub

Friend Property Get BarRepeatDelay() As Long
    BarRepeatDelay = mScroller.RepeatDelay
End Property

Friend Sub RepeatBar(ByVal X As Single, ByVal Y As Single)
    If mScroller.AskRepeat(X, Y) Then DoScroll
End Sub

Friend Sub DragBar(ByVal X As Single, ByVal Y As Single)
    If mScroller.AskDrag(X, Y) Then DoScroll
End Sub

Friend Sub ReleaseBar()
    mScroller.Release
End Sub

' --- Properties of the form ---
' What the borders and the scroll bars leave for the controls.
Public Property Get ViewWidth() As Single
    mScroller.Place mWidth, mHeight
    ViewWidth = mScroller.ViewWidth
End Property

Public Property Get ViewHeight() As Single
    mScroller.Place mWidth, mHeight
    ViewHeight = mScroller.ViewHeight
End Property

Public Property Get Enabled() As Boolean
    Enabled = mEnabled
End Property
Public Property Let Enabled(ByVal Value As Boolean)
    mEnabled = Value
End Property

Public Property Get MousePointer() As Long
    MousePointer = mMousePointer
End Property
Public Property Let MousePointer(ByVal Value As Long)
    CheckMousePointer Value
    mMousePointer = Value
End Property

Public Property Get MouseIcon() As Variant
    Set MouseIcon = SomePicture(mMouseIcon)
End Property
Public Property Let MouseIcon(ByVal Value As Variant)
    Set mMouseIcon = ReadMouseIcon(Value)
End Property
Public Property Set MouseIcon(ByVal Value As Variant)
    Set mMouseIcon = ReadMouseIcon(Value)
End Property

Public Property Get ForeColor() As Long
    ForeColor = mForeColor
End Property
Public Property Let ForeColor(ByVal Value As Long)
    mForeColor = Value
End Property

Public Property Get Font() As Font
    Set Font = mFont
End Property
Public Property Set Font(ByVal Value As Font)
    mFont.Assign Value
End Property

Public Property Get BorderColor() As Long
    BorderColor = mBorderColor
End Property
Public Property Let BorderColor(ByVal Value As Long)
    mBorderColor = Value
    mStructureDirty = True
End Property

' A border and a special effect exclude each other: setting one takes the other away.
Public Property Get BorderStyle() As fmBorderStyle
    BorderStyle = mBorderStyle
End Property
Public Property Let BorderStyle(ByVal Value As fmBorderStyle)
    If Value < 0 Or Value > 1 Then Err.Raise 380, "CalcForms", "Could not set the BorderStyle property. Invalid property value."
    mBorderStyle = Value
    If Value <> 0 Then mSpecialEffect = 0
    mStructureDirty = True
End Property

Public Property Get SpecialEffect() As fmSpecialEffect
    SpecialEffect = mSpecialEffect
End Property
Public Property Let SpecialEffect(ByVal Value As fmSpecialEffect)
    Select Case Value
        Case 0, 1, 2, 3, 6
        Case Else: Err.Raise 380, "CalcForms", "Could not set the SpecialEffect property. Invalid property value."
    End Select
    mSpecialEffect = Value
    If Value <> 0 Then mBorderStyle = 0
    mStructureDirty = True
End Property

Public Property Get Cycle() As Long
    Cycle = mCycle
End Property
Public Property Let Cycle(ByVal Value As Long)
    mCycle = Value
End Property

Public Property Get DrawBuffer() As Long
    DrawBuffer = mDrawBuffer
End Property
Public Property Let DrawBuffer(ByVal Value As Long)
    If Value < 16000 Or Value > 1048576 Then Err.Raise 380, "CalcForms", "Could not set the DrawBuffer property. Invalid property value."
    mDrawBuffer = Value
End Property

' --- Scrolling ---
Public Property Get KeepScrollBarsVisible() As fmScrollBars
    KeepScrollBarsVisible = mScroller.Keep
End Property
Public Property Let KeepScrollBarsVisible(ByVal Value As fmScrollBars)
    mScroller.Keep = Value
    mStructureDirty = True
End Property

Public Property Get ScrollBars() As fmScrollBars
    ScrollBars = mScroller.Bars
End Property
Public Property Let ScrollBars(ByVal Value As fmScrollBars)
    mScroller.Bars = Value
    mStructureDirty = True
End Property

Public Property Get VerticalScrollBarSide() As fmVerticalScrollBarSide
    VerticalScrollBarSide = mScroller.Side
End Property
Public Property Let VerticalScrollBarSide(ByVal Value As fmVerticalScrollBarSide)
    mScroller.Side = Value
    mStructureDirty = True
End Property

Public Property Get ScrollHeight() As Single
    ScrollHeight = mScroller.ContentHeight
End Property
Public Property Let ScrollHeight(ByVal Value As Single)
    mScroller.ContentHeight = Value
    mStructureDirty = True
End Property

Public Property Get ScrollWidth() As Single
    ScrollWidth = mScroller.ContentWidth
End Property
Public Property Let ScrollWidth(ByVal Value As Single)
    mScroller.ContentWidth = Value
    mStructureDirty = True
End Property

Public Property Get ScrollLeft() As Single
    ScrollLeft = mScroller.Left
End Property
Public Property Let ScrollLeft(ByVal Value As Single)
    mScroller.Place mWidth, mHeight
    If mScroller.AskPosition(Value, mScroller.Top, fmScrollActionPropertyChange) Then DoScroll
End Property

Public Property Get ScrollTop() As Single
    ScrollTop = mScroller.Top
End Property
Public Property Let ScrollTop(ByVal Value As Single)
    mScroller.Place mWidth, mHeight
    If mScroller.AskPosition(mScroller.Left, Value, fmScrollActionPropertyChange) Then DoScroll
End Property

Public Sub Scroll(Optional ByVal ActionX As Variant, Optional ByVal ActionY As Variant)
    If IsMissing(ActionX) Then ActionX = 0
    If IsMissing(ActionY) Then ActionY = 0
    mScroller.Place mWidth, mHeight
    If mScroller.AskAction(CLng(ActionX), CLng(ActionY)) Then DoScroll
End Sub

' Moves by what was asked for, or by what the Scroll event makes of it.
Private Sub DoScroll()
    Dim ActualX As ReturnSingle, ActualY As ReturnSingle
    Set ActualX = New ReturnSingle
    Set ActualY = New ReturnSingle
    ActualX.Value = mScroller.PossibleX
    ActualY.Value = mScroller.PossibleY
    If mInitialized Then RaiseEvent Scroll(mScroller.ActionX, mScroller.ActionY, mScroller.RequestX, mScroller.RequestY, ActualX, ActualY)
    mScroller.MoveBy ActualX.Value, ActualY.Value
    mStructureDirty = True
    mInteractionRevision = mInteractionRevision + 1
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
