Option Explicit
Implements IOxControl

' Standalone name/value grid. Owners provide the list, color or dialog for
' EditRequested. Text is staged until accepted, so validation can keep the draft.
Public Event EditRequested(ByVal Key As String, ByVal Editor As String)
Public Event Commit(ByVal Key As String, ByVal Draft As String)
Private Type Entry
    Key As String
    Value As String
    Editor As String
    Folded As Boolean
End Type
Private mCore As OxControlCore
Private mRows() As Entry
Private mOrder() As Long
Private mCount As Long
Private mLength As Long
Private mFirst As Long
Private mIndex As Long
Private mDraft As String
Private mEditing As Boolean
Private mReplace As Boolean
Private mDark As Boolean
Private Const Pitch As Single = 18.75

Private Sub Class_Initialize()
    Set mCore = New OxControlCore
    mCore.Init oxControlOther
    Clear
End Sub

Private Property Get IOxControl_Core() As OxControlCore
    Set IOxControl_Core = mCore
End Property

Public Property Get Core() As OxControlCore
    Set Core = mCore
End Property

Public Sub Clear()
    ReDim mRows(0 To 31)
    mFirst = 0
    mIndex = -1
    mCount = 0
    mEditing = False
    Refresh
End Sub

Public Sub AddRow(ByVal Key As String, ByVal Caption As String, ByVal Editor As String, Optional ByVal Folded As Boolean)
    If mCount > UBound(mRows) Then ReDim Preserve mRows(0 To mCount * 2 - 1)
    mRows(mCount).Key = Key
    mRows(mCount).Value = Caption
    mRows(mCount).Editor = Editor
    mRows(mCount).Folded = Folded
    mCount = mCount + 1
End Sub

Public Sub Refresh()
    Dim I As Long, Skip As Boolean
    ReDim mOrder(0 To mCount)
    mLength = 0
    For I = 0 To mCount - 1
        If mRows(I).Editor = "heading" Then Skip = False
        If Not Skip Then
            mOrder(mLength) = I
            mLength = mLength + 1
        End If
        If mRows(I).Editor = "heading" Then Skip = mRows(I).Folded
    Next I
    If mIndex >= mLength Then mIndex = mLength - 1
    FirstRow = mFirst
End Sub

Public Property Get PageSize() As Long
    PageSize = Fix(mCore.Height / Pitch)
    If PageSize < 1 Then PageSize = 1
End Property
Public Property Get RowCount() As Long
    RowCount = mLength
End Property
Public Property Get FirstRow() As Long
    FirstRow = mFirst
End Property
Public Property Let FirstRow(ByVal I As Long)
    If I > mLength - PageSize Then I = mLength - PageSize
    If I < 0 Then I = 0
    mFirst = I
    Rebuild
End Property
Public Property Get ListIndex() As Long
    ListIndex = mIndex
End Property
Public Property Let ListIndex(ByVal I As Long)
    If I >= mLength Then I = mLength - 1
    If I < -1 Then I = -1
    mIndex = I
    mEditing = False
    If I < mFirst Then mFirst = I
    If I >= mFirst + PageSize Then mFirst = I - PageSize + 1
    FirstRow = mFirst
End Property
Public Property Get CurrentKey() As String
    If mIndex >= 0 Then CurrentKey = mRows(mOrder(mIndex)).Key
End Property
Public Property Get CurrentEditor() As String
    If mIndex >= 0 Then CurrentEditor = mRows(mOrder(mIndex)).Editor
End Property
Public Property Get Draft() As String
    Draft = mDraft
End Property
Public Property Let Dark(ByVal Value As Boolean)
    mDark = Value
    mCore.MarkDirty
End Property
Public Sub EditValue(ByVal Key As String, ByVal Value As String)
    Dim I As Long
    For I = 0 To mLength - 1
        If mRows(mOrder(I)).Key = Key Then
            ListIndex = I
            mEditing = True
            mDraft = Value
            mReplace = True
            Rebuild
            Exit Sub
        End If
    Next I
End Sub

Private Sub Rebuild()
    Dim Parts As New Collection, I As Long, Label As String, V As String
    Parts.Add ""
    For I = mFirst To mFirst + PageSize - 1
        If I >= mLength Then Exit For
        With mRows(mOrder(I))
            Label = .Key
            V = .Value
            Select Case .Editor
                Case "heading"
                    If .Folded Then Label = "+  " & Label Else Label = "-  " & Label
                Case "list"
                    V = V & "  v"
                Case "color", "dialog"
                    V = V & "  ..."
            End Select
            If mEditing And I = mIndex Then V = mDraft & "|"
            Parts.Add Label
            Parts.Add V
        End With
    Next I
    mCore.SetTextParts Parts
    mCore.MarkDirty
End Sub

Private Sub PaintPart(ByVal S As OxSceneBuilder, ByVal Part As Long, ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal Ink As Long)
    Dim H As Single
    If Len(mCore.TextPartRunId(Part)) = 0 Then Exit Sub
    H = mCore.TextPartHeight(Part)
    S.DrawText X, Y + (Pitch - H) / 2, W, H, mCore.TextPartRunId(Part), "left", False, True, Ink, 255, False, False
End Sub

Private Sub IOxControl_Render(ByVal Surface As OxSceneBuilder)
    Dim X As Single, Y As Single, W As Single, H As Single, I As Long, T As Single, Part As Long
    Dim Face As Long, Shade As Long, Ink As Long, Muted As Long, Mark As Long, Bg As Long
    X = mCore.PaintLeft
    Y = mCore.PaintTop
    W = mCore.Width
    H = mCore.Height
    Face = &HFFFFFF
    Shade = &HFAF6F3
    Ink = &H4B3522
    Muted = &H7D6754
    Mark = &HFFE9D7
    If mDark Then
        Face = &H473324
        Shade = &H584230
        Ink = &HFCEDE4
        Muted = &HD9C1AD
        Mark = &H8B5724
    End If
    Surface.OpenNodeClipped mCore.NodeId, True, mCore.PaintParentId, mCore.ZOrder, X, Y, W, H, mCore.Visible, X, Y, W, H
    Surface.FillRect X, Y, W, H, Face, 255
    For I = mFirst To mFirst + PageSize - 1
        If I >= mLength Then Exit For
        T = Y + (I - mFirst) * Pitch
        Part = (I - mFirst) * 2 + 1
        Bg = Face
        If I Mod 2 = 1 Or mRows(mOrder(I)).Editor = "heading" Then Bg = Shade
        If I = mIndex Then Bg = Mark
        Surface.FillRect X, T, W, Pitch - 0.5, Bg, 255
        If mRows(mOrder(I)).Editor = "heading" Then
            PaintPart Surface, Part, X + 3, T, W - 6, Ink
        Else
            PaintPart Surface, Part, X + 3, T, W * 0.45 - 5, Muted
            PaintPart Surface, Part + 1, X + W * 0.45, T, W * 0.55 - 2, Ink
        End If
    Next I
    Surface.CloseNode
End Sub

Public Sub ActivateRow()
    If mIndex < 0 Then Exit Sub
    With mRows(mOrder(mIndex))
        If .Editor = "heading" Then
            .Folded = Not .Folded
            Refresh
        ElseIf mEditing Then
            RaiseEvent Commit(.Key, mDraft)
        Else
            If .Editor = "text" Then EditValue .Key, .Value
            RaiseEvent EditRequested(.Key, .Editor)
        End If
    End With
End Sub
Public Function Pick(ByVal Y As Single) As String
    Dim I As Long
    I = mFirst + Fix(Y / Pitch)
    If Y < 0 Or I >= mLength Then Exit Function
    ListIndex = I
    Pick = CurrentKey
    ActivateRow
End Function
Private Sub IOxControl_OnMouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Key As String
    Key = Pick(Y)
End Sub
Private Sub IOxControl_OnMouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Sub
Private Sub IOxControl_OnMouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Sub
Public Sub Navigate(ByVal Code As Integer)
    Select Case Code
        Case 36
            ListIndex = 0
        Case 35
            ListIndex = mLength - 1
        Case 33
            ListIndex = mIndex - PageSize
        Case 34
            ListIndex = mIndex + PageSize
        Case 38
            If mIndex > 0 Then ListIndex = mIndex - 1
        Case 40
            ListIndex = mIndex + 1
        Case 13
            ActivateRow
        Case 27
            mEditing = False
            Rebuild
        Case 8
            If mEditing Then
                If mReplace Then mDraft = ""
                mReplace = False
                If Len(mDraft) > 0 Then mDraft = Left$(mDraft, Len(mDraft) - 1)
                Rebuild
            End If
    End Select
End Sub
Private Function IOxControl_OnKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
    Navigate KeyCode
End Function
Private Sub IOxControl_OnCharacterInput(ByVal Text As String)
    If Not mEditing Then Exit Sub
    If mReplace Then mDraft = ""
    mReplace = False
    mDraft = mDraft & Text
    Rebuild
End Sub
Private Function IOxControl_OnKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer) As Integer
End Function
Private Sub IOxControl_OnEnter()
    If mIndex < 0 Then ListIndex = 0
End Sub
Private Function IOxControl_OnExit() As Boolean
End Function
Private Property Get IOxControl_AccessibilityRole() As String
    IOxControl_AccessibilityRole = "grid"
End Property
Private Property Get IOxControl_AccessibilityValue() As String
    If mIndex >= 0 Then IOxControl_AccessibilityValue = CurrentKey & " " & mRows(mOrder(mIndex)).Value
End Property
Private Property Get IOxControl_AccessibilityPatterns() As String
    IOxControl_AccessibilityPatterns = "value"
End Property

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
    IOxControl_AccessibilityRowCount = mLength
End Property

Private Property Get IOxControl_AccessibilityColumnCount() As Long
    IOxControl_AccessibilityColumnCount = 2
End Property

Private Property Get IOxControl_IsDirty() As Boolean
End Property

Private Sub IOxControl_OnAfterUpdate()
End Sub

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
    FirstRow = mFirst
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
