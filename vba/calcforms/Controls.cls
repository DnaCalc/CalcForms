Option Explicit

' Forms 2.0 Controls collection. A UserForm owns one of these and exposes it as
' .Controls; callers create controls the MSForms way, by ProgID:
'
'     form.Controls.Add "Forms.Label.1", "Caption1"
'
' Add creates the control for the ProgID, asks the owning form to register it (bind the
' invalidation host + assign the stable NodeId), tracks it by Name, and returns it. Remove
' detaches the control and marks the form's structure dirty so the next render rebuilds the
' root child list. The form's render loop iterates this collection (Count / Item). This is the
' MSForms-shaped public surface; the ProgID->class factory (OxCreateControl) is CalcForms-internal
' machinery.

Private mOwner As IOxControlContainer
Private mItems As Collection

Private Sub Class_Initialize()
    Set mOwner = Nothing
    Set mItems = Nothing
    Set mItems = New Collection
End Sub

' Wire the collection to its owning container (called once by UserForm/Frame.Class_Initialize).
Public Sub Bind(ByVal Owner As IOxControlContainer)
    Set mOwner = Owner
End Sub

' People's code uses the members of the control that Add and Item return, so they return an Object.
'
' Forms 2.0 Controls.Add: create the control for the ProgID ("Forms.Label.1", etc.),
' register it on the owning form, track it by Name, and return it.
' Without a name it takes the first free one of its kind, such as Label1. A new MultiPage has two
' pages and a new TabStrip two tabs.
Public Function Add(ByVal ProgId As String, Optional ByVal Name As Variant, Optional ByVal Visible As Variant) As Object
    Dim Control As IOxControl, Book As MultiPage, Strip As TabStrip
    If IsMissing(Name) Then Name = ""
    Set Control = OxCreateControl(ProgId, CStr(Name))
    If Control Is Nothing Then Err.Raise -2147221005, "CalcForms", "Invalid class string"
    If Not IsMissing(Visible) Then Control.Core.Visible = CBool(Visible)
    AddControl Control, CStr(Name)
    Select Case Control.Core.Kind
        Case oxControlMultiPage
            Set Book = Control
            Book.Pages.Add
            Book.Pages.Add
        Case oxControlTabStrip
            Set Strip = Control
            Strip.Tabs.Add
            Strip.Tabs.Add
    End Select
    Set Add = Control
End Function

' Put a control that exists already on the form. This is how controls of another library get there:
' MSForms knows them by class string, and this library only knows its own.
Public Sub AddControl(ByVal Control As IOxControl, Optional ByVal Name As String = "")
    If Len(Name) = 0 Then
        If Control.Core.Kind = oxControlOtherField Then
            Name = FreeName(TypeName(Control))
        Else
            Name = FreeName(Control.Core.KindName())
        End If
    End If
    Control.Core.Name = Name
    ' Native FM20 gives an Image no TabIndex, so it takes no slot in the sequence (measured,
    ' oxforms-jbjp.131): Frame 0, Image -, SpinButton 1, ScrollBar 2, TabStrip 3, MultiPage 4.
    If Control.Core.Kind <> oxControlImage Then
        Control.Core.TabIndex = TabSlotCount()
    End If
    mOwner.RegisterControl Control
    mItems.Add Control, Name
    Control.Core.SetTabPeers Me
    If Control.Core.Kind = oxControlOptionButton Then
        Set Control.Core.PeerControls = Me
    End If
End Sub

' The controls of the whole form, or these where the container is on no form yet.
Private Function Everywhere() As Controls
    Dim Host As IOxControlHost
    Set Host = mOwner
    Set Everywhere = Host.FormControls()
    If Everywhere Is Nothing Then Set Everywhere = Me
End Function

Private Function FreeName(ByVal Kind As String) As String
    Dim Number As Long
    Do
        Number = Number + 1
        FreeName = Kind & Number
    Loop While Not Everywhere.ItemByName(FreeName) Is Nothing
End Function

' Move Moving to position NewIndex among the tab-slot controls of this container and renumber all of
' them 0..n-1 (native, round 14: peers shift up or down, a position past the end goes last).
Friend Sub MoveTabIndex(ByVal Moving As OxControlCore, ByVal NewIndex As Long)
    Dim Order As Collection, I As Long, P As Long, Item As IOxControl, Placed As Boolean
    Set Order = New Collection
    For I = 1 To mItems.Count
        Set Item = mItems.Item(I)
        If Item.Core.Kind <> oxControlImage And Not (Item.Core Is Moving) Then
            Placed = False
            For P = 1 To Order.Count
                Dim Other As OxControlCore
                Set Other = Order.Item(P)
                If Item.Core.TabIndex < Other.TabIndex Then
                    Order.Add Item.Core, , P
                    Placed = True
                    Exit For
                End If
            Next P
            If Not Placed Then Order.Add Item.Core
        End If
    Next I
    If NewIndex > Order.Count Then NewIndex = Order.Count
    If NewIndex >= Order.Count Then
        Order.Add Moving
    Else
        Order.Add Moving, , NewIndex + 1
    End If
    For P = 1 To Order.Count
        Dim Slot As OxControlCore
        Set Slot = Order.Item(P)
        Slot.TabIndex = P - 1
    Next P
End Sub

Private Function TabSlotCount() As Long
    Dim I As Long
    Dim Existing As IOxControl
    For I = 1 To mItems.Count
        Set Existing = mItems.Item(I)
        If Existing.Core.Kind <> oxControlImage Then TabSlotCount = TabSlotCount + 1
    Next I
End Function

' Internal container helper: track a control object that was constructed by a typed
' collection such as Pages, after that owner has already assigned identity/binding.
Public Sub AddExisting(ByVal Control As IOxControl, ByVal Name As String)
    If Control Is Nothing Then Exit Sub
    If Len(Name) = 0 Then mItems.Add Control Else mItems.Add Control, Name
End Sub

' Removes a control by its name or its index, also one inside a frame or a page.
Public Sub Remove(ByVal IndexOrName As Variant)
    Dim Control As IOxControl
    On Error Resume Next
    Set Control = Item(IndexOrName)
    On Error GoTo 0
    If Control Is Nothing Then Err.Raise -2147024809, "CalcForms", "Invalid argument."
    If Control.Core.Designed Then
        Err.Raise 444, "CalcForms", "Could not delete the controls. This method can't be used in this context. "
    End If
    TakeAway Control
End Sub

' The form of these controls is closed for good: nothing here holds a container any more.
Friend Sub Dissolve()
    Dim Control As IOxControl, Book As MultiPage, Strip As TabStrip
    For Each Control In mItems
        If Control.HasChildren Then Control.Children.Dissolve
        Select Case Control.Core.Kind
            Case oxControlMultiPage
                Set Book = Control
                Book.Pages.Dissolve
            Case oxControlTabStrip
                Set Strip = Control
                Strip.Tabs.Dissolve
        End Select
        Control.Core.Dissolve
    Next Control
    Set mItems = New Collection
    Set mOwner = Nothing
End Sub

' The owner detaches the control and rebuilds the retained root at the next render.
Friend Function TakeAway(ByVal Leaving As IOxControl) As Boolean
    Dim I As Long
    Dim Control As IOxControl
    For I = 1 To mItems.Count
        Set Control = mItems.Item(I)
        If Control Is Leaving Then
            mOwner.UnregisterControl Control
            mItems.Remove I
            TakeAway = True
            Exit Function
        End If
    Next I
    For Each Control In mItems
        If Control.HasChildren Then
            TakeAway = Control.Children.TakeAway(Leaving)
            If TakeAway Then Exit Function
        End If
    Next Control
End Function

' Count, Item and For Each also reach the controls inside this container's frames and pages, all in
' the order in which they were made.
Public Property Get Count() As Long
    Count = All().Count
End Property

' The container's own controls in order, from 1: how this library walks them.
Public Property Get Members() As Collection
    Set Members = mItems
End Property

Private Function All() As Collection
    Dim Control As IOxControl
    Set All = mItems
    For Each Control In mItems
        If Control.HasChildren Then
            Set All = New Collection
            AddAllTo All
            Exit Function
        End If
    Next Control
End Function

' Pages belong to the Pages of their MultiPage, not to Controls.
Friend Sub AddAllTo(ByVal Target As Collection)
    Dim Control As IOxControl, Before As IOxControl, Place As Long
    For Each Control In mItems
        If Control.Core.Kind <> oxControlPage Then
            For Place = Target.Count To 1 Step -1
                Set Before = Target.Item(Place)
                If Before.Core.NodeId < Control.Core.NodeId Then Exit For
            Next Place
            If Place = Target.Count Then Target.Add Control Else Target.Add Control, , Place + 1
        End If
        If Control.HasChildren Then Control.Children.AddAllTo Target
    Next Control
End Sub

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = All().[_NewEnum]
End Property

' Item by index, which counts from 0 in MSForms, or by control Name. Name lookup resolves against
' live Core.Name values first, then falls back to the name that the control was added with.
Public Function Item(ByVal IndexOrName As Variant) As Object
Attribute Item.VB_UserMemId = 0
    If VarType(IndexOrName) <> vbString Then
        Dim Controls As Collection, Index As Long
        Set Controls = All()
        Index = CLng(IndexOrName)
        If Index < 0 Or Index >= Controls.Count Then Err.Raise -2147024809, "CalcForms", "Invalid argument."
        Set Item = Controls.Item(Index + 1)
        Exit Function
    End If
    Set Item = ItemByName(CStr(IndexOrName))
    If Item Is Nothing Then Set Item = ItemByFirstName(CStr(IndexOrName))
    If Item Is Nothing Then Err.Raise -2147024809, "CalcForms", "Could not find the specified object."
End Function

Private Function ItemByFirstName(ByVal Name As String) As IOxControl
    On Error Resume Next
    Set ItemByFirstName = mItems.Item(Name)
End Function

' Name lookup scans live Core.Name values instead of the collection's original Add key, so a
' representative runtime name mutation updates lookup and removal policy through the same
' object-model truth.
Public Function ItemByName(ByVal Name As String) As IOxControl
    Dim Control As IOxControl
    For Each Control In All()
        If StrComp(Control.Core.Name, Name, vbTextCompare) = 0 Then
            Set ItemByName = Control
            Exit Function
        End If
    Next Control
End Function

Public Function Contains(ByVal Name As String) As Boolean
    Dim Found As IOxControl
    Set Found = ItemByName(Name)
    Contains = Not Found Is Nothing
End Function
