Option Explicit

' Representative MSForms Tabs collection for TabStrip.

Private mOwner As TabStrip
Private mItems As Collection

Private Sub Class_Initialize()
    Set mOwner = Nothing
    Set mItems = Nothing
    Set mItems = New Collection
End Sub

Public Sub Init(ByVal Owner As TabStrip)
    Set mOwner = Owner
End Sub

' The form is closed for good.
Friend Sub Dissolve()
    Dim Item As Tab
    For Each Item In mItems
        Item.Dissolve
    Next Item
    Set mOwner = Nothing
End Sub

' As in MSForms: the name, the caption and the place, all optional. Without a caption the name is shown.
Public Function Add(Optional ByVal Name As Variant, Optional ByVal Caption As Variant, Optional ByVal Index As Variant) As Tab
    Dim At As Long, T As Tab
    At = mItems.Count
    If Not IsMissing(Index) Then At = CLng(Index)
    If At < 0 Or At > mItems.Count Then Err.Raise 5, "MSForms", "Invalid procedure call or argument"
    If IsMissing(Name) Then Name = FreeName()
    If IsMissing(Caption) Then Caption = Name
    Set T = New Tab
    T.Init mOwner, At, CStr(Caption)
    T.Name = CStr(Name)
    If At = mItems.Count Then
        mItems.Add T
    Else
        mItems.Add T, , At + 1
    End If
    Renumber
    mOwner.NotifyTabAdded T
    Set Add = T
End Function

Private Function FreeName() As String
    Dim Number As Long, I As Long, Taken As Boolean, EachTab As Tab
    Do
        Number = Number + 1
        FreeName = "Tab" & Number
        Taken = False
        For I = 1 To mItems.Count
            Set EachTab = mItems.Item(I)
            If StrComp(EachTab.Name, FreeName, vbTextCompare) = 0 Then Taken = True
        Next I
    Loop While Taken
End Function

Private Sub Renumber()
    Dim I As Long, EachTab As Tab
    For I = 1 To mItems.Count
        Set EachTab = mItems.Item(I)
        EachTab.SetIndex I - 1
    Next I
End Sub

Public Sub Remove(ByVal Index As Variant)
    Dim Gone As Tab, At As Long
    Set Gone = Item(Index)
    At = Gone.Index
    mItems.Remove At + 1
    Renumber
    mOwner.NotifyTabRemoved Gone, At
End Sub

Public Sub Clear()
    Set mItems = New Collection
    mOwner.NotifyTabsCleared
End Sub

Public Property Get Count() As Long
    Count = mItems.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mItems.[_NewEnum]
End Property

' By position from 0, or by name, as in Tabs("Tab1").
Public Function Item(ByVal Index As Variant) As Tab
Attribute Item.VB_UserMemId = 0
    Dim I As Long, EachTab As Tab
    If VarType(Index) = vbString Then
        For I = 1 To mItems.Count
            Set EachTab = mItems.Item(I)
            If StrComp(EachTab.Name, Index, vbTextCompare) = 0 Then
                Set Item = EachTab
                Exit Function
            End If
        Next I
        Err.Raise 5, "MSForms", "Invalid procedure call or argument"
    End If
    If Index < 0 Or Index >= mItems.Count Then Err.Raise 5, "MSForms", "Invalid procedure call or argument"
    Set Item = mItems.Item(Index + 1)
End Function

Public Function CaptionAt(ByVal Index As Long) As String
    If Index < 0 Or Index >= mItems.Count Then Exit Function
    CaptionAt = Item(Index).Caption
End Function

Public Function JoinedCaptions(ByVal Separator As String) As String
    Dim Text As String
    Dim I As Long
    For I = 0 To mItems.Count - 1
        If Len(Text) > 0 Then Text = Text & Separator
        Text = Text & CaptionAt(I)
    Next I
    JoinedCaptions = Text
End Function
