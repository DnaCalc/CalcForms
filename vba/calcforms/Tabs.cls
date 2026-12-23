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

Public Function Add(ByVal Caption As String) As Tab
    Dim T As Tab
    Set T = New Tab
    T.Init mOwner, mItems.Count, Caption
    mItems.Add T
    mOwner.NotifyTabAdded
    Set Add = T
End Function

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
