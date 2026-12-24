Option Explicit

' Representative MSForms Pages collection for MultiPage.

Private mOwner As MultiPage
Private mItems As Collection

Private Sub Class_Initialize()
    Set mOwner = Nothing
    Set mItems = Nothing
    Set mItems = New Collection
End Sub

Public Sub Init(ByVal Owner As MultiPage)
    Set mOwner = Owner
End Sub

' The form is closed for good.
Friend Sub Dissolve()
    Dim Item As Page
    For Each Item In mItems
        Item.Dissolve
    Next Item
    Set mOwner = Nothing
End Sub

' As in MSForms: the name, the caption and the place, all optional. Without a caption the name is shown.
Public Function Add(Optional ByVal Name As Variant, Optional ByVal Caption As Variant, Optional ByVal Index As Variant) As Page
    Dim At As Long, P As Page
    At = mItems.Count
    If Not IsMissing(Index) Then At = CLng(Index)
    If At < 0 Or At > mItems.Count Then Err.Raise 5, "MSForms", "Invalid procedure call or argument"
    If IsMissing(Name) Then Name = FreeName()
    If IsMissing(Caption) Then Caption = Name
    Set P = New Page
    P.Init mOwner, At, CStr(Caption)
    P.Name = CStr(Name)
    If At = mItems.Count Then
        mItems.Add P
    Else
        mItems.Add P, , At + 1
    End If
    Renumber
    mOwner.RegisterPage P
    Set Add = P
End Function

Private Function FreeName() As String
    Dim Number As Long, I As Long, Taken As Boolean, EachPage As Page
    Do
        Number = Number + 1
        FreeName = "Page" & Number
        Taken = False
        For I = 1 To mItems.Count
            Set EachPage = mItems.Item(I)
            If StrComp(EachPage.Name, FreeName, vbTextCompare) = 0 Then Taken = True
        Next I
    Loop While Taken
End Function

Private Sub Renumber()
    Dim I As Long, EachPage As Page
    For I = 1 To mItems.Count
        Set EachPage = mItems.Item(I)
        EachPage.SetIndex I - 1
    Next I
End Sub

Public Sub Remove(ByVal Index As Variant)
    Dim Gone As Page, At As Long
    Set Gone = Item(Index)
    At = Gone.Index
    mItems.Remove At + 1
    Renumber
    mOwner.UnregisterPage Gone, At
End Sub

Public Sub Clear()
    Set mItems = New Collection
    mOwner.NotifyPagesCleared
End Sub

Public Property Get Count() As Long
    Count = mItems.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mItems.[_NewEnum]
End Property

' By position from 0, or by name, as in Pages("Page1").
Public Function Item(ByVal Index As Variant) As Page
Attribute Item.VB_UserMemId = 0
    Dim I As Long, EachPage As Page
    If VarType(Index) = vbString Then
        For I = 1 To mItems.Count
            Set EachPage = mItems.Item(I)
            If StrComp(EachPage.Name, Index, vbTextCompare) = 0 Then
                Set Item = EachPage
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
