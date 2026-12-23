Option Explicit

' A picture that controls and forms show: what MSForms has as a StdPicture. The program that draws
' the form keeps the file itself (calcforms-pal picture.rs) and gave it this number.

Private mNumber As String
Private mWidth As Single
Private mHeight As Single

' The picture that a Picture property was given: an OxPicture, its Value, or Nothing.
Public Function Read(ByVal Value As Variant) As OxPicture
    Dim Part() As String, Text As String
    If IsObject(Value) Then
        If Value Is Nothing Then Exit Function
        Text = Value.Value
    Else
        Text = CStr(Value)
    End If
    Part = Split(Text, ";")
    If UBound(Part) <> 2 Then Exit Function
    Set Read = New OxPicture
    Read.Init Part(0), Val(Part(1)) / 1000, Val(Part(2)) / 1000
End Function

Friend Sub Init(ByVal Number As String, ByVal Width As Single, ByVal Height As Single)
    mNumber = Number
    mWidth = Width
    mHeight = Height
End Sub

' Its number and size as text, so that `Image1.Picture = Image2.Picture` works without Set.
Public Property Get Value() As String
    If Len(mNumber) > 0 Then Value = mNumber & ";" & CStr(CLng(mWidth * 1000)) & ";" & CStr(CLng(mHeight * 1000))
End Property
Attribute Value.VB_UserMemId = 0

Public Property Get Number() As String
    Number = mNumber
End Property

' In points.
Public Property Get PointsWide() As Single
    PointsWide = mWidth
End Property
Public Property Get PointsHigh() As Single
    PointsHigh = mHeight
End Property

' As StdPicture gives them, in hundredths of a millimetre.
Public Property Get Width() As Long
    Width = CLng(mWidth * 2540 / 72)
End Property
Public Property Get Height() As Long
    Height = CLng(mHeight * 2540 / 72)
End Property
