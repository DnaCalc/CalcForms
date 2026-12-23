Option Explicit

' A control that can open a list over the form, as a ComboBox does. The form draws the open list
' above all other controls and gives it the mouse; only one is open at a time.

Public Property Get DropDownOpen() As Boolean
End Property

' The scene node of the open list.
Public Property Get ListNodeId() As Long
End Property

' Before each measure of the texts: the list takes its place and gives the core its texts.
Public Sub PrepareText(ByVal FormHeight As Single)
End Sub

Public Sub PaintList(ByVal Surface As OxSceneBuilder, ByVal FormWidth As Single, ByVal FormHeight As Single)
End Sub

' Whether a point of the form lies on the open list.
Public Function ListHolds(ByVal X As Single, ByVal Y As Single) As Boolean
End Function

Public Sub CloseDropDown()
End Sub
