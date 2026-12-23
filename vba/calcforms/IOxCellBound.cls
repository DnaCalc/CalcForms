Option Explicit

' Implemented by the controls that ControlSource and RowSource bind to cells. OxControlCore reads
' and writes the cells through the form's host.

' The rows of the RowSource range. Only lists have rows.
Public Sub TakeRows(ByVal Value As Variant)
End Sub

' What the ControlSource cell takes from the control.
Public Property Get CellValue() As Variant
End Property

' The ControlSource cell changed: take its value without raising events. True when that changed
' the control's value.
Public Function TakeCell(ByVal Value As Variant) As Boolean
End Function

Public Sub RaiseChange()
End Sub
