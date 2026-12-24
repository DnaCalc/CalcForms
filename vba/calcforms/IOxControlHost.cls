Option Explicit

' Implemented by a control container (UserForm) so a control can report that a
' render-affecting property changed without depending on the runtime or the
' window backend. The host collects invalidations; the CalcForms runtime drains
' them to schedule repaints.
'
' The separate interaction invalidation lets controls report routing-affecting
' changes (bounds, tab order, enabled/visible, accelerator/default/cancel state)
' without forcing a repaint. OxInteractionManager compares this monotonic revision
' before using its cached interaction maps.

Public Sub OnControlInvalidated(ByVal Control As IOxControl)
End Sub

Public Sub OnInteractionInvalidated(ByVal Control As IOxControl)
End Sub

' Code called the control's SetFocus.
Public Sub OnFocusRequested(ByVal Control As IOxControl)
End Sub

' One form-wide allocation domain, independent of container depth.
Public Function AllocateNodeId() As Long
End Function

' The owning form's Zoom in percent (UserForm.Zoom, 100 by default). Containers pass it through.
Public Function Zoom() As Long
End Function

' Cells for RowSource and ControlSource. False when the form has no cells or the address is bad.
' Heads asks for the row above the address instead.
Public Function ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant) As Boolean
End Function

Public Function WriteCells(ByVal Address As String, ByVal Value As Variant) As Boolean
End Function

' False until the form's Initialize has run: a changed cell raises no Change before that.
Public Function RaisesEvents() As Boolean
End Function

' The controls of the whole form.
Public Function FormControls() As Controls
End Function
