Option Explicit

' A control whose press repeats while the mouse button is held, as on an arrow of a scroll bar. The
' host has the clock: it repeats the press after five times RepeatDelay, and then after each one.

' Milliseconds, or 0 when the press that is held does not repeat.
Public Property Get RepeatDelay() As Long
End Property

' The pointer is at X and Y now. Nothing happens unless that is still where the press was.
Public Sub RepeatPress(ByVal X As Single, ByVal Y As Single)
End Sub
