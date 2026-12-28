Option Explicit

' Makes the controls of another library for Controls.Add, which itself knows only the class strings of MSForms' own.
' OxReducer.KnowControls takes it.

' The new control, or Nothing for a class string that is not the library's.
Public Function MakeControl(ByVal ProgId As String) As IOxControl
End Function
