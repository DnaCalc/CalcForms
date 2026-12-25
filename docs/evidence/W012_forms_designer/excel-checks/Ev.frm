VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Ev 
   Caption         =   "UserForm1"
   ClientHeight    =   7455
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7365
   StartUpPosition =   1  'CenterOwner
   OleObjectBlob   =   "Ev.frx":0000
End
Attribute VB_Name = "Ev"
Attribute VB_Base = "0{C690DBA0-6715-43A2-A9B5-A4676270C640}{15F4968A-FF3E-4289-8BAE-E5E3A54B49DB}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
Private Sub TextBox1_AfterUpdate()
    L "TextBox1_AfterUpdate"
End Sub
Private Sub TextBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox1_BeforeUpdate"
    If CancelOn = "TextBox1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox1_Change()
    L "TextBox1_Change" & " " & V(Me.TextBox1.Value)
End Sub
Private Sub TextBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox1_DblClick"
End Sub
Private Sub TextBox1_DropButtonClick()
    L "TextBox1_DropButtonClick"
End Sub
Private Sub TextBox1_Enter()
    L "TextBox1_Enter"
End Sub
Private Sub TextBox1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "TextBox1_Error"
End Sub
Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox1_Exit"
    If CancelOn = "TextBox1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox1_KeyDown" & " " & KeyCode
End Sub
Private Sub TextBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "TextBox1_KeyPress" & " " & KeyAscii
End Sub
Private Sub TextBox1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox1_KeyUp" & " " & KeyCode
End Sub
Private Sub TextBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox1_MouseDown" & " " & Button
End Sub
Private Sub TextBox1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox1_MouseUp" & " " & Button
End Sub
Private Sub TextBox2_AfterUpdate()
    L "TextBox2_AfterUpdate"
End Sub
Private Sub TextBox2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox2_BeforeUpdate"
    If CancelOn = "TextBox2_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox2_Change()
    L "TextBox2_Change" & " " & V(Me.TextBox2.Value)
End Sub
Private Sub TextBox2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox2_DblClick"
End Sub
Private Sub TextBox2_DropButtonClick()
    L "TextBox2_DropButtonClick"
End Sub
Private Sub TextBox2_Enter()
    L "TextBox2_Enter"
End Sub
Private Sub TextBox2_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "TextBox2_Error"
End Sub
Private Sub TextBox2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox2_Exit"
    If CancelOn = "TextBox2_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox2_KeyDown" & " " & KeyCode
End Sub
Private Sub TextBox2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "TextBox2_KeyPress" & " " & KeyAscii
End Sub
Private Sub TextBox2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox2_KeyUp" & " " & KeyCode
End Sub
Private Sub TextBox2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox2_MouseDown" & " " & Button
End Sub
Private Sub TextBox2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox2_MouseUp" & " " & Button
End Sub
Private Sub TextBox3_AfterUpdate()
    L "TextBox3_AfterUpdate"
End Sub
Private Sub TextBox3_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox3_BeforeUpdate"
    If CancelOn = "TextBox3_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox3_Change()
    L "TextBox3_Change" & " " & V(Me.TextBox3.Value)
End Sub
Private Sub TextBox3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox3_DblClick"
End Sub
Private Sub TextBox3_DropButtonClick()
    L "TextBox3_DropButtonClick"
End Sub
Private Sub TextBox3_Enter()
    L "TextBox3_Enter"
End Sub
Private Sub TextBox3_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "TextBox3_Error"
End Sub
Private Sub TextBox3_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox3_Exit"
    If CancelOn = "TextBox3_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox3_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox3_KeyDown" & " " & KeyCode
End Sub
Private Sub TextBox3_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "TextBox3_KeyPress" & " " & KeyAscii
End Sub
Private Sub TextBox3_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox3_KeyUp" & " " & KeyCode
End Sub
Private Sub TextBox3_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox3_MouseDown" & " " & Button
End Sub
Private Sub TextBox3_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox3_MouseUp" & " " & Button
End Sub
Private Sub TextBox4_AfterUpdate()
    L "TextBox4_AfterUpdate"
End Sub
Private Sub TextBox4_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox4_BeforeUpdate"
    If CancelOn = "TextBox4_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox4_Change()
    L "TextBox4_Change" & " " & V(Me.TextBox4.Value)
End Sub
Private Sub TextBox4_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox4_DblClick"
End Sub
Private Sub TextBox4_DropButtonClick()
    L "TextBox4_DropButtonClick"
End Sub
Private Sub TextBox4_Enter()
    L "TextBox4_Enter"
End Sub
Private Sub TextBox4_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "TextBox4_Error"
End Sub
Private Sub TextBox4_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox4_Exit"
    If CancelOn = "TextBox4_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TextBox4_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox4_KeyDown" & " " & KeyCode
End Sub
Private Sub TextBox4_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "TextBox4_KeyPress" & " " & KeyAscii
End Sub
Private Sub TextBox4_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox4_KeyUp" & " " & KeyCode
End Sub
Private Sub TextBox4_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox4_MouseDown" & " " & Button
End Sub
Private Sub TextBox4_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TextBox4_MouseUp" & " " & Button
End Sub
Private Sub CheckBox1_AfterUpdate()
    L "CheckBox1_AfterUpdate"
End Sub
Private Sub CheckBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox1_BeforeUpdate"
    If CancelOn = "CheckBox1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CheckBox1_Change()
    L "CheckBox1_Change" & " " & V(Me.CheckBox1.Value)
End Sub
Private Sub CheckBox1_Click()
    L "CheckBox1_Click"
End Sub
Private Sub CheckBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox1_DblClick"
End Sub
Private Sub CheckBox1_Enter()
    L "CheckBox1_Enter"
End Sub
Private Sub CheckBox1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "CheckBox1_Error"
End Sub
Private Sub CheckBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox1_Exit"
    If CancelOn = "CheckBox1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CheckBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CheckBox1_KeyDown" & " " & KeyCode
End Sub
Private Sub CheckBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "CheckBox1_KeyPress" & " " & KeyAscii
End Sub
Private Sub CheckBox1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CheckBox1_KeyUp" & " " & KeyCode
End Sub
Private Sub CheckBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CheckBox1_MouseDown" & " " & Button
End Sub
Private Sub CheckBox1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CheckBox1_MouseUp" & " " & Button
End Sub
Private Sub CheckBox2_AfterUpdate()
    L "CheckBox2_AfterUpdate"
End Sub
Private Sub CheckBox2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox2_BeforeUpdate"
    If CancelOn = "CheckBox2_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CheckBox2_Change()
    L "CheckBox2_Change" & " " & V(Me.CheckBox2.Value)
End Sub
Private Sub CheckBox2_Click()
    L "CheckBox2_Click"
End Sub
Private Sub CheckBox2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox2_DblClick"
End Sub
Private Sub CheckBox2_Enter()
    L "CheckBox2_Enter"
End Sub
Private Sub CheckBox2_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "CheckBox2_Error"
End Sub
Private Sub CheckBox2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox2_Exit"
    If CancelOn = "CheckBox2_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CheckBox2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CheckBox2_KeyDown" & " " & KeyCode
End Sub
Private Sub CheckBox2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "CheckBox2_KeyPress" & " " & KeyAscii
End Sub
Private Sub CheckBox2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CheckBox2_KeyUp" & " " & KeyCode
End Sub
Private Sub CheckBox2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CheckBox2_MouseDown" & " " & Button
End Sub
Private Sub CheckBox2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CheckBox2_MouseUp" & " " & Button
End Sub
Private Sub CheckBox3_AfterUpdate()
    L "CheckBox3_AfterUpdate"
End Sub
Private Sub CheckBox3_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox3_BeforeUpdate"
    If CancelOn = "CheckBox3_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CheckBox3_Change()
    L "CheckBox3_Change" & " " & V(Me.CheckBox3.Value)
End Sub
Private Sub CheckBox3_Click()
    L "CheckBox3_Click"
End Sub
Private Sub CheckBox3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox3_DblClick"
End Sub
Private Sub CheckBox3_Enter()
    L "CheckBox3_Enter"
End Sub
Private Sub CheckBox3_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "CheckBox3_Error"
End Sub
Private Sub CheckBox3_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "CheckBox3_Exit"
    If CancelOn = "CheckBox3_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CheckBox3_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CheckBox3_KeyDown" & " " & KeyCode
End Sub
Private Sub CheckBox3_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "CheckBox3_KeyPress" & " " & KeyAscii
End Sub
Private Sub CheckBox3_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CheckBox3_KeyUp" & " " & KeyCode
End Sub
Private Sub CheckBox3_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CheckBox3_MouseDown" & " " & Button
End Sub
Private Sub CheckBox3_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CheckBox3_MouseUp" & " " & Button
End Sub
Private Sub OptionButton1_AfterUpdate()
    L "OptionButton1_AfterUpdate"
End Sub
Private Sub OptionButton1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "OptionButton1_BeforeUpdate"
    If CancelOn = "OptionButton1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub OptionButton1_Change()
    L "OptionButton1_Change" & " " & V(Me.OptionButton1.Value)
End Sub
Private Sub OptionButton1_Click()
    L "OptionButton1_Click"
End Sub
Private Sub OptionButton1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "OptionButton1_DblClick"
End Sub
Private Sub OptionButton1_Enter()
    L "OptionButton1_Enter"
End Sub
Private Sub OptionButton1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "OptionButton1_Error"
End Sub
Private Sub OptionButton1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "OptionButton1_Exit"
    If CancelOn = "OptionButton1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub OptionButton1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "OptionButton1_KeyDown" & " " & KeyCode
End Sub
Private Sub OptionButton1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "OptionButton1_KeyPress" & " " & KeyAscii
End Sub
Private Sub OptionButton1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "OptionButton1_KeyUp" & " " & KeyCode
End Sub
Private Sub OptionButton1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "OptionButton1_MouseDown" & " " & Button
End Sub
Private Sub OptionButton1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "OptionButton1_MouseUp" & " " & Button
End Sub
Private Sub OptionButton2_AfterUpdate()
    L "OptionButton2_AfterUpdate"
End Sub
Private Sub OptionButton2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "OptionButton2_BeforeUpdate"
    If CancelOn = "OptionButton2_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub OptionButton2_Change()
    L "OptionButton2_Change" & " " & V(Me.OptionButton2.Value)
End Sub
Private Sub OptionButton2_Click()
    L "OptionButton2_Click"
End Sub
Private Sub OptionButton2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "OptionButton2_DblClick"
End Sub
Private Sub OptionButton2_Enter()
    L "OptionButton2_Enter"
End Sub
Private Sub OptionButton2_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "OptionButton2_Error"
End Sub
Private Sub OptionButton2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "OptionButton2_Exit"
    If CancelOn = "OptionButton2_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub OptionButton2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "OptionButton2_KeyDown" & " " & KeyCode
End Sub
Private Sub OptionButton2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "OptionButton2_KeyPress" & " " & KeyAscii
End Sub
Private Sub OptionButton2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "OptionButton2_KeyUp" & " " & KeyCode
End Sub
Private Sub OptionButton2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "OptionButton2_MouseDown" & " " & Button
End Sub
Private Sub OptionButton2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "OptionButton2_MouseUp" & " " & Button
End Sub
Private Sub ToggleButton1_AfterUpdate()
    L "ToggleButton1_AfterUpdate"
End Sub
Private Sub ToggleButton1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "ToggleButton1_BeforeUpdate"
    If CancelOn = "ToggleButton1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ToggleButton1_Change()
    L "ToggleButton1_Change" & " " & V(Me.ToggleButton1.Value)
End Sub
Private Sub ToggleButton1_Click()
    L "ToggleButton1_Click"
End Sub
Private Sub ToggleButton1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "ToggleButton1_DblClick"
End Sub
Private Sub ToggleButton1_Enter()
    L "ToggleButton1_Enter"
End Sub
Private Sub ToggleButton1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "ToggleButton1_Error"
End Sub
Private Sub ToggleButton1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "ToggleButton1_Exit"
    If CancelOn = "ToggleButton1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ToggleButton1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ToggleButton1_KeyDown" & " " & KeyCode
End Sub
Private Sub ToggleButton1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "ToggleButton1_KeyPress" & " " & KeyAscii
End Sub
Private Sub ToggleButton1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ToggleButton1_KeyUp" & " " & KeyCode
End Sub
Private Sub ToggleButton1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "ToggleButton1_MouseDown" & " " & Button
End Sub
Private Sub ToggleButton1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "ToggleButton1_MouseUp" & " " & Button
End Sub
Private Sub ComboBox1_AfterUpdate()
    L "ComboBox1_AfterUpdate"
End Sub
Private Sub ComboBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "ComboBox1_BeforeUpdate"
    If CancelOn = "ComboBox1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ComboBox1_Change()
    L "ComboBox1_Change" & " " & V(Me.ComboBox1.Value)
End Sub
Private Sub ComboBox1_Click()
    L "ComboBox1_Click"
End Sub
Private Sub ComboBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "ComboBox1_DblClick"
End Sub
Private Sub ComboBox1_DropButtonClick()
    L "ComboBox1_DropButtonClick"
End Sub
Private Sub ComboBox1_Enter()
    L "ComboBox1_Enter"
End Sub
Private Sub ComboBox1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "ComboBox1_Error"
End Sub
Private Sub ComboBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "ComboBox1_Exit"
    If CancelOn = "ComboBox1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ComboBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ComboBox1_KeyDown" & " " & KeyCode
End Sub
Private Sub ComboBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "ComboBox1_KeyPress" & " " & KeyAscii
End Sub
Private Sub ComboBox1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ComboBox1_KeyUp" & " " & KeyCode
End Sub
Private Sub ComboBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "ComboBox1_MouseDown" & " " & Button
End Sub
Private Sub ComboBox1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "ComboBox1_MouseUp" & " " & Button
End Sub
Private Sub ListBox1_AfterUpdate()
    L "ListBox1_AfterUpdate"
End Sub
Private Sub ListBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "ListBox1_BeforeUpdate"
    If CancelOn = "ListBox1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ListBox1_Change()
    L "ListBox1_Change" & " " & V(Me.ListBox1.Value)
End Sub
Private Sub ListBox1_Click()
    L "ListBox1_Click"
End Sub
Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "ListBox1_DblClick"
End Sub
Private Sub ListBox1_Enter()
    L "ListBox1_Enter"
End Sub
Private Sub ListBox1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "ListBox1_Error"
End Sub
Private Sub ListBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "ListBox1_Exit"
    If CancelOn = "ListBox1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ListBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ListBox1_KeyDown" & " " & KeyCode
End Sub
Private Sub ListBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "ListBox1_KeyPress" & " " & KeyAscii
End Sub
Private Sub ListBox1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ListBox1_KeyUp" & " " & KeyCode
End Sub
Private Sub ListBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "ListBox1_MouseDown" & " " & Button
End Sub
Private Sub ListBox1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "ListBox1_MouseUp" & " " & Button
End Sub
Private Sub CommandButton1_Click()
    L "CommandButton1_Click"
End Sub
Private Sub CommandButton1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "CommandButton1_DblClick"
End Sub
Private Sub CommandButton1_Enter()
    L "CommandButton1_Enter"
End Sub
Private Sub CommandButton1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "CommandButton1_Error"
End Sub
Private Sub CommandButton1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "CommandButton1_Exit"
    If CancelOn = "CommandButton1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CommandButton1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CommandButton1_KeyDown" & " " & KeyCode
End Sub
Private Sub CommandButton1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "CommandButton1_KeyPress" & " " & KeyAscii
End Sub
Private Sub CommandButton1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CommandButton1_KeyUp" & " " & KeyCode
End Sub
Private Sub CommandButton1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CommandButton1_MouseDown" & " " & Button
End Sub
Private Sub CommandButton1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CommandButton1_MouseUp" & " " & Button
End Sub
Private Sub CommandButton2_Click()
    L "CommandButton2_Click"
End Sub
Private Sub CommandButton2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "CommandButton2_DblClick"
End Sub
Private Sub CommandButton2_Enter()
    L "CommandButton2_Enter"
End Sub
Private Sub CommandButton2_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "CommandButton2_Error"
End Sub
Private Sub CommandButton2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "CommandButton2_Exit"
    If CancelOn = "CommandButton2_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub CommandButton2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CommandButton2_KeyDown" & " " & KeyCode
End Sub
Private Sub CommandButton2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "CommandButton2_KeyPress" & " " & KeyAscii
End Sub
Private Sub CommandButton2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CommandButton2_KeyUp" & " " & KeyCode
End Sub
Private Sub CommandButton2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CommandButton2_MouseDown" & " " & Button
End Sub
Private Sub CommandButton2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "CommandButton2_MouseUp" & " " & Button
End Sub
Private Sub Frame1_AddControl(ByVal Control As MSForms.Control)
    L "Frame1_AddControl"
End Sub
Private Sub Frame1_Click()
    L "Frame1_Click"
End Sub
Private Sub Frame1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Frame1_DblClick"
End Sub
Private Sub Frame1_Enter()
    L "Frame1_Enter"
End Sub
Private Sub Frame1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "Frame1_Error"
End Sub
Private Sub Frame1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Frame1_Exit"
    If CancelOn = "Frame1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub Frame1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Frame1_KeyDown" & " " & KeyCode
End Sub
Private Sub Frame1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Frame1_KeyPress" & " " & KeyAscii
End Sub
Private Sub Frame1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Frame1_KeyUp" & " " & KeyCode
End Sub
Private Sub Frame1_Layout()
    L "Frame1_Layout"
End Sub
Private Sub Frame1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "Frame1_MouseDown" & " " & Button
End Sub
Private Sub Frame1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "Frame1_MouseUp" & " " & Button
End Sub
Private Sub Frame1_RemoveControl(ByVal Control As MSForms.Control)
    L "Frame1_RemoveControl"
End Sub
Private Sub Frame1_Scroll(ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    L "Frame1_Scroll"
End Sub
Private Sub Frame1_Zoom(Percent As Integer)
    L "Frame1_Zoom"
End Sub
Private Sub MultiPage1_AddControl(ByVal Index As Long, ByVal Control As MSForms.Control)
    L "MultiPage1_AddControl" & " " & Index
End Sub
Private Sub MultiPage1_Change()
    L "MultiPage1_Change" & " " & V(Me.MultiPage1.Value)
End Sub
Private Sub MultiPage1_Click(ByVal Index As Long)
    L "MultiPage1_Click" & " " & Index
End Sub
Private Sub MultiPage1_DblClick(ByVal Index As Long, ByVal Cancel As MSForms.ReturnBoolean)
    L "MultiPage1_DblClick" & " " & Index
End Sub
Private Sub MultiPage1_Enter()
    L "MultiPage1_Enter"
End Sub
Private Sub MultiPage1_Error(ByVal Index As Long, ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "MultiPage1_Error" & " " & Index
End Sub
Private Sub MultiPage1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "MultiPage1_Exit"
    If CancelOn = "MultiPage1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub MultiPage1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "MultiPage1_KeyDown" & " " & KeyCode
End Sub
Private Sub MultiPage1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "MultiPage1_KeyPress" & " " & KeyAscii
End Sub
Private Sub MultiPage1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "MultiPage1_KeyUp" & " " & KeyCode
End Sub
Private Sub MultiPage1_Layout(ByVal Index As Long)
    L "MultiPage1_Layout" & " " & Index
End Sub
Private Sub MultiPage1_MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "MultiPage1_MouseDown" & " " & Button
End Sub
Private Sub MultiPage1_MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "MultiPage1_MouseUp" & " " & Button
End Sub
Private Sub MultiPage1_RemoveControl(ByVal Index As Long, ByVal Control As MSForms.Control)
    L "MultiPage1_RemoveControl" & " " & Index
End Sub
Private Sub MultiPage1_Scroll(ByVal Index As Long, ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    L "MultiPage1_Scroll" & " " & Index
End Sub
Private Sub MultiPage1_Zoom(ByVal Index As Long, Percent As Integer)
    L "MultiPage1_Zoom" & " " & Index
End Sub
Private Sub TabStrip1_Change()
    L "TabStrip1_Change" & " " & V(Me.TabStrip1.Value)
End Sub
Private Sub TabStrip1_Click(ByVal Index As Long)
    L "TabStrip1_Click" & " " & Index
End Sub
Private Sub TabStrip1_DblClick(ByVal Index As Long, ByVal Cancel As MSForms.ReturnBoolean)
    L "TabStrip1_DblClick" & " " & Index
End Sub
Private Sub TabStrip1_Enter()
    L "TabStrip1_Enter"
End Sub
Private Sub TabStrip1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "TabStrip1_Error"
End Sub
Private Sub TabStrip1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "TabStrip1_Exit"
    If CancelOn = "TabStrip1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub TabStrip1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TabStrip1_KeyDown" & " " & KeyCode
End Sub
Private Sub TabStrip1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "TabStrip1_KeyPress" & " " & KeyAscii
End Sub
Private Sub TabStrip1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TabStrip1_KeyUp" & " " & KeyCode
End Sub
Private Sub TabStrip1_MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TabStrip1_MouseDown" & " " & Button
End Sub
Private Sub TabStrip1_MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "TabStrip1_MouseUp" & " " & Button
End Sub
Private Sub SpinButton1_AfterUpdate()
    L "SpinButton1_AfterUpdate"
End Sub
Private Sub SpinButton1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "SpinButton1_BeforeUpdate"
    If CancelOn = "SpinButton1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub SpinButton1_Change()
    L "SpinButton1_Change" & " " & V(Me.SpinButton1.Value)
End Sub
Private Sub SpinButton1_Enter()
    L "SpinButton1_Enter"
End Sub
Private Sub SpinButton1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "SpinButton1_Error"
End Sub
Private Sub SpinButton1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "SpinButton1_Exit"
    If CancelOn = "SpinButton1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub SpinButton1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "SpinButton1_KeyDown" & " " & KeyCode
End Sub
Private Sub SpinButton1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "SpinButton1_KeyPress" & " " & KeyAscii
End Sub
Private Sub SpinButton1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "SpinButton1_KeyUp" & " " & KeyCode
End Sub
Private Sub SpinButton1_SpinDown()
    L "SpinButton1_SpinDown"
End Sub
Private Sub SpinButton1_SpinUp()
    L "SpinButton1_SpinUp"
End Sub
Private Sub ScrollBar1_AfterUpdate()
    L "ScrollBar1_AfterUpdate"
End Sub
Private Sub ScrollBar1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "ScrollBar1_BeforeUpdate"
    If CancelOn = "ScrollBar1_BeforeUpdate" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ScrollBar1_Change()
    L "ScrollBar1_Change" & " " & V(Me.ScrollBar1.Value)
End Sub
Private Sub ScrollBar1_Enter()
    L "ScrollBar1_Enter"
End Sub
Private Sub ScrollBar1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "ScrollBar1_Error"
End Sub
Private Sub ScrollBar1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "ScrollBar1_Exit"
    If CancelOn = "ScrollBar1_Exit" Then Cancel = True: L "   (Cancel)"
End Sub
Private Sub ScrollBar1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ScrollBar1_KeyDown" & " " & KeyCode
End Sub
Private Sub ScrollBar1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "ScrollBar1_KeyPress" & " " & KeyAscii
End Sub
Private Sub ScrollBar1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "ScrollBar1_KeyUp" & " " & KeyCode
End Sub
Private Sub ScrollBar1_Scroll()
    L "ScrollBar1_Scroll"
End Sub
Private Sub Image1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "Image1_Error"
End Sub
Private Sub Image1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "Image1_MouseDown" & " " & Button
End Sub
Private Sub Image1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "Image1_MouseUp" & " " & Button
End Sub
Private Sub Label1_Click()
    L "Label1_Click"
End Sub
Private Sub Label1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Label1_DblClick"
End Sub
Private Sub Label1_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "Label1_Error"
End Sub
Private Sub Label1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "Label1_MouseDown" & " " & Button
End Sub
Private Sub Label1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "Label1_MouseUp" & " " & Button
End Sub
Private Sub UserForm_AddControl(ByVal Control As MSForms.Control)
    L "UserForm_AddControl"
End Sub
Private Sub UserForm_Click()
    L "UserForm_Click"
End Sub
Private Sub UserForm_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "UserForm_DblClick"
End Sub
Private Sub UserForm_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)
    L "UserForm_Error"
End Sub
Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "UserForm_KeyDown" & " " & KeyCode
End Sub
Private Sub UserForm_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "UserForm_KeyPress" & " " & KeyAscii
End Sub
Private Sub UserForm_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "UserForm_KeyUp" & " " & KeyCode
End Sub
Private Sub UserForm_Layout()
    L "UserForm_Layout"
End Sub
Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "UserForm_MouseDown" & " " & Button
End Sub
Private Sub UserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    L "UserForm_MouseUp" & " " & Button
End Sub
Private Sub UserForm_RemoveControl(ByVal Control As MSForms.Control)
    L "UserForm_RemoveControl"
End Sub
Private Sub UserForm_Scroll(ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    L "UserForm_Scroll"
End Sub
Private Sub UserForm_Zoom(Percent As Integer)
    L "UserForm_Zoom"
End Sub
Private Sub UserForm_Initialize()
    L "UserForm_Initialize"
    Dim i As Long
    For i = 1 To 3
        ComboBox1.AddItem "item " & i
        ListBox1.AddItem "row " & i
    Next i
End Sub
Private Sub UserForm_Activate()
    L "UserForm_Activate"
End Sub
Private Sub UserForm_Deactivate()
    L "UserForm_Deactivate"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    L "UserForm_QueryClose" & " " & CloseMode
End Sub
Private Sub UserForm_Resize()
    L "UserForm_Resize"
End Sub
Private Sub UserForm_Terminate()
    L "UserForm_Terminate"
End Sub
