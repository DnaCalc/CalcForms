//! Text boxes with several lines, password boxes, and the open list and editing of a combo box.
mod common;
use common::run_class;

const FORM: &str = r#"Option Explicit
Private F As UserForm
Private R As OxReducer
Private WithEvents Memo As TextBox
Private WithEvents Pick As ComboBox
Private Log As String
Private Refuse As Boolean
Private WithEvents Go As CommandButton
Private WithEvents Whole As UserForm
Private WithEvents Rows As ListBox
Private WithEvents Tick As CheckBox
Private WithEvents First As CommandButton
Private WithEvents Second As CommandButton
Private WithEvents Field As TextBox

Private Sub First_KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
    Log = Log & "1down" & KeyCode & " "
End Sub
Private Sub First_KeyPress(ByVal KeyAscii As ReturnInteger)
    Log = Log & "1press" & KeyAscii & " "
End Sub
Private Sub First_KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
    Log = Log & "1up" & KeyCode & " "
End Sub
Private Sub First_Click()
    Log = Log & "1click "
End Sub
Private Sub Second_Enter()
    Log = Log & "2enter "
End Sub
Private Sub Second_KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
    Log = Log & "2down" & KeyCode & " "
End Sub
Private Sub Second_KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
    Log = Log & "2up" & KeyCode & " "
End Sub
Private Sub Second_Click()
    Log = Log & "2click "
End Sub
Private Sub Field_KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
    Log = Log & "3down" & KeyCode & " "
End Sub

' Space and Enter held for a repeat, on a button, then on a text box beside the Default button.
Public Function HeldKeys() As String
    Dim Ignored As String, I As Long
    Set First = F.Controls.Add("Forms.CommandButton.1", "First")
    Set Second = F.Controls.Add("Forms.CommandButton.1", "Second")
    Set Field = F.Controls.Add("Forms.TextBox.1", "Field")
    Second.Default = True
    First.SetFocus
    For I = 1 To 2
        Ignored = R.DispatchKey("keydown", 32, 0)
        Ignored = R.DispatchChar(" ")
    Next I
    Ignored = R.DispatchKey("keyup", 32, 0)
    Log = Log & "| "
    For I = 1 To 2
        Ignored = R.DispatchKey("keydown", 13, 0)
    Next I
    Ignored = R.DispatchKey("keyup", 13, 0)
    Log = Log & "| "
    Field.SetFocus
    For I = 1 To 2
        Ignored = R.DispatchKey("keydown", 13, 0)
    Next I
    Ignored = R.DispatchKey("keyup", 13, 0)
    HeldKeys = Log & R.FocusName
End Function

Private Sub Go_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Log = Log & "down" & Button & " "
End Sub
Private Sub Go_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Log = Log & "move" & X & " "
End Sub
Private Sub Go_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Log = Log & "up" & Button & " "
End Sub
Private Sub Go_Click()
    Log = Log & "click "
End Sub
Private Sub Rows_Change()
    Log = Log & "change" & Rows.ListIndex & " "
End Sub
Private Sub Rows_Click()
    Log = Log & "click" & Rows.ListIndex & " "
End Sub
Private Sub Tick_Change()
    Log = Log & "change:" & IIf(IsNull(Tick.Value), "null", Tick.Value) & " "
End Sub
Private Sub Tick_Click()
    Log = Log & "click "
End Sub
Private Sub Whole_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Log = Log & "form" & Button & " "
End Sub

Public Function Buttons() As String
    Dim Ignored As String
    Set Whole = F
    Set Go = F.Controls.Add("Forms.CommandButton.1", "Go")
    Go.Move 10, 100, 60, 24
    Memo.SetFocus
    Ignored = R.Dispatch("mousemove", 20, 110, 0, 0)
    Ignored = R.Dispatch("mousedown", 20, 110, 2, 0)
    Ignored = R.Dispatch("mouseup", 200, 190, 2, 0)
    Ignored = R.Dispatch("mousedown", 200, 190, 2, 0)
    Buttons = Log & R.FocusName
End Function

' Microsoft's page on CommandButton's Click: the space bar and Enter press the button with the focus, and Enter the
' Default button only where no other button has it.
Public Function PressedByKeys() As String
    Dim Other As CommandButton, Ignored As String
    Set Go = F.Controls.Add("Forms.CommandButton.1", "Go")
    Set Other = F.Controls.Add("Forms.CommandButton.1", "Other")
    Other.Default = True
    Go.SetFocus
    Ignored = R.DispatchKey("keydown", 13, 0)
    Log = Log & "| "
    Ignored = R.DispatchKey("keydown", 32, 0)
    Ignored = R.DispatchKey("keydown", 32, 0)
    Log = Log & "held "
    Ignored = R.DispatchKey("keyup", 32, 0)
    Ignored = R.DispatchKey("keyup", 32, 0)
    Log = Log & "| "
    Ignored = R.DispatchKey("keydown", 32, 0)
    Other.SetFocus
    Ignored = R.DispatchKey("keyup", 32, 0)
    PressedByKeys = Log & R.FocusName
End Function

' A long list filled row by row. The texts are made once, when it is drawn.
Public Function LongList() As String
    Dim I As Long
    Set Rows = F.Controls.Add("Forms.ListBox.1", "Rows")
    Rows.ColumnCount = 4
    For I = 0 To 1999
        Rows.AddItem "row " & I
        Rows.List(I, 3) = "last " & I
    Next I
    CalcFormsHostRender
    LongList = Rows.ListCount & Rows.List(1999, 3) & " " & Rows.Core.MeasureTextCount
End Function

' A form that is closed for good lets go of its controls. Code can go on with the ones it holds.
Public Function Dissolved() As String
    Dim Form As UserForm, Inner As TextBox, Box As Frame, Book As MultiPage
    Dim Strip As TabStrip, Keys As OxReducer
    Set Form = New UserForm
    Set Box = Form.Controls.Add("Forms.Frame.1", "Box")
    Set Inner = Box.Controls.Add("Forms.TextBox.1", "Inner")
    Set Book = Form.Controls.Add("Forms.MultiPage.1", "Book")
    Set Strip = Form.Controls.Add("Forms.TabStrip.1", "Strip")
    Inner.Text = "kept"
    Set Keys = New OxReducer
    Keys.Init Form
    Keys.Dispatch "show", 0, 0, 0, 0
    Form.Render 96, 96
    Keys.Dissolve
    Form.Dissolve
    Dissolved = Form.Controls.Count & Box.Controls.Count & (Form.ControlByName("Inner") Is Nothing) & Inner.Text
    Inner.Text = "changed"
    Inner.Font.Size = 12
    Inner.Left = 30
    Dissolved = Dissolved & " " & Inner.Text & Inner.Font.Size & Inner.Left & Strip.Tabs.Count
End Function

' What Excel 16.0 answered on 23 December 2026.
Public Function RowClicks() As String
    Set Rows = F.Controls.Add("Forms.ListBox.1", "Rows")
    Rows.Move 10, 60, 80, 60
    Rows.AddItem "A"
    Rows.AddItem "B"
    Rows.AddItem "C"
    Rows.List(0, 1) = "x"
    F.Render 96, 96
    RowClicks = Rows.List(0, 1)
    On Error Resume Next
    Rows.List(0, 10) = "x"
    RowClicks = RowClicks & " " & Err.Number & " | "
    On Error GoTo 0
    Mouse "mousedown", 20, 66
    Mouse "mouseup", 20, 66
    Mouse "mousedown", 20, 66
    Mouse "mouseup", 20, 66
    Press 40
    RowClicks = RowClicks & Log & "| "
    Log = ""
    Pick.SetFocus
    Press 40
    Press 40
    RowClicks = RowClicks & Log
End Function

Public Function Ticks() As String
    Dim Ignored As String, I As Long
    Set Tick = F.Controls.Add("Forms.CheckBox.1", "Tick")
    Tick.Move 10, 60, 80, 18
    Tick.TripleState = True
    Tick.Value = False
    Log = ""
    F.Render 96, 96
    For I = 1 To 3
        Mouse "mousedown", 15, 68
        Mouse "mouseup", 15, 68
    Next I
    Ticks = Log
End Function

Public Function Constants() As String
    Dim Scroll As fmScrollAction
    Scroll = fmScrollActionLineUp
    Constants = fmTextAlignRight & " " & fmPictureSizeModeZoom & " " & fmEnterFieldBehaviorRecallSelection & " " & Scroll
End Function

Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 300
    F.Height = 200
    Set Memo = F.Controls.Add("Forms.TextBox.1", "Memo")
    Memo.Move 10, 10, 72, 40
    Set Pick = F.Controls.Add("Forms.ComboBox.1", "Pick")
    Pick.Move 100, 10, 90, 18
    Pick.AddItem "Small"
    Pick.AddItem "Medium"
    Pick.AddItem "Large"
    Set R = New OxReducer
    R.Init F
    Log = R.Dispatch("show", 0, 0, 0, 0)
    Log = ""
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub

Private Sub Pick_Change()
    Log = Log & "Change(" & Pick.Text & ") "
End Sub
Private Sub Pick_Click()
    Log = Log & "Click(" & Pick.ListIndex & ") "
End Sub

Private Sub Press(ByVal Code As Integer, Optional ByVal Shift As Integer)
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Code, Shift)
    F.Render 96, 96
End Sub
Private Sub TypeText(ByVal Text As String)
    Dim I As Long, Ignored As String
    For I = 1 To Len(Text)
        Ignored = R.DispatchChar(Mid$(Text, I, 1))
    Next I
    F.Render 96, 96
End Sub
Private Sub Mouse(ByVal Kind As String, ByVal X As Long, ByVal Y As Long)
    Dim Ignored As String
    Ignored = R.Dispatch(Kind, X, Y, 1, 0)
    F.Render 96, 96
End Sub

Public Function Lines() As String
    Memo.MultiLine = True
    Memo.SetFocus
    ' The box is 60 points wide inside, and a letter is 4: 15 letters.
    Memo.Text = "one two three four" & vbCrLf & "five"
    Memo.SelStart = 0
    F.Render 96, 96
    Lines = "lines=" & Memo.LineCount
    Press 40
    Press 40
    Lines = Lines & " down2=" & Memo.SelStart & " line=" & Memo.CurLine
    Press 35
    Lines = Lines & " end=" & Memo.SelStart
    Press 38
    Lines = Lines & " up=" & Memo.SelStart
    Press 13
    Lines = Lines & " enter=" & Len(Memo.Text)
    Memo.EnterKeyBehavior = True
    Press 13
    Lines = Lines & " behavior=" & Len(Memo.Text)
    Mouse "mousedown", 20, 14
    Lines = Lines & " click=" & Memo.SelStart
    Memo.Locked = True
    TypeText "x"
    Lines = Lines & " locked=" & Len(Memo.Text)
End Function

Public Function Password() As String
    Memo.SetFocus
    Memo.PasswordChar = "*"
    Memo.MaxLength = 4
    TypeText "secret"
    Password = Memo.Text & " " & Memo.TextLength & " " & InStr(R.AccessibilitySnapshot, "secr") & _
        " " & (InStr(R.AccessibilitySnapshot, "value=****") > 0)
    Press 65, 2
    Press 67, 2
    Password = Password & " [" & R.TakeCopied & "]"
End Function

Public Function Picks() As String
    ' The drop button, then the second row of the list under the box.
    Mouse "mousedown", 185, 18
    Mouse "mouseup", 185, 18
    Picks = "open=" & Pick.DropDownOpen
    Mouse "mousedown", 120, 45
    Mouse "mouseup", 120, 45
    Picks = Picks & " " & Log & "open=" & Pick.DropDownOpen
    Log = ""
    ' A press beside the list closes it.
    Mouse "mousedown", 185, 18
    Mouse "mouseup", 185, 18
    Mouse "mousedown", 250, 150
    Picks = Picks & " beside=" & Pick.DropDownOpen & " " & Log
End Function

Public Function Edits() As String
    Pick.SetFocus
    TypeText "l"
    Edits = Pick.Text & "/" & Pick.SelText
    Press 8
    Edits = Edits & " back=" & Pick.Text
    Press 36
    TypeText "X"
    Edits = Edits & " home=" & Pick.Text & " found=" & Pick.MatchFound
    Pick.Style = 2
    TypeText "m"
    Edits = Edits & " list=" & Pick.Text
    On Error Resume Next
    Pick.Text = "None"
    Edits = Edits & " wrong=" & Err.Number
End Function

Public Function Clip() As String
    Dim Data As Object
    Set Data = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    Data.SetText "XY"
    Data.PutInClipboard
    Memo.Text = "abcdef"
    Memo.SelStart = 1
    Memo.SelLength = 0
    Memo.Copy
    Clip = Memo.CanPaste & " "
    Memo.Paste
    Clip = Clip & Memo.Text & " " & Memo.SelStart
    Memo.SelStart = 4
    Memo.SelLength = 2
    Memo.Cut
    Clip = Clip & " " & Memo.Text
    Pick.Text = "Large"
    Pick.SelStart = 0
    Pick.SelLength = 5
    Pick.Paste
    Clip = Clip & " " & Pick.Text
    Pick.SelStart = 1
    Pick.SelLength = 1
    Pick.Copy
    Memo.SelStart = 0
    Memo.SelLength = Len(Memo.Text)
    Memo.Paste
    Clip = Clip & " " & Memo.Text
    Memo.PasswordChar = "*"
    Memo.SelStart = 0
    Memo.SelLength = 1
    Memo.Copy
    Data.GetFromClipboard
    Clip = Clip & " " & Data.GetText
End Function

Private Sub Memo_Change()
    Log = Log & "change "
End Sub
Private Sub Memo_BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As Integer, ByVal Shift As Integer)
    Log = Log & "before" & Action & " "
    If Refuse Then Cancel.Value = True
End Sub
Private Sub PutText(ByVal Text As String)
    Dim Data As Object
    Set Data = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    Data.SetText Text
    Data.PutInClipboard
End Sub
Private Function Try(ByVal Text As String, ByVal Start As Long, ByVal Length As Long) As String
    Memo.Text = "abcdef"
    Memo.SelStart = Start
    Memo.SelLength = Length
    PutText Text
    Log = ""
    Memo.Paste
    Try = Replace(Memo.Text, vbCrLf, "/") & "," & Memo.SelStart & "," & Memo.SelLength & " " & Log & "|"
End Function

' Rows A 5 to 13 of Excel 16.0.20729's answers.
Public Function Pasting() As String
    Dim Was As Boolean
    Was = Memo.MultiLine
    Memo.MultiLine = False
    Pasting = Try("XY", 2, 0) & Try("XY", 2, 2)
    Refuse = True
    Pasting = Pasting & Try("XY", 2, 2)
    Refuse = False
    Memo.Locked = True
    Pasting = Pasting & Try("XY", 1, 3) & Memo.CanPaste & "|"
    Memo.Locked = False
    Memo.Enabled = False
    Pasting = Pasting & Try("XY", 2, 0) & Memo.CanPaste & "|"
    Memo.Enabled = True
    Memo.MaxLength = 7
    Pasting = Pasting & Try("UVWXYZ", 6, 0) & Try("UVWXYZ", 1, 3)
    Memo.MaxLength = 0
    Pasting = Pasting & Try("one" & vbCrLf & "two", 6, 0)
    Memo.MultiLine = True
    Pasting = Pasting & Try("one" & vbCrLf & "two", 6, 0)
    Pick.Text = ""
    PutText "one" & vbCrLf & "two"
    Pick.Paste
    Pasting = Pasting & Pick.Text
End Function

' Part C of the same answers: a drop-down list.
Public Function ListClip() As String
    Dim Trail As String
    Pick.Style = fmStyleDropDownList
    Pick.List = Array("first", "second")
    Pick.Text = "second"
    ListClip = Pick.SelLength & " "
    Pick.SelStart = 1
    Pick.SelLength = 3
    PutText "first"
    Log = ""
    Pick.Paste
    Trail = Log
    ListClip = ListClip & Pick.Text & "," & Pick.SelStart & "," & Pick.SelLength & " "
    Pick.Text = "second"
    Pick.SelStart = 1
    Pick.SelLength = 3
    Log = ""
    Pick.Cut
    Trail = Trail & Log
    ListClip = ListClip & Pick.Text & "," & Pick.SelStart & "," & Pick.SelLength & "," & Pick.ListIndex & " " & Trail
    Pick.Style = fmStyleDropDownCombo
End Function
Private Sub Pick_BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As Integer, ByVal Shift As Integer)
    Log = Log & "before" & Action & " "
End Sub

Private Function Codes(ByVal Text As String) As String
    Codes = Replace(Replace(Text, vbCr, "r"), vbLf, "n")
End Function
Private Function Chosen(ByVal Start As Long, ByVal Length As Long) As String
    Memo.SelStart = Start
    Memo.SelLength = Length
    Chosen = Memo.SelStart & "," & Memo.SelLength & "," & Codes(Memo.SelText) & " "
End Function

' form-breaks.tsv of Excel 16.0.20729: a line break in a text box of several lines.
Public Function Breaks() As String
    Dim Break As Variant
    Memo.MultiLine = True
    For Each Break In Array(vbCrLf, vbLf, vbCr)
        Memo.Text = "ab" & Break & "cd" & Break & "ef"
        Breaks = Breaks & Codes(Memo.Text) & " " & Memo.TextLength & " " & Memo.LineCount & " " & _
            Chosen(2, 1) & Chosen(2, 2) & Chosen(2, 3) & Chosen(0, 99) & Chosen(99, 0) & "|"
    Next
    Memo.SelStart = 1
    Memo.SelLength = 3
    Log = ""
    Memo.SelText = "X"
    Breaks = Breaks & Codes(Memo.Text) & " " & Memo.SelStart & "," & Memo.SelLength & " " & Log & "|"
    Memo.Text = "ab" & vbLf & "cd" & vbLf & "ef"
    F.Render 96, 96
    Memo.SelStart = 2
    Breaks = Breaks & Memo.CurLine & " "
    Memo.SelStart = 3
    Breaks = Breaks & Memo.CurLine & " " & Memo.CurX & " "
    Memo.SelStart = 5
    Breaks = Breaks & Memo.CurLine & " "
    Memo.SelStart = 6
    Breaks = Breaks & Memo.CurLine & " " & Memo.CurX & "|"
    Memo.Text = "ab"
    Memo.MaxLength = 4
    Memo.SelStart = 2
    PutText vbCrLf & "cd"
    Log = ""
    Memo.Paste
    Breaks = Breaks & Codes(Memo.Text) & " " & Memo.SelStart & " " & Log
    Memo.Text = "ab" & vbCrLf & "cd"
    Breaks = Breaks & Memo.TextLength
End Function

Public Function CaretPlace() As String
    Memo.MultiLine = True
    Memo.Width = 120
    Memo.Text = "one two" & vbCrLf & "three"
    F.Render 96, 96
    Memo.SelStart = 0
    CaretPlace = Memo.CurX & " " & Memo.CurY & " " & (Memo.CurTargetX = Memo.CurX)
    Memo.SelStart = 8
    CaretPlace = CaretPlace & "|" & Memo.CurX & " " & (Memo.CurY > 105) & " " & Memo.CurLine
    Memo.SelStart = 3
    CaretPlace = CaretPlace & "|" & (Memo.CurX > 317)
    Memo.SelStart = 11
    Memo.CurX = 0
    CaretPlace = CaretPlace & "|" & Memo.SelStart & " " & Memo.CurLine
    Memo.CurX = -5
    CaretPlace = CaretPlace & " " & Memo.SelStart
    On Error Resume Next
    Memo.CurLine = 9
    CaretPlace = CaretPlace & "|" & Err.Number & " " & Memo.SelStart
End Function

' combo-values.tsv of Excel 16.0.20729: the Value and Text that code gives, for both styles, with rows and without.
' MSForms ends its messages with a zero character, which the file leaves out.
Public Function Given() As String
    Dim Style As Variant, Match As Variant, Filled As Variant, T As Variant, A As String, M As String
    For Each Style In Array(0, 2)
    For Each Match In Array(False, True)
    For Each Filled In Array(False, True)
        For Each T In Array("two", "other", "", Empty, Null, 2)
            On Error Resume Next
            Pick.Style = 0: Pick.MatchRequired = False: Pick.Value = "": Pick.Clear
            Pick.MatchRequired = Match: Pick.Style = Style
            If Filled Then Pick.List = Array("one", "two", "2")
            M = "Style " & Style & ", MatchRequired " & Match & ", " & IIf(Filled, "one, two, 2", "no items")
            Err.Clear: Pick.Value = T
            If Err.Number <> 0 Then A = "error " & Err.Number & " " & Err.Description Else A = "done"
            Err.Clear: A = A & " | Value " & TypeName(Pick.Value) & " [" & Pick.Value & "] Text [" & Pick.Text & "] ListIndex " & Pick.ListIndex
            Given = Given & M & ": Value = " & TypeName(T) & " [" & T & "]" & vbTab & A & vbLf
            If Not IsNull(T) Then
                Pick.ListIndex = -1: Err.Clear: Pick.Text = T
                If Err.Number <> 0 Then A = "error " & Err.Number & " " & Err.Description Else A = "done"
                Err.Clear: A = A & " | Text [" & Pick.Text & "] ListIndex " & Pick.ListIndex
                Given = Given & M & ": Text = " & TypeName(T) & " [" & T & "]" & vbTab & A & vbLf
            End If
            On Error GoTo 0
        Next
    Next
    Next
    Next
End Function

Public Function Members() As String
    Pick.ColumnCount = 3
    Pick.ColumnWidths = "50;0 pt;1 in"
    Pick.FontBold = True
    Members = Pick.ColumnWidths & " " & Pick.Font.Weight & " " & (Pick.Parent Is F) & " " & Pick.Object.Name
    Pick.Clear
    Members = Members & " " & Pick.ColumnWidths
    Memo.ZOrder 0
    Pick.Move 10, 10
    Mouse "mousedown", 20, 18
    Members = Members & " front=" & R.FocusName
    Pick.ZOrder
    Mouse "mousedown", 20, 18
    Members = Members & " front=" & R.FocusName
End Function
"#;

fn run(member: &str) -> String {
    run_class(FORM.to_owned(), "TextAndLists", member)
}

/// On Windows the clipboard is the machine's own, which every test shares.
fn run_with_clipboard(member: &str) -> String {
    static CLIPBOARD: std::sync::Mutex<()> = std::sync::Mutex::new(());
    let _alone = CLIPBOARD
        .lock()
        .unwrap_or_else(std::sync::PoisonError::into_inner);
    run(member)
}

#[test]
fn a_text_box_with_several_lines_wraps_moves_and_edits_by_line() {
    // Lines: "one two three " (0), "four" (14), "five" (19).
    assert_eq!(
        run("Lines"),
        "lines=3 down2=19 line=2 end=23 up=18 enter=24 behavior=26 click=0 locked=26"
    );
}

#[test]
fn a_row_is_clicked_by_the_mouse_or_a_key_only_when_it_is_another() {
    assert_eq!(
        run("RowClicks"),
        "x 380 | change0 click0 change1 click1 | Change(Small) Click(0) Change(Medium) Click(1) "
    );
}

#[test]
fn a_check_box_with_three_states_goes_through_null() {
    assert_eq!(
        run("Ticks"),
        "change:null change:True click change:False click "
    );
}

#[test]
fn the_constants_of_the_forms_library_are_known() {
    assert_eq!(run("Constants"), "3 3 1 1");
}

#[test]
fn a_password_box_shows_and_copies_no_letters() {
    assert_eq!(run_with_clipboard("Password"), "secr 4 0 True []");
}

#[test]
fn code_copies_cuts_and_pastes_the_selected_text() {
    assert_eq!(run_with_clipboard("Clip"), "True aXYbcdef 3 aXYbef cd d d");
}

/// Excel 16.0.20729, 27 December 2026.
#[test]
fn code_pastes_as_in_excel() {
    assert_eq!(
        run_with_clipboard("Pasting"),
        "abXYcdef,4,0 before2 change |abXYef,4,0 before2 change |abcdef,2,2 before2 |abcdef,1,3 before2 |False|\
         abXYcdef,4,0 before2 change |True|abcdefU,7,0 before2 change |aUVWXef,5,0 before2 change |\
         abcdefone,9,0 before2 change |abcdefone/two,13,0 before2 change |one"
    );
    assert_eq!(
        run_with_clipboard("ListClip"),
        "6 sfirstnd,6,0 snd,1,0,1 before2 "
    );
}

/// SelStart, SelLength, SelText and MaxLength count a line break as one letter, Text and TextLength as two.
#[test]
fn code_counts_a_line_break_as_excel_does() {
    let picked = "abrncdrnef 10 3 2,1,r 2,2,rc 2,3,rcd 0,8,abrcdref 8,0, |";
    assert_eq!(
        run_with_clipboard("Breaks"),
        picked.repeat(3) + "aXdrnef 2,0 change |0 1 317 1 2 317|abrnc 4 before2 change 6"
    );
}

/// Excel 16.0.20729: 317 and 105 at the start, setting CurX goes to the first line, CurLine past the end is error 440.
#[test]
fn code_reads_and_moves_the_caret() {
    assert_eq!(
        run("CaretPlace"),
        "317 105 True|317 True 1|True|0 0 0|440 0"
    );
}

#[test]
fn the_mouse_picks_a_row_of_the_open_list() {
    assert_eq!(
        run("Picks"),
        "open=True Change(Medium) Click(1) open=False beside=False "
    );
}

#[test]
fn a_combo_box_edits_its_text_and_completes_it_from_the_rows() {
    assert_eq!(
        run("Edits"),
        "Large/arge back=L home=XL found=False list=Medium wrong=380"
    );
}

#[test]
fn members_of_every_control() {
    assert_eq!(
        run("Members"),
        "50 pt;0 pt;72 pt 700 True Pick 50 pt;0 pt;72 pt front=Memo front=Pick"
    );
}

#[test]
fn the_right_button_moves_the_focus_and_clicks_nothing() {
    assert_eq!(run("Buttons"), "move10 down2 up2 form2 Go");
}

#[test]
fn enter_and_the_space_bar_press_the_button_with_the_focus() {
    assert_eq!(run("PressedByKeys"), "click | held click | Other");
}

#[test]
fn a_long_list_fills_row_by_row() {
    let started = std::time::Instant::now();
    assert_eq!(run("LongList"), "2000last 1999 8000");
    // Making every row's text at each AddItem took minutes.
    assert!(started.elapsed().as_secs() < 60, "{:?}", started.elapsed());
}

#[test]
fn a_closed_form_lets_go_of_its_controls() {
    assert_eq!(run("Dissolved"), "00Truekept changed12302");
}

/// What Excel 16.0.20625 answered on 24 December 2026, with the keys sent as window messages.
#[test]
fn held_space_clicks_once_and_held_enter_at_each_repeat() {
    assert_eq!(
        run("HeldKeys"),
        "1down32 1press32 1down32 1press32 1up32 1click \
         | 1down13 1click 1down13 1click 1up13 \
         | 3down13 2enter 2click 2down13 2click 2up13 Second"
    );
}

#[test]
fn a_combo_box_takes_the_values_that_it_takes_in_excel() {
    let own = run("Given");
    let excel = include_str!("fixtures/combo-values.tsv");
    let wrong: Vec<_> = own
        .lines()
        .zip(excel.lines())
        .filter(|(own, excel)| own.trim_end() != excel.trim_end())
        .collect();
    assert!(wrong.is_empty(), "ours, then Excel's: {wrong:#?}");
    assert_eq!(own.lines().count(), 88);
}
