//! Forms, Frames and MultiPages: their scroll bars, pages and tabs.
mod common;
use common::run_class;

const FORM: &str = r#"Option Explicit
Private WithEvents F As UserForm
Private R As OxReducer
Private WithEvents Low As CommandButton
Private Log As String
Private Halve As Boolean
Private WithEvents Rows As ListBox
Private WithEvents Pick As ComboBox

Private Sub Low_Click()
    Log = Log & "low "
End Sub
Private Sub F_Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)
    Log = Log & "scroll" & ActionX & "," & ActionY & ":" & RequestDx & "," & RequestDy & " "
    If Halve Then ActualDy.Value = RequestDy / 2
End Sub

Private Sub Rows_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Log = Log & "down "
End Sub
Private Sub Rows_Change()
    Log = Log & "change "
End Sub
Private Sub Rows_Click()
    Log = Log & "click "
End Sub
Private Sub Pick_Click()
    Log = Log & "pick" & Pick.Text & " "
End Sub
Private Sub F_ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant, ByRef Done As Boolean)
    Dim Cells(1 To 5, 1 To 2) As Variant, Above(1 To 1, 1 To 2) As Variant, I As Long
    Above(1, 1) = "Head one"
    Above(1, 2) = "Head two"
    For I = 1 To 5
        Cells(I, 1) = "a" & (I + 1)
        Cells(I, 2) = "b" & (I + 1)
    Next I
    If Heads Then Value = Above Else Value = Cells
    If Address = "Mixed" Then
        Value = Array(0)
        ReDim Value(1 To 5, 1 To 1)
        Value(1, 1) = 1#
        Value(2, 1) = "b"
        Value(3, 1) = #1/1/2000#
        Value(4, 1) = 2.5
    End If
    Done = True
End Sub

Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 200
    F.Height = 100
    Set Low = F.Controls.Add("Forms.CommandButton.1", "Low")
    Low.Move 10, 250, 60, 20
    Set R = New OxReducer
    R.Init F
    Log = R.Dispatch("show", 0, 0, 0, 0)
    F.MarkInitialized
    F.ScrollTop = 0
    Log = ""
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Private Sub Mouse(ByVal Kind As String, ByVal X As Long, ByVal Y As Long)
    Dim Ignored As String
    Ignored = R.Dispatch(Kind, X, Y, 1, 0)
    F.Render 96, 96
End Sub
Private Sub ClickAt(ByVal X As Long, ByVal Y As Long)
    Mouse "mousedown", X, Y
    Mouse "mouseup", X, Y
End Sub

Public Function Whole() As String
    Whole = F.ViewWidth & "x" & F.ViewHeight & " "
    F.ScrollBars = fmScrollBarsVertical
    F.ScrollHeight = 300
    F.Render 96, 96
    Whole = Whole & F.ViewWidth & "x" & F.ViewHeight & " | "
    ClickAt 195, 95
    ClickAt 195, 70
    F.Scroll fmScrollActionNoChange, fmScrollActionEnd
    F.Render 96, 96
    ClickAt 20, 60
    Whole = Whole & Log & F.ScrollTop & " | "
    Log = ""
    F.ScrollTop = 9999
    Whole = Whole & "[" & Log & "] "
    Halve = True
    F.ScrollTop = 0
    Whole = Whole & Log & F.ScrollTop
End Function

' A held arrow or track goes on while the pointer is on it, and until the thumb is under it.
Private Sub Hold(ByVal X As Long, ByVal Y As Long, ByVal Times As Long)
    Dim I As Long
    For I = 1 To Times
        Mouse "repeat", X, Y
    Next I
End Sub
Public Function Held() As String
    Dim Spin As SpinButton, Bar As ScrollBar, List As ListBox, I As Long
    F.ScrollBars = fmScrollBarsVertical
    F.ScrollHeight = 300
    F.Render 96, 96
    Mouse "mousedown", 195, 95
    Held = R.RepeatDelay & " "
    Hold 195, 95, 2
    Hold 100, 95, 1
    Mouse "mouseup", 195, 95
    Held = Held & R.RepeatDelay & " "
    Hold 195, 95, 1
    Held = Held & F.ScrollTop & " "
    F.ScrollTop = 0
    Mouse "mousedown", 195, 70
    Hold 195, 70, 5
    Held = Held & F.ScrollTop & " "
    Mouse "mouseup", 195, 70
    Mouse "mousedown", 195, 70
    Held = Held & R.RepeatDelay & " | "
    Mouse "mouseup", 195, 70
    F.ScrollBars = fmScrollBarsNone
    F.ScrollTop = 0

    Set Spin = F.Controls.Add("Forms.SpinButton.1", "Spin")
    Spin.Move 10, 10, 15, 40
    Spin.Delay = 20
    F.Render 96, 96
    Mouse "mousedown", 15, 15
    Held = Held & R.RepeatDelay & " "
    Hold 15, 15, 3
    Hold 15, 45, 1
    Hold 90, 15, 1
    Mouse "mouseup", 15, 15
    ' The second of two quick presses.
    Mouse "dblclick", 15, 15
    Mouse "mouseup", 15, 15
    Held = Held & Spin.Value & " "
    Mouse "mousedown", 15, 15
    Spin.Enabled = False
    Hold 15, 15, 1
    Mouse "mouseup", 15, 15
    Held = Held & Spin.Value & " | "

    Set Bar = F.Controls.Add("Forms.ScrollBar.1", "Bar")
    Bar.Move 40, 10, 100, 15
    Bar.Max = 100
    Bar.LargeChange = 10
    F.Render 96, 96
    Mouse "mousedown", 137, 15
    Held = Held & R.RepeatDelay & " "
    Hold 137, 15, 2
    Mouse "mouseup", 137, 15
    Held = Held & Bar.Value & " "
    Mouse "mousedown", 90, 15
    Hold 90, 15, 20
    Mouse "mouseup", 90, 15
    Held = Held & (Bar.Value > 30 And Bar.Value < 70) & " | "

    Set List = F.Controls.Add("Forms.ListBox.1", "List")
    List.Move 40, 30, 60, 50
    For I = 1 To 30
        List.AddItem CStr(I)
    Next I
    F.Render 96, 96
    Mouse "mousedown", 95, 75
    Held = Held & R.RepeatDelay & " "
    Hold 95, 75, 4
    Mouse "mouseup", 95, 75
    Held = Held & List.TopIndex & " " & List.ListIndex
End Function

' The thumb follows the mouse, also outside the bar, until the button comes up.
Public Function Dragged() As String
    F.ScrollBars = fmScrollBarsBoth
    F.ScrollHeight = 300
    F.ScrollWidth = 400
    F.Render 96, 96
    Mouse "mousedown", 195, 15
    Mouse "mousemove", 100, 25
    Mouse "mousemove", 100, 500
    Mouse "mouseup", 100, 500
    Mouse "mousemove", 100, 15
    Dragged = F.ScrollLeft & " " & F.ScrollTop
End Function

' The focus brings its control into view; a press leaves the form where it is.
Public Function Focused() As String
    Dim Ignored As String, First As Object
    F.ScrollBars = fmScrollBarsVertical
    F.ScrollHeight = 300
    Set First = F.Controls.Add("Forms.CommandButton.1", "First")
    First.Move 10, 90, 60, 20
    F.Render 96, 96
    ClickAt 20, 95
    Focused = R.FocusName & F.ScrollTop
    Low.SetFocus
    Focused = Focused & " " & R.FocusName & F.ScrollTop
End Function

Public Function Inner() As String
    Dim Box As Frame, Inside As Object, Book As MultiPage, Sheet As Page
    Set Box = F.Controls.Add("Forms.Frame.1", "Box")
    Box.Move 0, 0, 100, 100
    Set Inside = Box.Controls.Add("Forms.CheckBox.1", "Inside")
    Inside.Move 0, 150, 80, 18
    Inner = Box.InsideWidth & " "
    Box.ScrollBars = fmScrollBarsVertical
    Box.ScrollHeight = 200
    Inner = Inner & Box.InsideWidth & " "
    F.Render 96, 96
    ClickAt 90, 92
    Inner = Inner & Box.ScrollTop & " "
    Box.ScrollTop = 200
    F.Render 96, 96
    ClickAt 10, 63
    Inner = Inner & Box.ScrollTop & " " & Inside.Value & " | "
    Set Book = F.Controls.Add("Forms.MultiPage.1", "Book")
    Book.Pages.Clear
    Book.Move 100, 0, 100, 100
    If Book.Pages.Count = 0 Then Book.Pages.Add "One"
    Set Sheet = Book.Pages(0)
    Set Inside = Sheet.Controls.Add("Forms.CheckBox.1", "Paged")
    Inside.Move 0, 150, 60, 18
    F.Render 96, 96
    Sheet.ScrollBars = fmScrollBarsVertical
    Sheet.ScrollHeight = 200
    F.Render 96, 96
    Inside.SetFocus
    F.Render 96, 96
    Inner = Inner & (Sheet.ScrollTop > 0) & " " & (Inside.Core.PaintTop + 18 <= 100) & " " & Sheet.ActiveControl.Name
End Function

' Excel's answers of 23 December: a form with ScrollBars = 2, ScrollHeight twice InsideHeight.
Public Function Steps() As String
    Dim B As CommandButton, C As Object, Fr As Frame, Book As MultiPage, I As Long, T As TextBox
    F.ScrollBars = fmScrollBarsVertical
    F.ScrollHeight = F.ViewHeight * 2
    F.Scroll 0, fmScrollActionLineDown
    F.Scroll 0, fmScrollActionPageDown
    F.ScrollTop = F.ViewHeight - 0.5
    Log = ""
    F.Scroll 0, fmScrollActionLineDown
    Steps = Log & F.ScrollTop & " "
    Log = ""
    F.Scroll 0, fmScrollActionLineDown
    Steps = Steps & Log & F.ScrollTop & " "
    Log = ""
    F.Scroll 0, fmScrollActionPageUp
    Steps = Steps & Log & F.ScrollTop & " | "
    F.ScrollTop = 0
    Set Book = F.Controls.Add("Forms.MultiPage.1", "Book")
    Book.Pages.Add
    Book.Pages.Add "Second"
    Steps = Steps & Book.Pages(2).Name & Book.Pages(3).Caption & " "
    Book.Value = 1
    Book.Pages(1).Visible = False
    Steps = Steps & Book.Value
    Book.Pages(1).Visible = True
    Steps = Steps & Book.Value
    Book.Value = 3
    Book.Pages(3).Visible = False
    Steps = Steps & Book.Value
    For I = 0 To 3
        Book.Pages(I).Visible = False
    Next I
    Steps = Steps & Book.Value & " | "
    F.Font.Name = "Arial"
    F.Font.Size = 12
    F.Font.Bold = True
    Set B = F.Controls.Add("Forms.CommandButton.1", "B")
    Set Fr = F.Controls.Add("Forms.Frame.1", "Fr")
    Set C = Fr.Controls.Add("Forms.Label.1", "Deep")
    Steps = Steps & B.Font.Name & B.Font.Size & B.Font.Bold & " " & C.Font.Name & C.Font.Size & " | "
    B.Move 0, 0, 84, 36
    B.Caption = "This is a long caption for a button"
    B.WordWrap = True
    B.AutoSize = True
    F.Render 96, 96
    Steps = Steps & (B.Width <= 88) & " " & (B.Height - 12) / 12 & " "
    B.WordWrap = False
    B.Caption = "a" & vbCrLf & "b"
    F.Render 96, 96
    Steps = Steps & B.Height & " | "
    ' A text box that never had the focus shows no bar.
    Set T = F.Controls.Add("Forms.TextBox.1", "T")
    T.MultiLine = True
    T.Move 0, 0, 100, 40
    T.ScrollBars = 2
    T.Text = Replace(String$(20, "x"), "x", "x" & vbLf)
    F.Render 96, 96
    Mouse "mousemove", 90, 20
    Steps = Steps & R.ShownPointer
    T.SetFocus
    F.Render 96, 96
    Mouse "mousemove", 90, 20
    Steps = Steps & R.ShownPointer
End Function

' A press on the bar moves the rows and is no event of the list; quick ones all count.
Public Function ListBar() As String
    Dim Box As ListBox, I As Long
    F.Height = 200
    Set Box = F.Controls.Add("Forms.ListBox.1", "Box")
    Box.Move 0, 0, 100, 72
    For I = 0 To 29
        Box.AddItem "row " & I
    Next I
    F.Render 96, 96
    ClickAt 92, 66
    ListBar = Box.TopIndex
    Mouse "dblclick", 92, 66
    Mouse "mouseup", 92, 66
    ListBar = ListBar & " " & Box.TopIndex
    Mouse "mousedown", 92, 20
    Mouse "mousemove", 92, 500
    Mouse "mouseup", 92, 500
    ListBar = ListBar & " " & Box.TopIndex & " " & Box.ListIndex
    ClickAt 20, 5
    ListBar = ListBar & " " & Box.ListIndex & " "
    Box.TopIndex = 0
    Box.ListStyle = 1
    Box.MultiSelect = 1
    F.Render 96, 96
    ClickAt 6, 5
    ClickAt 30, 15
    ListBar = ListBar & Box.Selected(0) & Box.Selected(1) & Box.Selected(2)
End Function

Private Sub NewRows(ByVal Count As Long)
    Dim I As Long
    If Not Rows Is Nothing Then F.Controls.Remove "Rows"
    Set Rows = F.Controls.Add("Forms.ListBox.1", "Rows")
    Rows.Move 0, 0, 100, 72
    Rows.Core.FontSize = 8.25
    For I = 1 To Count
        Rows.AddItem "Row " & I
    Next I
End Sub

' Excel 16.0.20625's heights and rows; the head and the marks' column are no rows of the list.
Public Function ListHeads() As String
    F.Height = 200
    NewRows 30
    F.Render 96, 96
    Rows.ListStyle = 1
    ListHeads = Rows.Height & " "
    Rows.TopIndex = 99
    ListHeads = ListHeads & Rows.TopIndex & " "
    NewRows 0
    Rows.ColumnCount = 2
    Rows.ColumnWidths = "40;40"
    Rows.RowSource = "Sheet1!A2:B6"
    F.Render 96, 96
    Rows.ColumnHeads = True
    F.Render 96, 96
    ListHeads = ListHeads & Rows.Height & " " & Rows.ListCount & Rows.TopIndex & Rows.Core.MeasureText(10) & " "
    Log = ""
    ClickAt 20, 5
    ClickAt 20, 15
    ListHeads = ListHeads & Rows.ListIndex & " "
    Rows.ListStyle = 1
    F.Render 96, 96
    ClickAt 5, 30
    ListHeads = ListHeads & Rows.Height & " " & Rows.ListIndex & " " & Log & "| "
    NewRows 30
    Rows.ColumnCount = 3
    F.Render 96, 96
    Rows.ColumnWidths = "80;80;80"
    F.Render 96, 96
    ListHeads = ListHeads & Rows.Height & " "
    Log = ""
    ClickAt 80, 68
    ListHeads = ListHeads & "[" & Log & "]" & Rows.TopIndex & " "
    Rows.TopIndex = 99
    ListHeads = ListHeads & Rows.TopIndex
End Function

' The flat look takes the host's colors, for a form on the screen at its Repaint, and gives the classic one back.
Public Function Flat() As String
    Dim Kind As Variant
    For Each Kind In Array("CheckBox", "OptionButton", "TextBox", "ScrollBar", "SpinButton", "TabStrip", "MultiPage", "Frame", "ToggleButton")
        F.Controls.Add "Forms." & Kind & ".1", CStr(Kind)
    Next Kind
    NewRows 30
    F.Render 96, 96
    Flat = Hex$(OxThemeFaceColor(oxControlTextBox, False, True)) & " "
    OxUseLook "1,2,3,4,5,6,7,8,30,9"
    F.Repaint
    F.Render 96, 96
    Flat = Flat & Hex$(OxThemeFaceColor(oxControlTextBox, False, True)) & Hex$(OxThemeSceneColor(&H8000000F)) & Hex$(OxThemeSceneColor(255)) & " "
    OxUseLook ""
    Flat = Flat & Hex$(OxThemeFaceColor(oxControlTextBox, False, True))
End Function

' A list on a sheet over the cells 1, b, 1 January 2000, 2.5 and an empty one.
Public Function SheetLists() As String
    Dim I As Long, Each_ As Variant, Own As Object
    NewRows 0
    Set Pick = F.Controls.Add("Forms.ComboBox.1", "Pick")
    For Each Each_ In Array(Rows, Pick)
        Set Own = Each_
        Own.Core.CellAtOnce = True
        Own.RowSource = "Mixed"
        For I = 0 To 4
            Own.ListIndex = I
            SheetLists = SheetLists & TypeName(Own.List(I)) & Own.List(I) & "/" & TypeName(Own.Value) & Own.Value & " "
        Next I
        Own.Value = 2.5
        SheetLists = SheetLists & Own.ListIndex & TypeName(Own.List()(2, 0)) & " | "
    Next Each_
    Rows.RowSource = ""
    Rows.AddItem 7
    SheetLists = SheetLists & TypeName(Rows.List(0))
End Function

' The opened list of a ComboBox with heads, marks and a bar along its bottom.
Public Function PickHeads() As String
    F.Height = 200
    Set Pick = F.Controls.Add("Forms.ComboBox.1", "Pick")
    Pick.Move 0, 0, 100, 18
    Pick.Core.FontSize = 8.25
    Pick.ColumnCount = 2
    Pick.RowSource = "Sheet1!A2:B6"
    Pick.ColumnHeads = True
    F.Render 96, 96
    ClickAt 95, 9
    ' Head 18.75 to 28.5, rows of 9.75, the bar from 77.25 to 90.
    ClickAt 20, 23
    ClickAt 80, 85
    PickHeads = Log & Pick.DropDownOpen & " "
    ClickAt 20, 45
    PickHeads = PickHeads & Log & Pick.DropDownOpen & " "
    Pick.ListStyle = 1
    F.Render 96, 96
    ClickAt 95, 9
    ClickAt 6, 35
    PickHeads = PickHeads & Pick.ListStyle & Log
End Function

' A click at the start of the box's first line in view tells which line that is.
Public Function TextBars() As String
    Dim Box As TextBox, I As Long, Lines As String
    F.Height = 200
    Set Box = F.Controls.Add("Forms.TextBox.1", "Box")
    Box.Move 0, 0, 100, 60
    Box.MultiLine = True
    For I = 0 To 19
        Lines = Lines & "line" & Chr$(65 + I) & IIf(I < 19, vbLf, "")
    Next I
    Box.Text = Lines
    Box.ScrollBars = fmScrollBarsBoth
    F.Render 96, 96
    ClickAt 10, 5
    TextBars = Box.SelStart & " "
    ClickAt 92, 53
    ClickAt 92, 53
    TextBars = TextBars & Box.SelStart & " "
    ClickAt 10, 5
    TextBars = TextBars & Box.SelStart & " "
    Mouse "mousedown", 92, 20
    Mouse "mousemove", 92, 500
    Mouse "mouseup", 92, 500
    ClickAt 10, 5
    TextBars = TextBars & Box.SelStart & " "
    ' Typing brings the caret back into view.
    ClickAt 92, 5
    ClickAt 92, 30
    Box.SelStart = 0
    F.Render 96, 96
    ClickAt 10, 5
    TextBars = TextBars & Box.SelStart & " "
    Mouse "mousemove", 92, 30
    TextBars = TextBars & R.ShownPointer
    Mouse "mousemove", 50, 30
    TextBars = TextBars & R.ShownPointer & " | "
    Box.WordWrap = False
    Box.Text = String$(60, "W") & vbLf & "end"
    Box.SelStart = 0
    F.Render 96, 96
    ClickAt 90, 53
    ClickAt 9, 5
    TextBars = TextBars & (Box.SelStart > 0) & " "
    Box.MultiLine = False
    Box.Height = 18
    Box.SelStart = 0
    F.Render 96, 96
    ClickAt 90, 15
    TextBars = TextBars & (Box.SelStart > 5)
End Function

Public Function Disabled() As String
    F.Enabled = False
    Low.Top = 10
    F.Render 96, 96
    ClickAt 20, 15
    F.Enabled = True
    ClickAt 20, 15
    Disabled = Log
End Function
"#;

#[test]
fn a_form_scrolls_by_its_bars_its_code_and_the_event() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "Whole"),
        "200x100 187.25x100 | scroll0,2:0,6 scroll0,4:0,75 scroll0,6:0,119 low 200 | [] scroll0,8:0,-200 100"
    );
}

#[test]
fn a_held_arrow_or_track_repeats_its_step() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "Held"),
        "50 0 18 150 0 | 20 5 6 | 50 3 True | 50 5 -1"
    );
}

#[test]
fn a_thumb_follows_the_mouse_until_the_release() {
    let answer = run_class(FORM.into(), "ScrollForm", "Dragged");
    let (left, top) = answer.split_once(' ').unwrap();
    assert_eq!(left, "0");
    assert_eq!(top, "212.75");
}

#[test]
fn the_focus_brings_a_control_into_view_and_a_press_does_not() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "Focused"),
        "First0 Low170"
    );
}

#[test]
fn a_frame_and_a_page_scroll_their_own_controls() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "Inner"),
        "97 84.25 6 107 True | True True Paged"
    );
}

#[test]
fn a_disabled_form_takes_no_input() {
    assert_eq!(run_class(FORM.into(), "ScrollForm", "Disabled"), "low ");
}

const PAGES: &str = r#"Option Explicit
Private F As UserForm
Private R As OxReducer
Private WithEvents Book As MultiPage
Private Strip As TabStrip
Private Log As String

Private Sub Book_Change()
    Log = Log & "change" & Book.Value & " "
End Sub
Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 300
    F.Height = 200
    Set Book = F.Controls.Add("Forms.MultiPage.1", "Book")
    Book.Pages.Clear
    Book.Move 0, 0, 140, 100
    Set Strip = F.Controls.Add("Forms.TabStrip.1", "Strip")
    Strip.Tabs.Clear
    Strip.Move 150, 0, 140, 100
    Set R = New OxReducer
    R.Init F
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Private Function Names(ByVal Items As Object) As String
    Dim I As Long
    For I = 0 To Items.Count - 1
        Names = Names & Items(I).Name & "=" & Items(I).Caption & I & Items(I).Index & " "
    Next I
End Function

Public Function Added() As String
    Dim Ignored As Object, Items As Variant, I As Long
    For Each Items In Array(Book, Strip)
        If Items.Core.Name = "Book" Then Set Items = Book.Pages Else Set Items = Strip.Tabs
        Set Ignored = Items.Add
        Set Ignored = Items.Add("Last", "The end")
        Set Ignored = Items.Add("First", "The start", 0)
        Added = Added & Names(Items)
        Items.Remove "Last"
        Items.Remove 0
        Added = Added & "- " & Names(Items)
        On Error Resume Next
        Items.Remove 5
        Added = Added & Err.Number & " | "
        On Error GoTo 0
    Next Items
    Added = Added & Book.Value & Strip.Value
End Function

Private Function Drawn() As Boolean
    F.Render 96, 96
    Drawn = Book.Pages(1).Core.Visible
End Function

Public Function Wizard() As String
    Dim I As Long, Box As Object, Ignored As String
    For I = 1 To 3
        Book.Pages.Add
    Next I
    Set Box = Book.Pages(1).Controls.Add("Forms.CheckBox.1", "Box")
    Box.Move 0, 0, 60, 18
    Wizard = Book.Pages(1).Core.Top & " " & Drawn() & " "
    Book.Pages(0).Visible = False
    Wizard = Wizard & Book.Value & Book.Pages(0).Visible & " " & Drawn() & " "
    Book.Pages(2).Enabled = False
    F.Render 96, 96
    Ignored = R.Dispatch("mousedown", 50, 6, 1, 0)
    Ignored = R.Dispatch("mouseup", 50, 6, 1, 0)
    Wizard = Wizard & Book.Value & " "
    Book.Style = fmTabStyleNone
    Wizard = Wizard & Drawn() & " " & Book.Pages(1).Core.Top & " "
    Ignored = R.Dispatch("mousedown", 10, 10, 1, 0)
    Ignored = R.Dispatch("mouseup", 10, 10, 1, 0)
    Wizard = Wizard & Box.Value & " " & Log
End Function
"#;

#[test]
fn pages_and_tabs_come_with_a_name_and_go() {
    assert_eq!(
        run_class(PAGES.into(), "PagesForm", "Added"),
        "First=The start00 Page1=Page111 Last=The end22 - Page1=Page100 5 | \
         First=The start00 Tab1=Tab111 Last=The end22 - Tab1=Tab100 5 | 00"
    );
}

#[test]
fn a_wizard_hides_pages_and_all_tabs() {
    assert_eq!(
        run_class(PAGES.into(), "PagesForm", "Wizard"),
        "15.75 False 1False True 1 True 1.5 True change1 "
    );
}

#[test]
fn a_text_box_scrolls_by_its_bars_and_keeps_its_caret() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "TextBars"),
        "0 0 12 84 0 03 | True True"
    );
}

#[test]
fn containers_follow_excels_answers_of_23_december() {
    assert_eq!(run_class(FORM.into(), "ScrollForm", "Steps"), "scroll0,2:0,6 100 scroll0,2:0,6 100 scroll0,3:0,-75 25 | Page3Second 222-1 | Arial12True Arial12 | True 3 36 | 30");
}

#[test]
fn a_list_scrolls_by_its_bar() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "ListBar"),
        "1 2 23 -1 23 TrueTrueFalse"
    );
}

#[test]
fn lists_have_excels_heights_with_marks_heads_and_a_bottom_bar() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "ListHeads"),
        "66.75 25 71.25 50Head one 0 76.5 1 down down change click down change click | 74.25 []0 24"
    );
}

/// Excel 16.0.20729, `OLEObject.ListFillRange`: a list box gives the cells' numbers and Empty, a combo box's Value is
/// always a text.
#[test]
fn lists_on_a_sheet_give_the_values_of_their_cells() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "SheetLists"),
        "Double1/Double1 Stringb/Stringb Double36526/Double36526 Double2.5/Double2.5 Empty/Empty 3Double | \
         Double1/String1 Stringb/Stringb Double36526/String36526 Double2.5/String2.5 Empty/String 3Double | String"
    );
}

#[test]
fn an_opened_combo_box_has_heads_marks_and_a_bottom_bar() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "PickHeads"),
        "True picka3 False 1picka3 picka2 "
    );
}

#[test]
fn a_host_can_give_its_own_windows_a_flat_look() {
    assert_eq!(
        run_class(FORM.into(), "ScrollForm", "Flat"),
        "FFFFFF 21FF0000 FFFFFF"
    );
}
