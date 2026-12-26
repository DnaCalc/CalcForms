//! `CalcFormsExtra.Gallery`, pictures to choose from, and `CalcFormsExtra.TreeList`, rows that open and close.
mod common;
use calcforms_calcvba_adapter::extra;
use common::{call_text, runtime_with};
use std::sync::Arc;

/// Both tests stand on this form: the control is at the top left, a pixel is a point.
const FORM: &str = r#"Option Explicit
Private F As UserForm
Private R As OxReducer
Private WithEvents Styles As Gallery
Private WithEvents Tree As TreeList
Private Log As String

Private Sub Styles_Chosen(ByVal Key As String)
    Log = Log & "chosen " & Key & " "
End Sub
Private Sub Styles_Change()
    Log = Log & "change "
End Sub
Private Sub Styles_Leave(ByVal Way As exMenuWay)
    Log = Log & "leave" & Way & " "
End Sub
Private Sub Tree_Click(ByVal Index As Long)
    Log = Log & "click" & Index & " "
End Sub
Private Sub Tree_DblClick(ByVal Index As Long)
    Log = Log & "double" & Index & " "
End Sub
Private Sub Tree_Expand(ByVal Index As Long, ByVal Opened As Boolean)
    Log = Log & IIf(Opened, "open", "close") & Index & " "
End Sub
Private Sub Tree_Check(ByVal Index As Long, ByVal Value As Boolean)
    Log = Log & "check" & Index & Value & " "
End Sub

Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 320
    F.Height = 300
    Set R = New OxReducer
    R.Init F
End Sub
Private Sub Show(ByVal Control As IOxControl)
    Dim Ignored As String
    F.Controls.AddControl Control, "It"
    Ignored = R.Dispatch("show", 0, 0, 0, 0)
    F.Render 96, 96
End Sub
Private Sub MakeStyles()
    Dim I As Long
    Set Styles = New Gallery
    Styles.Columns = 3
    Styles.ItemWidth = 40
    Styles.ItemHeight = 20
    Styles.AddHeading "Light"
    For I = 1 To 5
        Styles.AddItem "light" & I, "Light " & I
    Next I
    Styles.AddHeading "Dark"
    For I = 1 To 4
        Styles.AddItem "dark" & I, "Dark " & I, , "Tip " & I
    Next I
    Styles.AddLine
    Styles.AddRow "new", "New Style..."
    Show Styles
    Styles.Width = Styles.BestWidth
    Styles.Height = Styles.BestHeight
    F.Render 96, 96
End Sub
Private Sub MakeTree()
    Set Tree = New TreeList
    Tree.AddItem "Sheets", 0, "3"
    Tree.AddItem "Budget", 1, "A1:F40"
    Tree.AddItem "Prices", 1, "A1:B9"
    Tree.AddItem "Names", 0
    Tree.AddItem "Local", 1
    Tree.AddItem "Rate", 2, "0.15"
    Tree.AddItem "Tables", 0
    Tree.ItemEnabled(6) = False
    Show Tree
    Tree.Width = 120
    Tree.Height = Tree.BestHeight
    F.Render 96, 96
End Sub

Private Function Took(ByVal What As String) As String
    If Styles Is Nothing Then Took = Tree.ListIndex Else Took = Styles.ListIndex
    Took = What & "=" & Took & " " & Log & "| "
    Log = ""
End Function
Private Function Key(ByVal Code As Integer) As String
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Code, 0)
    Ignored = R.DispatchKey("keyup", Code, 0)
    F.Render 96, 96
    Key = Took("key" & Code)
End Function
Private Function Letter(ByVal Text As String) As String
    Dim Ignored As String
    Ignored = R.DispatchChar(Text)
    Letter = Took(Text)
End Function
Private Function Mouse(ByVal Kind As String, ByVal X As Long, ByVal Y As Long) As String
    Dim Ignored As String
    Ignored = R.Dispatch(Kind, X, Y, IIf(Kind = "mousemove", 0, 1), 0)
    F.Render 96, 96
    Mouse = Took(Kind)
End Function
Private Function Press(ByVal X As Long, ByVal Y As Long) As String
    Press = Mouse("mousedown", X, Y) & Mouse("mouseup", X, Y)
End Function

Public Function Places() As String
    Dim I As Long
    MakeStyles
    For I = 0 To Styles.ItemCount - 1
        Places = Places & Styles.ItemLeft(I) & "," & Styles.ItemTop(I) & " "
    Next I
    Places = Places & Styles.BestWidth & "x" & Styles.BestHeight
End Function
Public Function GalleryKeys() As String
    MakeStyles
    ' Along the first line, down over the heading and the short lines to the row, and back up.
    GalleryKeys = Key(40) & Key(39) & Key(39) & Key(40) & Key(40) & Key(40) & Key(40) & Key(40) & Key(13)
    GalleryKeys = GalleryKeys & Key(38) & Key(38) & Key(35) & Key(36) & Key(37) & Key(27)
End Function
Public Function GalleryPointer() As String
    MakeStyles
    GalleryPointer = Mouse("mousemove", 50, 30) & Mouse("mousemove", 50, 10) & Mouse("mousemove", 90, 80)
    GalleryPointer = GalleryPointer & Styles.ControlTipText & " " & Press(90, 80) & Press(20, 10) & Press(100, 129)
End Function
Public Function GalleryScrolls() As String
    MakeStyles
    Styles.Width = Styles.BestWidth + Styles.BarWidth
    Styles.Height = 60
    F.Render 96, 96
    GalleryScrolls = Key(35) & Styles.ScrollTop & " " & Key(38) & Styles.ScrollTop & " " & Key(36) & Styles.ScrollTop & " "
    ' The arrow at the bottom of the bar goes on while it is held.
    GalleryScrolls = GalleryScrolls & Mouse("mousedown", 132, 55) & Styles.ScrollTop & " " & R.RepeatDelay & " "
    GalleryScrolls = GalleryScrolls & Mouse("repeat", 132, 55) & Styles.ScrollTop & " " & Mouse("mouseup", 132, 55) & R.RepeatDelay
End Function
Public Function Wrong() As String
    MakeStyles
    On Error Resume Next
    Styles.ListIndex = 0
    Wrong = Err.Number & " "
    Err.Clear
    Styles.Columns = 0
    Wrong = Wrong & Err.Number & " "
    Err.Clear
    MakeTree
    Tree.AddItem "Too deep", 2
    Wrong = Wrong & Err.Number & " "
    Err.Clear
    Tree.ListIndex = 7
    Wrong = Wrong & Err.Number
End Function

Public Function TreeKeys() As String
    MakeTree
    TreeKeys = Key(40) & Key(40) & Key(37) & Key(37) & Key(40) & Key(39) & Key(37) & Key(39) & Key(35) & Key(13) & Key(38) & Key(13)
End Function
Public Function TreeMouse() As String
    MakeTree
    ' The arrow of Names is at 0 to 11 on the fourth row of 15 points, that of Local 10.5 further in.
    TreeMouse = Press(60, 20) & Press(5, 50) & Tree.BestHeight & " " & Press(5, 50) & Press(17, 65) & Press(60, 80)
    TreeMouse = TreeMouse & Mouse("mousedown", 60, 20) & Mouse("mouseup", 60, 50) & Mouse("dblclick", 60, 20)
End Function
Public Function TreeHides() As String
    MakeTree
    ' The mark leaves a row that is hidden, and ListIndex opens what is above it.
    Tree.ListIndex = 5
    Tree.Expanded(3) = False
    TreeHides = Took("closed") & Tree.BestHeight & " "
    Tree.Expanded(4) = False
    Tree.ListIndex = 5
    TreeHides = TreeHides & Took("set") & Tree.Expanded(3) & Tree.Expanded(4) & " " & Letter("p") & Letter("n") & Letter("x")
End Function
Public Function TreeChecks() As String
    MakeTree
    Tree.CheckBoxes = True
    Tree.Checked(0) = Null
    Tree.Checked(1) = True
    TreeChecks = IsNull(Tree.Checked(0)) & Tree.Checked(1) & Tree.Checked(2) & " "
    TreeChecks = TreeChecks & Mouse("mousedown", 18, 7) & Mouse("mouseup", 18, 7) & Key(32) & Press(18, 97) & Tree.Checked(6)
End Function
Public Function LongTree() As String
    Dim I As Long
    Set Tree = New TreeList
    For I = 0 To 4999
        Tree.AddItem "Value " & I
    Next I
    Show Tree
    Tree.Width = 120
    Tree.Height = 93
    F.Render 96, 96
    LongTree = Key(34) & Key(34) & Key(35) & Tree.ScrollTop & " " & Key(33) & Key(36) & Tree.ScrollTop
End Function
' Rows added at once behave as rows added one by one: Several says which way.
Public Function ManyRows(ByVal Several As Boolean) As String
    Dim I As Long, Lines As String
    Set Tree = New TreeList
    Tree.CheckBoxes = True
    Tree.AddItem "2026"
    Tree.AddItem "May", 1
    If Several Then
        Lines = "Apple"
        For I = 1 To 99
            Lines = Lines & vbLf & Mid$("BCD", I Mod 3 + 1, 1) & I & vbTab & "n" & I & vbTab & Mid$("dcp ", I Mod 4 + 1, 1)
        Next I
        Tree.AddList Lines
    Else
        Tree.AddItem "Apple"
        For I = 1 To 99
            Tree.AddItem Mid$("BCD", I Mod 3 + 1, 1) & I, 0, "n" & I
            If I Mod 4 = 0 Then Tree.ItemEnabled(I + 2) = False
            If I Mod 4 = 1 Then Tree.Checked(I + 2) = True
            If I Mod 4 = 2 Then Tree.Checked(I + 2) = Null
        Next I
    End If
    Show Tree
    Tree.Width = 120
    Tree.Height = 93
    F.Render 96, 96
    ManyRows = Tree.ItemCount & " " & Tree.BestHeight & " " & Letter("c") & Letter("d") & Press(30, 20) & Press(18, 20)
    Tree.Expanded(0) = False
    ManyRows = ManyRows & Tree.BestHeight & " " & Key(35) & Tree.ScrollTop & " " & Key(38) & Key(32) & Key(13) & Press(30, 20)
    Tree.ListIndex = 50
    ManyRows = ManyRows & Tree.ItemText(50) & Tree.ItemDetail(50) & Tree.ItemEnabled(50) & IsNull(Tree.Checked(48)) & Tree.Checked(51) & " "
    Tree.AddItem "Under", 1
    Tree.AddList "Next" & vbLf & "Last"
    Tree.Expanded(101) = False
    ManyRows = ManyRows & Tree.BestHeight & Tree.ItemText(100) & Tree.ItemText(104) & " " & Key(35) & Letter("a")
End Function
' Three years of three months of nine days, all open, then closed and opened by code, the keys and the mouse.
Public Function ManyLevels(ByVal Several As Boolean) As String
    Dim Y As Long, M As Long, D As Long, Lines As String
    Set Tree = New TreeList
    Tree.CheckBoxes = True
    Tree.AddItem "Years"
    For Y = 1 To 3
        Lines = Lines & vbLf & "Year " & Y & vbTab & vbTab & "p" & vbTab & 1
        If Not Several Then Tree.Checked(Tree.AddItem("Year " & Y, 1)) = Null
        For M = 1 To 3
            Lines = Lines & vbLf & "Month " & M & vbTab & "m" & Y & vbTab & vbTab & 2
            If Not Several Then Tree.AddItem "Month " & M, 2, "m" & Y
            For D = 1 To 9
                Lines = Lines & vbLf & D & vbTab & vbTab & "c" & vbTab & 3
                If Not Several Then Tree.Checked(Tree.AddItem(CStr(D), 3)) = True
            Next D
        Next M
    Next Y
    If Several Then Tree.AddList Mid$(Lines, 2)
    Show Tree
    Tree.Width = 120
    Tree.Height = 93
    F.Render 96, 96
    ManyLevels = Tree.BestHeight & " " & Key(35) & Key(37) & Tree.ItemText(Tree.ListIndex) & Tree.BestHeight & Key(37) & Key(37) & Tree.BestHeight
    ManyLevels = ManyLevels & Key(39) & Key(39) & Key(39) & Tree.BestHeight & " " & Letter("y") & Key(37) & Key(40) & Tree.BestHeight
    Tree.Expanded(33) = False
    Tree.ListIndex = 36
    ManyLevels = ManyLevels & " " & Tree.Expanded(33) & Tree.BestHeight & Tree.ItemLevel(36) & Tree.ItemDetail(43) & IsNull(Tree.Checked(32)) & Tree.Checked(36)
    Tree.AddItem "Under", 4
    Tree.AddList "Month" & vbTab & vbTab & vbTab & 2 & vbLf & "Last"
    Tree.Expanded(63) = False
    Tree.AddList "Hidden" & vbTab & vbTab & vbTab & 1 & vbLf & "Shown"
    Tree.Expanded(Tree.ItemCount - 3) = False
    ManyLevels = ManyLevels & " " & Tree.BestHeight & Key(35) & Key(38) & Key(39) & Tree.BestHeight & Key(36) & Key(37) & Tree.BestHeight
End Function

' A closed row whose rows come when it is opened.
Public Function RowsLater() As String
    Set Tree = New TreeList
    Tree.AddList "2025" & vbTab & vbTab & "m" & vbLf & "2026" & vbTab & vbTab & "mc"
    Show Tree
    Tree.Width = 120
    Tree.Height = 93
    F.Render 96, 96
    RowsLater = Tree.Expanded(0) & Tree.BestHeight & " " & Key(36) & Key(39) & Tree.Expanded(0) & Key(39) & Key(37) & Press(5, 20) & Tree.Expanded(1) & Tree.Checked(1)
End Function

Public Function HundredThousandRows() As String
    Dim Lines() As String, I As Long
    ReDim Lines(0 To 99999)
    For I = 0 To UBound(Lines)
        Lines(I) = "Value " & I
    Next I
    Set Tree = New TreeList
    Tree.AddList Join(Lines, vbLf)
    Show Tree
    Tree.Width = 120
    Tree.Height = 93
    F.Render 96, 96
    HundredThousandRows = Key(35) & Tree.ItemText(99999)
End Function

Public Function Look(ByVal Flat As Boolean) As String
    Dim Second As New TreeList, I As Long
    If Flat Then OxUseLook "15921906,16777215,2105376,6316128,12829635,1987894,16777215,16777215,14742015,30"
    MakeStyles
    Styles.Captions = exCaptionOver
    Styles.Current = 3
    Styles.ListIndex = 7
    F.Controls.AddControl Second, "Second"
    Second.CheckBoxes = True
    For I = 1 To 5
        Second.AddItem "Region " & I, 0, CStr(I * 3)
        Second.AddItem "Town in " & I, 1, "1"
        Second.Checked(I * 2 - 1) = I Mod 2 = 0
    Next I
    Second.Checked(0) = Null
    Second.Expanded(2) = False
    Second.ListIndex = 4
    Second.Left = 150
    Second.Width = 130
    Second.Height = 100
    F.Render 96, 96
    F.Repaint
    F.Render 96, 96
    Look = "ok"
End Function
"#;

fn form(
    shaper: calcforms_calcvba_adapter::surface::SharedShaper,
) -> (
    calcforms_calcvba_adapter::runtime::OxRuntime,
    Arc<calcforms_calcvba_adapter::surface::SurfaceFactory>,
) {
    let mut modules = extra::project().modules;
    for module in &mut modules {
        module.attributes.vb_exposed = false;
        module.attributes.vb_creatable = false;
    }
    runtime_with(modules, FORM.into(), "Lists", shaper)
}

fn answer(member: &str) -> String {
    let (mut form, _) = form(Arc::new(calcforms_pal::scene::StubShaper));
    call_text(&mut form, member, vec![])
}

#[test]
fn items_stand_in_lines_between_headings_and_rows() {
    assert_eq!(answer("Places"), "3,3 3,19.5 43,19.5 83,19.5 3,39.5 43,39.5 3,59.5 3,76 43,76 83,76 3,96 3,116 3,121.25 126x140.75");
}

#[test]
fn the_keys_go_through_the_gallery_in_two_directions() {
    assert_eq!(answer("GalleryKeys"), "key40=1 change | key39=2 change | key39=3 change | key40=5 change | key40=9 change | key40=10 change | key40=12 change | key40=12 | key13=12 chosen new | key38=10 change | key38=9 change | key35=12 change | key36=1 change | key37=1 leave0 | key27=1 leave1 | ");
}

#[test]
fn the_pointer_marks_an_item_and_the_release_chooses_it() {
    assert_eq!(answer("GalleryPointer"), "mousemove=2 change | mousemove=2 | mousemove=9 change | Tip 3 mousedown=9 | mouseup=9 chosen dark3 | mousedown=9 | mouseup=9 | mousedown=12 change | mouseup=12 chosen new | ");
}

#[test]
fn a_low_gallery_scrolls() {
    assert_eq!(answer("GalleryScrolls"), "key35=12 change | 80.75 key38=10 change | 80.75 key36=1 change | 0 mousedown=1 | 16.5 50 repeat=1 | 33 mouseup=1 | 0");
}

#[test]
fn values_out_of_range_are_errors() {
    assert_eq!(answer("Wrong"), "380 380 5 380");
}

#[test]
fn the_keys_open_and_close_rows() {
    assert_eq!(answer("TreeKeys"), "key40=0 | key40=1 | key37=0 | key37=0 close0 | key40=3 | key39=4 | key37=4 close4 | key39=4 open4 | key35=6 | key13=6 | key38=5 | key13=5 click5 | ");
}

#[test]
fn a_click_on_the_arrow_opens_and_one_on_the_text_chooses() {
    assert_eq!(answer("TreeMouse"), "mousedown=1 | mouseup=1 click1 | mousedown=1 close3 | mouseup=1 | 78 mousedown=1 open3 | mouseup=1 | mousedown=1 close4 | mouseup=1 | mousedown=6 | mouseup=6 | mousedown=1 | mouseup=1 | dblclick=1 double1 | ");
}

#[test]
fn the_mark_never_stays_on_a_hidden_row() {
    assert_eq!(
        answer("TreeHides"),
        "closed=3 | 78 set=5 | TrueTrue p=2 | n=3 | x=3 | "
    );
}

#[test]
fn rows_can_have_check_boxes() {
    assert_eq!(answer("TreeChecks"), "TrueTrueFalse mousedown=0 check0True | mouseup=0 | key32=0 check0False | mousedown=6 | mouseup=6 | False");
}

#[test]
fn a_long_tree_goes_by_pages() {
    assert_eq!(
        answer("LongTree"),
        "key34=4 | key34=9 | key35=4999 | 74910 key33=4994 | key36=0 | 0"
    );
}

#[test]
fn rows_added_at_once_are_as_rows_added_one_by_one() {
    let many = |several: bool| {
        let (mut form, _) = form(Arc::new(calcforms_pal::scene::StubShaper));
        call_text(
            &mut form,
            "ManyRows",
            vec![calcvba_runtime::variant::Variant::from_bool(several)],
        )
    };
    let one_by_one = many(false);
    assert!(one_by_one.contains("check") && one_by_one.contains("click"));
    assert_eq!(many(true), one_by_one);
    assert_eq!(answer("HundredThousandRows"), "key35=99999 | Value 99999");
    let levels = |several| {
        let (mut form, _) = form(Arc::new(calcforms_pal::scene::StubShaper));
        call_text(
            &mut form,
            "ManyLevels",
            vec![calcvba_runtime::variant::Variant::from_bool(several)],
        )
    };
    let one_by_one = levels(false);
    assert!(
        one_by_one.starts_with("1413 ") && one_by_one.contains("Month 3"),
        "{one_by_one}"
    );
    assert_eq!(levels(true), one_by_one);
    assert_eq!(
        answer("RowsLater"),
        "False33 key36=0 | key39=0 open0 | Truekey39=0 | key37=0 close0 | mousedown=0 open1 | mouseup=0 | TrueTrue"
    );
}

/// Pictures to look at: `CALCFORMS_PICTURES=<folder> cargo test --test gallery_and_tree`.
#[test]
fn pictures_of_the_gallery_and_the_tree() {
    let Some(folder) = std::env::var_os("CALCFORMS_PICTURES") else {
        return;
    };
    let Ok(font) = calcforms_pal_win::load_ui_font() else {
        return;
    };
    let id = calcforms_pal::scene::FontId(1);
    for (look, flat) in [("classic", false), ("flat", true)] {
        let shaper = calcforms_pal_win::AbGlyphShaper::new(id, font.clone());
        let (mut form, surface) = form(Arc::new(shaper));
        let mut fonts = calcforms_pal_win::FontTable::new();
        fonts.add(id, font.clone());
        let flat = calcvba_runtime::variant::Variant::from_bool(flat);
        assert_eq!(call_text(&mut form, "Look", vec![flat]), "ok");
        let scene = surface.snapshot().unwrap().scene.unwrap();
        let path = std::path::Path::new(&folder).join(format!("gallery-{look}.png"));
        calcforms_pal_win::render_scene_to_png(&scene, 960, 480, &fonts, &path).unwrap();
    }
}
