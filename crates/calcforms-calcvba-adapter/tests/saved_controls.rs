//! Forms that Excel 16.0 build 20625 saved, with every MSForms control type, Frames and a
//! MultiPage. The two workbooks and the expected answers are DNA Calc's (dc-3ir9d, lane frm1).
use calcforms_calcvba_adapter::office::{ControlKind, WorkbookForm};
use calcforms_calcvba_adapter::session::{FormInput, FormSession, Step};
use calcforms_pal::scene::{Prim, StubShaper};
use calcvba_symbol::manifest::{ModuleAttributes, ModuleKind, ModuleUnit};
use std::path::Path;
use std::sync::Arc;

fn form(file: &str, name: &str, code: &str) -> WorkbookForm {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../fixtures/workbooks/designer")
        .join(file);
    let mut form = WorkbookForm::read(&std::fs::read(path).unwrap(), name).unwrap();
    form.original_source = code.into();
    form.project_modules = vec![ModuleUnit {
        module_name: "Module1".into(),
        module_kind: ModuleKind::Procedural,
        attributes: ModuleAttributes::named("Module1"),
        source: format!(
            "Public Trail As String\nPublic Function Go() As String\n    {name}.Show\n    Go = Trail\nEnd Function\n"
        ),
    }];
    form
}

fn open(form: &WorkbookForm) -> FormSession {
    let session = FormSession::new(form, Arc::new(StubShaper)).unwrap();
    let step = session.start("Module1", "Go").unwrap();
    assert!(matches!(step, Step::Form(_)), "{step:?}");
    session
}

fn trail(session: &FormSession) -> String {
    match session.input(FormInput::Close).unwrap() {
        Step::Returned(value) => value.as_bstr().unwrap().to_string(),
        other => panic!("{other:?}"),
    }
}

#[test]
fn every_control_type_is_read_with_its_place_and_its_container() {
    let form = form("all-controls.xlsm", "Ev", "");
    use ControlKind::*;
    let read: Vec<_> = form
        .controls
        .iter()
        .map(|control| {
            let parent = control
                .parent
                .map(|parent| form.controls[parent].name.as_str());
            let place = [control.left, control.top, control.width, control.height]
                .map(|value| value.round() as i32);
            (
                control.name.as_str(),
                control.kind,
                parent,
                control.page,
                place,
            )
        })
        .collect();
    assert_eq!(
        read,
        [
            ("Label1", Label, None, None, [6, 6, 60, 14]),
            ("TextBox1", TextBox, None, None, [72, 6, 80, 18]),
            ("TextBox2", TextBox, None, None, [160, 6, 90, 40]),
            ("CheckBox1", CheckBox, None, None, [6, 30, 90, 16]),
            ("OptionButton1", OptionButton, None, None, [6, 48, 90, 16]),
            ("OptionButton2", OptionButton, None, None, [6, 66, 90, 16]),
            ("ToggleButton1", ToggleButton, None, None, [100, 34, 54, 20]),
            ("ComboBox1", ComboBox, None, None, [100, 60, 72, 18]),
            ("ListBox1", ListBox, None, None, [180, 52, 90, 60]),
            (
                "CommandButton1",
                CommandButton,
                None,
                None,
                [280, 6, 76, 24]
            ),
            (
                "CommandButton2",
                CommandButton,
                None,
                None,
                [280, 34, 76, 24]
            ),
            ("Frame1", Frame, None, None, [6, 90, 130, 60]),
            ("CheckBox2", CheckBox, Some("Frame1"), None, [6, 6, 90, 18]),
            ("TextBox3", TextBox, Some("Frame1"), None, [6, 26, 60, 18]),
            ("MultiPage1", MultiPage, None, None, [6, 156, 170, 90]),
            (
                "TextBox4",
                TextBox,
                Some("MultiPage1"),
                Some(0),
                [6, 6, 60, 18]
            ),
            (
                "CheckBox3",
                CheckBox,
                Some("MultiPage1"),
                Some(1),
                [6, 6, 90, 18]
            ),
            ("TabStrip1", TabStrip, None, None, [184, 156, 100, 60]),
            ("SpinButton1", SpinButton, None, None, [300, 70, 14, 40]),
            ("ScrollBar1", ScrollBar, None, None, [330, 70, 14, 80]),
            ("Image1", Image, None, None, [300, 160, 50, 40]),
        ]
    );
    let letters: Vec<_> = form
        .controls
        .iter()
        .filter_map(|control| control.accelerator)
        .collect();
    assert_eq!(letters, ['L', 'C', 'D']);
    assert!(form.controls[9].default_button && form.controls[10].cancel_button);
    assert_eq!(form.omitted(), Vec::<String>::new());
}

#[test]
fn pages_tabs_frames_and_spin_buttons_work_from_a_saved_form() {
    let form = form(
        "all-controls.xlsm",
        "Ev",
        r#"Private Sub UserForm_Initialize()
    Trail = MultiPage1.Pages.Count & ":" & MultiPage1.Pages(1).Caption & ":" & MultiPage1.Value _
        & ":" & TabStrip1.Tabs.Count & ":" & TabStrip1.Tabs(0).Caption & ":" & SpinButton1.Max _
        & ":" & ScrollBar1.Max & ":" & Frame1.Controls.Count & ":" & Page2.Caption
End Sub
Private Sub MultiPage1_Change()
    Trail = Trail & "|page " & MultiPage1.Value & " " & MultiPage1.SelectedItem.Name
End Sub
Private Sub TabStrip1_Change()
    Trail = Trail & "|tab " & TabStrip1.SelectedItem.Name
End Sub
Private Sub SpinButton1_SpinUp()
    Trail = Trail & "|up " & SpinButton1.Value
End Sub
Private Sub ScrollBar1_Change()
    Trail = Trail & "|bar " & ScrollBar1.Value
    SpinButton1.Orientation = fmOrientationHorizontal
End Sub
Private Sub CheckBox2_Click()
    Trail = Trail & "|frame " & CheckBox2.Value
    MultiPage1.Pages("Page2").Selected = True
    TabStrip1.Value = 1
End Sub
Private Sub CheckBox3_Click()
    Trail = Trail & "|on Page2 " & CheckBox3.Value
End Sub
"#,
    );
    let session = open(&form);
    let click = |x: f64, y: f64| {
        for kind in ["mousedown", "mouseup"] {
            session
                .input(FormInput::Mouse {
                    kind,
                    x: x as i32,
                    y: y as i32,
                    button: 1,
                    shift: 0,
                })
                .unwrap();
        }
    };
    click(306.0, 75.0); // the upper arrow of SpinButton1
    click(20.0, 112.0); // CheckBox2 in Frame1
    click(20.0, 188.0); // CheckBox3 on Page2
    click(340.0, 145.0); // the lower arrow of ScrollBar1, which is taller than wide
    click(310.0, 100.0); // the right arrow of SpinButton1, now horizontal
    assert_eq!(
        trail(&session),
        "2:Page2:0:2:Tab1:100:32767:2:Page2|up 1|frame True|page 1 Page2|tab Tab2|on Page2 True|bar 1|up 2"
    );
}

/// Excel 16.0.20729, 28 Dec 2026 (form-types Q09, Q11, Q12): a Frame takes controls by its own Add, and a new name is
/// for controls that code has added.
#[test]
fn a_frame_adds_controls_and_an_added_control_takes_a_name() {
    let form = form(
        "all-controls.xlsm",
        "Ev",
        r#"Private Sub UserForm_Initialize()
    Dim L As MSForms.Label, O As MSForms.Label
    Set L = Frame1.Add("Forms.Label.1", "Inside", True)
    Trail = L.Name & " " & Frame1.Controls.Count & " " & L.Parent.Name
    L.Name = "D1"
    Trail = Trail & "|" & Me.Controls("D1").Name & " " & L.Name
    Set O = Label1
    On Error Resume Next
    O.Name = "Other"
    Trail = Trail & "|" & Err.Number & " " & Err.Description & "|" & O.Name
End Sub
"#,
    );
    let session = open(&form);
    assert_eq!(
        trail(&session),
        "Inside 3 Frame1|D1 D1|382 Could not set the Name property. Can not set property at runtime. |Label1"
    );
}

/// Real forms have a page with the name of a text box on it, and pages of the same name in two
/// MultiPages: the name means the control, and each page stays in its own `Pages`.
#[test]
fn a_page_can_have_the_name_of_a_control() {
    let mut form = form(
        "all-controls.xlsm",
        "Ev",
        r#"Private Sub UserForm_Initialize()
    CheckBox3.Value = True
    Trail = TypeName(CheckBox3) & ":" & CheckBox3.Parent.Name & ":" & CheckBox3.Parent.Caption _
        & ":" & MultiPage1.Pages("CheckBox3").Index & ":" & MultiPage1.Pages.Count
End Sub
"#,
    );
    let book = form
        .controls
        .iter_mut()
        .find(|control| control.name == "MultiPage1")
        .unwrap();
    book.pages[1].name = "CheckBox3".into();
    let session = open(&form);
    assert_eq!(trail(&session), "CheckBox:CheckBox3:Page2:1:2");
}

#[test]
fn values_set_from_code_raise_the_events_that_excel_raises() {
    let form = form(
        "controls.xlsm",
        "UserForm1",
        r#"Private Sub Note(ByVal what As String)
    Trail = Trail & what & " "
End Sub
Private Sub Mark(ByVal what As String)
    Trail = Trail & "| " & what & ": "
End Sub
Private Sub UserForm_Initialize()
    Mark "a": CheckBox1.Value = True: CheckBox1.Value = True
    Mark "b": OptionButton2.Value = True
    Mark "b2": OptionButton1.Value = True
    Mark "c": TextBox1.Text = "x": TextBox1.Text = "x": TextBox1.Value = "y"
    Mark "d": ListBox1.AddItem "a": ListBox1.AddItem "b": ListBox1.ListIndex = 1
    Mark "e": ComboBox1.AddItem "p": ComboBox1.Value = "p"
    Mark "e2": ComboBox1.Value = "zz"
    Mark "e3": ComboBox1.Value = "P"
    Mark "f": ListBox1.Value = "a"
    Mark "f2": ListBox1.ListIndex = -1
    Mark "g": ListBox1.ListIndex = 0: ListBox1.Clear
    Mark "g2": ComboBox1.Clear
    Mark "h": CheckBox1.Value = Null
    Mark "h2": CheckBox1.Value = False
    Mark "i": OptionButton1.Value = False
    Trail = Trail & "[" & ComboBox1.Text & "] " & ComboBox1.ListIndex
End Sub
Private Sub CheckBox1_Change(): Note "CheckBox1_Change": End Sub
Private Sub CheckBox1_Click(): Note "CheckBox1_Click": End Sub
Private Sub OptionButton1_Change(): Note "OptionButton1_Change": End Sub
Private Sub OptionButton1_Click(): Note "OptionButton1_Click": End Sub
Private Sub OptionButton2_Change(): Note "OptionButton2_Change": End Sub
Private Sub OptionButton2_Click(): Note "OptionButton2_Click": End Sub
Private Sub TextBox1_Change(): Note "TextBox1_Change": End Sub
Private Sub ListBox1_Change(): Note "ListBox1_Change": End Sub
Private Sub ListBox1_Click(): Note "ListBox1_Click": End Sub
Private Sub ComboBox1_Change(): Note "ComboBox1_Change": End Sub
Private Sub ComboBox1_Click(): Note "ComboBox1_Click": End Sub
"#,
    );
    let session = open(&form);
    let expected = [
        "| a: CheckBox1_Change CheckBox1_Click",
        "| b: OptionButton2_Change OptionButton2_Click",
        "| b2: OptionButton2_Change OptionButton1_Change OptionButton1_Click",
        "| c: TextBox1_Change TextBox1_Change",
        "| d: ListBox1_Change ListBox1_Click",
        "| e: ComboBox1_Change ComboBox1_Click",
        "| e2: ComboBox1_Change",
        "| e3: ComboBox1_Change ComboBox1_Click",
        "| f: ListBox1_Change ListBox1_Click",
        "| f2: ListBox1_Change",
        "| g: ListBox1_Change ListBox1_Click ListBox1_Change",
        "| g2: ComboBox1_Change",
        "| h: CheckBox1_Change",
        "| h2: CheckBox1_Change CheckBox1_Click",
        "| i: OptionButton1_Change [] -1",
    ]
    .join(" ");
    let got = trail(&session);
    let steps = |text: &str| text.split("| ").map(String::from).collect::<Vec<_>>();
    assert_eq!(steps(&got), steps(&expected));
}

#[test]
fn saved_properties_reach_the_controls() {
    let mut form = form(
        "all-controls.xlsm",
        "Ev",
        r#"Private Sub UserForm_Initialize()
    ComboBox1.AddItem "one"
    Trail = TextBox1.PasswordChar & TextBox1.MaxLength & TextBox1.Locked & TextBox1.TextAlign _
        & "|" & TextBox2.WordWrap & TextBox2.EnterKeyBehavior & "|" & Label1.BackStyle & Label1.AutoSize _
        & "|" & ComboBox1.Style & ComboBox1.ColumnWidths & "|" & CommandButton1.Locked
End Sub
"#,
    );
    let control = |name: &str| {
        form.controls
            .iter()
            .position(|control| control.name == name)
            .unwrap()
    };
    let [label, password, lines, combo, button] = [
        "Label1",
        "TextBox1",
        "TextBox2",
        "ComboBox1",
        "CommandButton1",
    ]
    .map(control);
    let controls = &mut form.controls;
    controls[label].set_various(0x1080_0013);
    controls[password].set_letter("PasswordChar", '"');
    controls[password]
        .properties
        .push(("MaxLength", "8".into()));
    controls[password].set_various(0x2c80_081b | 1 << 2);
    controls[password].set_text_align(2);
    controls[lines].set_various(0x2c00_081b | 1 << 20);
    controls[combo].set_column_widths(&[Some(20.0), None, Some(0.0)]);
    controls[combo].properties.push(("Style", "2".into()));
    controls[button].set_various(1 << 2);
    let session = open(&form);
    assert_eq!(
        trail(&session),
        "\"8True2|FalseTrue|0True|220 pt;;0 pt|True"
    );
}

/// A picture file of `width` by `height` pixels, without any pixels.
fn gif(width: u16, height: u16) -> Vec<u8> {
    let mut file = b"GIF89a".to_vec();
    file.extend(width.to_le_bytes());
    file.extend(height.to_le_bytes());
    file
}

/// Every picture that the form draws: what part of it and where, in points.
fn pictures(session: &FormSession) -> Vec<[f32; 8]> {
    let scene = session.surface().snapshot().unwrap().scene.unwrap();
    let prims = scene.nodes.iter().flat_map(|node| &node.prims);
    prims
        .filter_map(|prim| match prim {
            Prim::DrawImage { src, dst, .. } => {
                Some([src.x, src.y, src.w, src.h, dst.x, dst.y, dst.w, dst.h])
            }
            _ => None,
        })
        .collect()
}

#[test]
fn pictures_stand_where_their_properties_put_them() {
    let file = std::env::temp_dir().join(format!("calcforms-{}.gif", std::process::id()));
    std::fs::write(&file, gif(40, 40)).unwrap();
    let code = r#"Private Sub UserForm_Initialize()
    Trail = Image1.Picture.Height & "|" & CommandButton1.Picture.Handle
    CommandButton1.Caption = ""
    CommandButton1.Picture = Image1.Picture
    CommandButton1.PicturePosition = fmPicturePositionCenter
    Set CommandButton2.Picture = LoadPicture("%FILE%")
    CommandButton2.Caption = ""
    CommandButton2.Picture = LoadPicture("")
    Trail = Trail & "|" & CommandButton2.Picture.Width
    Set Frame1.Picture = LoadPicture("%FILE%")
    On Error Resume Next
    Set Frame1.Picture = LoadPicture("%FILE%.none")
    Trail = Trail & "|" & Err.Number
End Sub
"#
    .replace("%FILE%", &file.display().to_string());
    let mut form = form("all-controls.xlsm", "Ev", &code);
    let image = form.controls.last_mut().unwrap();
    assert_eq!(image.name, "Image1");
    image.picture = Some(gif(16, 8));
    image.border_style = Some(0);
    image.properties = vec![
        ("PictureSizeMode", "3".into()),
        ("PictureAlignment", "0".into()),
    ];
    form.picture = Some(gif(2000, 1000));
    let session = open(&form);
    std::fs::remove_file(file).unwrap();
    let got = pictures(&session);
    // The form's picture is larger than the form: its middle shows.
    let whole = got.iter().find(|part| part[4..6] == [0.0, 0.0]).unwrap();
    assert_eq!(whole[0], (1500.0 - whole[6]) / 2.0);
    assert_eq!(whole[2..4], whole[6..8]);
    // Image1 is 50 by 40 at 300, 160, and its picture 12 by 6 grows to 50 by 25.
    let near = |want: [f32; 8]| {
        assert!(
            got.iter()
                .any(|part| part.iter().zip(want).all(|(a, b)| (a - b).abs() < 0.6)),
            "{want:?} is not in {got:?}"
        );
    };
    near([0.0, 0.0, 12.0, 6.0, 300.0, 160.0, 50.0, 25.0]);
    // CommandButton1 is 76 by 24 at 280, 6.
    near([0.0, 0.0, 12.0, 6.0, 312.0, 15.0, 12.0, 6.0]);
    // The Frame's, the form's, Image1's and CommandButton1's.
    assert_eq!(got.len(), 4, "{got:?}");
    assert_eq!(trail(&session), "212|0|0|53");
}

/// By the rules that DNA Calc's `focus.rs` took from Excel's recorded answers (lane frm1, "f5 code").
/// This exact sequence was not run in Excel.
#[test]
fn set_focus_moves_the_focus_with_the_events_of_each_frame_on_the_way() {
    let form = form(
        "all-controls.xlsm",
        "Ev",
        r#"Private Sub Note(ByVal what As String)
    Trail = Trail & what & " "
End Sub
Private Sub UserForm_Initialize()
    CheckBox1.SetFocus
    Note "|"
    CheckBox2.SetFocus
    Note "|"
    TextBox1.SetFocus
    Note "|"
    TextBox3.SetFocus
    Note "|"
    CheckBox1.SetFocus
    Frame1.SetFocus
    Note "|"
    On Error Resume Next
    Label1.SetFocus
    Note Err.Number
    CheckBox1.Enabled = False
    Err.Clear
    CheckBox1.SetFocus
    Note Err.Number
End Sub
Private Sub CheckBox1_Enter(): Note "+C1": End Sub
Private Sub CheckBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean): Note "-C1": End Sub
Private Sub CheckBox2_Enter(): Note "+C2": End Sub
Private Sub CheckBox2_Exit(ByVal Cancel As MSForms.ReturnBoolean): Note "-C2": End Sub
Private Sub TextBox1_Enter(): Note "+T1": End Sub
Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean): Note "-T1": End Sub
Private Sub TextBox3_Enter(): Note "+T3": End Sub
Private Sub TextBox3_Exit(ByVal Cancel As MSForms.ReturnBoolean): Note "-T3": End Sub
Private Sub Frame1_Enter(): Note "+F": End Sub
Private Sub Frame1_Exit(ByVal Cancel As MSForms.ReturnBoolean): Note "-F": End Sub
"#,
    );
    let session = open(&form);
    assert_eq!(session.focus().unwrap(), "TextBox3");
    assert_eq!(
        trail(&session),
        "+C1 | -C1 +F +C2 | -F +T1 | -T1 +F -C2 +T3 | -F +C1 -C1 +F +T3 | 2110 2110 -T3 "
    );
}

#[test]
fn macros_read_and_set_the_forms_own_properties_and_colors() {
    let form = form(
        "all-controls.xlsm",
        "Ev",
        r#"Private Sub UserForm_Initialize()
    Trail = Me.Caption & ":" & (Me.Width - Me.InsideWidth) & ":" & (Me.Height - Me.InsideHeight) & ":" & _
        Hex(TextBox1.BackColor) & ":" & Hex(Label1.BackColor) & ":" & Hex(CheckBox1.ForeColor) & ":" & Hex(Me.BackColor)
    Me.Caption = "Step 1"
End Sub
Private Sub CheckBox2_Click()
    Trail = Trail & ":" & Me.ActiveControl.Name
    Caption = "Step 2"
    Me.Width = 300
    Me.BackColor = vbRed
    Label1.BackColor = RGB(0, 0, 255)
    Trail = Trail & ":" & Label1.BackColor & ":" & InsideWidth
End Sub
"#,
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    let Step::Form(opened) = session.start("Module1", "Go").unwrap() else {
        panic!("the form is not open");
    };
    assert_eq!(opened.caption, "Step 1");
    let mouse = |kind| {
        session.input(FormInput::Mouse {
            kind,
            x: 20,
            y: 112,
            button: 1,
            shift: 0,
        })
    };
    mouse("mousedown").unwrap();
    let Step::Form(changed) = mouse("mouseup").unwrap() else {
        panic!("the form closed");
    };
    assert_eq!((changed.caption.as_str(), changed.width), ("Step 2", 288.0));
    assert_eq!(
        trail(&session),
        "UserForm1:12:29.25:80000005:8000000F:80000012:8000000F:Frame1:16711680:288"
    );
}

/// `CheckBox1.LinkedCell` and the like are the sheet's, for a control on a worksheet.
#[test]
fn a_control_on_a_form_has_none_of_the_members_of_a_sheet() {
    let form = form(
        "all-controls.xlsm",
        "Ev",
        r#"Private Sub UserForm_Initialize()
    Dim Member As Variant
    On Error Resume Next
    For Each Member In Array("LinkedCell", "PrintObject", "Placement", "TopLeftCell")
        Err.Clear
        CallByName CheckBox1, Member, vbGet
        Trail = Trail & Err.Number & ":"
    Next Member
    Err.Clear
    CheckBox1.LinkedCell = "A1"
    Trail = Trail & Err.Number
End Sub
"#,
    );
    assert_eq!(trail(&open(&form)), "438:438:438:438:438");
}

/// A worksheet of three rows and a cell, as `Application.Range(address).Value`.
fn worksheet() -> [ModuleUnit; 2] {
    let unit = |name: &str, module_kind, source: &str| ModuleUnit {
        module_name: name.into(),
        module_kind,
        attributes: ModuleAttributes::named(name),
        source: source.into(),
    };
    [
        unit(
            "Application",
            ModuleKind::Procedural,
            r#"Public C10 As String, C11 As String, C12 As String, D10 As String
Public Function Range(ByVal Address As String) As TestRange
    If Address <> "Sheet1!C10:C12" And Address <> "Sheet1!D10" Then Err.Raise 1004
    Set Range = New TestRange
    Range.Address = Address
End Function
"#,
        ),
        unit(
            "TestRange",
            ModuleKind::Class,
            r#"Public Address As String
Public Property Get Value() As Variant
    Dim Rows(1 To 3, 1 To 1) As Variant
    If Address = "Sheet1!D10" Then
        Value = Application.D10
        Exit Property
    End If
    Rows(1, 1) = Application.C10: Rows(2, 1) = Application.C11: Rows(3, 1) = Application.C12
    Value = Rows
End Property
Public Property Let Value(ByVal NewValue As Variant)
    Application.D10 = NewValue
End Property
Public Function Rows(ByVal Index As Long) As TestRange
    Set Rows = Me
End Function
Public Function Offset(ByVal Down As Long, ByVal Across As Long) As TestRange
    Set Offset = New TestRange
    Offset.Address = "Sheet1!D10"
End Function
"#,
        ),
    ]
}

/// The macro and the expected answers are DNA Calc's test of Excel's recorded ones (f6-values, lines
/// 120 to 180).
#[test]
fn row_source_and_control_source_bind_controls_to_cells() {
    let mut form = form(
        "controls.xlsm",
        "UserForm1",
        r#"Private Sub Note(ByVal what As String)
    Trail = Trail & what & " "
End Sub
Private Sub UserForm_Initialize()
    Note "rows=" & ListBox1.ListCount & ":" & ListBox1.List(1, 0)
    On Error Resume Next
    ListBox1.AddItem "x"
    Note "add=" & Err.Number
    Err.Clear
    ListBox1.Clear
    Note "clear=" & Err.Number
    Err.Clear
    ListBox1.RowSource = "Nope!A1"
    Note "bad=" & Err.Number & ":" & ListBox1.RowSource
    On Error GoTo 0
    Application.C11 = "Teal"
    Note "follow=" & ListBox1.List(1, 0)
    Note "name=" & TextBox1.Text
    TextBox1.Text = "code"
    Note "cell=" & Application.D10
End Sub
Private Sub TextBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    Note "typed=" & Application.D10
End Sub
"#,
    );
    form.cells = true;
    form.project_modules.extend(worksheet());
    form.project_modules[0].source = "Public Trail As String
Public Function Go() As String
    Application.C10 = \"Red\": Application.C11 = \"Green\": Application.C12 = \"Blue\": Application.D10 = \"Ann\"
    UserForm1.Show
    Go = Trail
End Function
"
    .into();
    for control in &mut form.controls {
        match control.name.as_str() {
            "ListBox1" => control.row_source = "Sheet1!C10:C12".into(),
            "TextBox1" => control.control_source = "Sheet1!D10".into(),
            _ => {}
        }
    }
    let session = open(&form);
    let key = |code, shift| {
        session
            .input(FormInput::Key {
                kind: "keydown",
                code,
                shift,
            })
            .unwrap()
    };
    key(65, 2); // Ctrl+A
    session.input(FormInput::Text("Bea")).unwrap();
    key(9, 0);
    assert_eq!(
        trail(&session),
        "rows=3:Green add=70 clear=-2147467259 bad=380:Sheet1!C10:C12 follow=Teal name=Ann cell=Ann typed=code typed=Bea "
    );
}

#[test]
fn lists_have_columns_and_rows_that_code_can_insert_and_remove() {
    let form = form(
        "controls.xlsm",
        "UserForm1",
        r#"Private Sub UserForm_Initialize()
    Dim Rows(0 To 1, 0 To 1) As Variant
    Rows(0, 0) = "a": Rows(0, 1) = 1: Rows(1, 0) = "b": Rows(1, 1) = 2
    With ListBox1
        .ColumnCount = 2
        .BoundColumn = 2
        .List = Rows
        .AddItem "first", 0
        .List(0, 1) = "0"
        .ListIndex = 2
        Trail = .ListCount & ":" & .Value & ":" & .Text & ":" & .Column(1, 1) & ":" & .Column(0) & ":" & UBound(.List, 2)
        .RemoveItem 0
        Trail = Trail & ":" & .ListIndex & ":" & .Value
        .RemoveItem 1
        Trail = Trail & ":" & .ListIndex & ":" & IsNull(.Value) & ":" & .ListCount
    End With
    With ComboBox1
        .List = Array("x", "y")
        .Value = "Y"
        Trail = Trail & ":" & .ListIndex & ":" & .Text & ":" & .Column(0)
        .ColumnCount = 2
        .BoundColumn = 2
        .List = Rows
        .Value = 2
        Trail = Trail & ":" & .Text & ":" & .Value
        .Column = Rows
        .Column(1, 1) = "last"
        Trail = Trail & ":" & .List(0, 0) & .List(0, 1) & .List(1, 0) & .List(1, 1) & ":" & .Column()(1, 0)
        .Column = Array("one", "row")
        Trail = Trail & ":" & .ListCount & .List(0, 1)
    End With
    On Error Resume Next
    ListBox1.List(5) = "z"
    Trail = Trail & ":" & Err.Number
End Sub
"#,
    );
    assert_eq!(
        trail(&open(&form)),
        "3:2:b:1:b:1:1:2:-1:True:1:1:y:y:b:2:ab1last:b:1row:381"
    );
}

/// An authored designer storage with one site, named but of no cached class.
fn unknown_control(name: &[u8; 8], tail: &[u8]) -> Vec<u8> {
    use std::io::Write;
    let mut form = vec![0, 4, 4, 0, 0, 0, 0, 0, 0, 0];
    form.extend(1u32.to_le_bytes());
    form.extend(24u32.to_le_bytes());
    form.extend([0, 1, 0, 0, 0, 0, 16, 0, 1, 0, 0, 0, 8, 0, 0, 0x80]);
    form.extend(name);
    form.extend(tail);
    let mut storage = cfb::CompoundFile::create(std::io::Cursor::new(Vec::new())).unwrap();
    storage.create_storage("/Own").unwrap();
    let mut stream = storage.create_stream("/Own/f").unwrap();
    stream.write_all(&form).unwrap();
    drop(stream);
    storage.into_inner().into_inner()
}

/// A form opens without a control that is not MSForms' own, and its code finds the name.
#[test]
fn a_control_of_another_library_is_an_object_that_is_nothing() {
    use calcforms_calcvba_adapter::office::{read_saved_form, saved_names};
    let file = unknown_control(b"Calendar", &[]);
    let saved = read_saved_form(&file, Path::new("/Own")).unwrap();
    assert_eq!(
        (saved.controls.len(), &*saved.missing),
        (0, &["Calendar".to_owned()][..])
    );
    assert_eq!(saved_names(&file, Path::new("/Own")), ["Calendar"]);
    assert!(read_saved_form(&file, Path::new("/Other")).is_err());

    let mut form = form(
        "all-controls.xlsm",
        "Ev",
        "Private Sub UserForm_Initialize()\n    On Error Resume Next\n    Trail = (Calendar Is Nothing) & \" \" & TextBox1.Name\n    Calendar.Value = 1\n    Trail = Trail & \" \" & Err.Number\nEnd Sub\n",
    );
    // A name that the form has, one that is not a name in VBA, and one twice.
    form.missing = ["TextBox1", "Page1", "my control", "Calendar", "calendar"]
        .map(String::from)
        .into();
    assert_eq!(trail(&open(&form)), "True TextBox1 91");
}

/// A cursor file of 16 by 16 pixels whose point is at `x`, `y`, without any pixels.
fn cursor(x: u8, y: u8) -> Vec<u8> {
    let mut file = vec![0, 0, 2, 0, 1, 0, 16, 16, 0, 0, x, 0, y, 0];
    file.extend([0; 8]);
    file
}

/// A picture is the mouse pointer where MousePointer is fmMousePointerCustom: the control's own, or the form's over a
/// control that asks for nothing. Without a picture that is an arrow.
#[test]
fn a_picture_is_the_mouse_pointer() {
    use calcforms_pal::picture::Picture;
    let code = r#"Private Sub UserForm_Initialize()
    Trail = Image1.MouseIcon.Kind & "|" & CommandButton1.MouseIcon.Kind
    Set CommandButton1.MouseIcon = Image1.MouseIcon
    CommandButton1.MousePointer = fmMousePointerCustom
    CommandButton2.MousePointer = fmMousePointerCustom
    Set TextBox1.MouseIcon = Image1.MouseIcon
    On Error Resume Next
    TextBox1.MousePointer = 55
    Trail = Trail & "|" & Err.Number & "|" & TextBox1.MousePointer
    Err.Clear
    TextBox1.MouseIcon = Image1.Picture
    Trail = Trail & "|" & Err.Number & " " & TextBox1.MouseIcon.Kind
End Sub
"#;
    let mut form = form("all-controls.xlsm", "Ev", code);
    let (own, whole) = (cursor(3, 4), cursor(8, 8));
    let image = form.controls.last_mut().unwrap();
    image.mouse_icon = Some(own.clone());
    image.picture = Some(gif(16, 8));
    form.mouse_icon = Some(whole.clone());
    form.properties.push(("MousePointer", "99".into()));
    assert_eq!(form.omitted(), Vec::<String>::new());
    let session = open(&form);
    let rows = session.accessibility().unwrap();
    let shown = calcforms_pal::accessibility::AccessibilitySnapshot::parse(&rows).unwrap();
    let over = |name: &str| {
        let place = shown.by_name(name).unwrap().place;
        let step = session.input(FormInput::Mouse {
            kind: "mousemove",
            x: place[0] + 4,
            y: place[1] + 4,
            button: 0,
            shift: 0,
        });
        step.unwrap();
        let picture = session
            .pointer_picture()
            .map(|handle| Picture::of(handle).unwrap());
        (
            session.pointer(),
            picture.map(|picture| picture.bytes.clone()),
        )
    };
    assert_eq!(over("CommandButton1"), (99, Some(own)));
    assert_eq!(over("CommandButton2"), (99, None));
    assert_eq!(over("CheckBox1"), (99, Some(whole)));
    assert_eq!(over("TextBox1"), (3, None));
    assert_eq!(trail(&session), "3|0|380|0|485 3");
}
