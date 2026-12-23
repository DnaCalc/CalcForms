//! Forms that Excel 16.0 build 20625 saved, with every MSForms control type, Frames and a
//! MultiPage. The two workbooks and the expected answers are DNA Calc's (dc-3ir9d, lane frm1).
use calcforms_calcvba_adapter::office::{ControlKind, WorkbookForm};
use calcforms_calcvba_adapter::session::{FormInput, FormSession, Step};
use calcforms_pal::scene::StubShaper;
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
fn a_password_box_is_refused_and_not_shown_in_clear() {
    let mut form = form("controls.xlsm", "UserForm1", "");
    let name = form.controls[1].name.clone();
    form.controls[1].omitted.push("PasswordChar");
    assert!(form.module().unwrap_err().starts_with(&name));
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
        "+C1 | -C1 +F +C2 | -F +T1 | -T1 +F -C2 +T3 | -F +C1 -C1 +F +T3 | 2110 2110 "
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
