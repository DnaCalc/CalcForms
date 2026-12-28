//! Excel's `RefEdit` control: a box for a reference that ends in a button.
mod common;
use calcforms_calcvba_adapter::{
    refedit, runtime::OxRuntime, surface::SharedShaper, surface::SurfaceFactory,
};
use calcforms_pal::scene::{Prim, StubShaper};
use common::{call_text, runtime_with};
use std::sync::Arc;

const FORM: &str = r#"Option Explicit
Private WithEvents F As UserForm
Private R As OxReducer
Private WithEvents Cells As RefEdit
Private WithEvents Other As TextBox
Private Log As String
Private Swallow As Boolean

Private Sub Cells_Change()
    Log = Log & "change:" & Cells.Text & " "
End Sub
Private Sub Cells_DropButtonClick()
    Log = Log & "button:" & Cells.Folded & " "
End Sub
Private Sub Cells_KeyDown(KeyCode As Integer, ByVal Shift As Integer)
    Log = Log & "down:" & KeyCode & " "
    If Swallow Then KeyCode = 0
End Sub
Private Sub Cells_KeyPress(KeyAscii As Integer)
    Log = Log & "press:" & KeyAscii & " "
    If KeyAscii = Asc("x") Then KeyAscii = Asc("y")
End Sub
Private Sub Cells_Enter()
    Log = Log & "enter "
End Sub
Private Sub Cells_Exit(ByVal Cancel As ReturnBoolean)
    Log = Log & "exit "
End Sub
Private Sub Cells_BeforeUpdate(ByVal Cancel As ReturnBoolean)
    Log = Log & "before "
End Sub
Private Sub Cells_BeforeDropOrPaste(Cancel As Boolean, ByVal Action As Integer, ByVal Shift As Integer)
    Log = Log & "paste" & Action & " "
    Cancel = True
End Sub
Private Sub Cells_AfterUpdate()
    Log = Log & "after "
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub

Private Sub CalcFormsHostBuild()
    Dim Ignored As String
    Set F = New UserForm
    F.Width = 200
    F.Height = 60
    Set Other = New TextBox
    F.Controls.AddControl Other, "Other"
    Other.Left = 4
    Other.Top = 30
    Set Cells = New RefEdit
    F.Controls.AddControl Cells, "Cells"
    Cells.Left = 4
    Cells.Top = 4
    Cells.Width = 120
    Cells.KeepsWidth = True
    Set R = New OxReducer
    R.Init F
    Ignored = R.Dispatch("show", 0, 0, 0, 0)
End Sub

Private Sub Press(ByVal X As Long, ByVal Y As Long)
    Dim Ignored As String
    Ignored = R.Dispatch("mousemove", X, Y, 0, 0)
    Ignored = R.Dispatch("mousedown", X, Y, 1, 0)
    Ignored = R.Dispatch("mouseup", X, Y, 1, 0)
    F.Render 96, 96
End Sub
Private Sub Key(ByVal Code As Integer)
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Code, 0)
End Sub
Private Sub Letter(ByVal Text As String)
    Dim Ignored As String
    Ignored = R.DispatchChar(Text)
End Sub
Private Function Take() As String
    Take = Trim$(Log) & "|"
    Log = ""
End Function

Public Function Typing() As String
    Press 20, 12
    Letter "a"
    Letter "x"
    Key 8
    Swallow = True
    Key 8
    Swallow = False
    Typing = Take()
    Press 20, 40
    Typing = Typing & Take() & Cells & "|" & Cells.Value & "|" & TypeName(Cells) & "|" & TypeName(Cells.Value)
End Function

Public Function Button() As String
    Press 20, 12
    Button = Take()
    Press 118, 12
    Button = Button & Take()
    Press 118, 12
    Button = Button & Take()
    ' Released beside the button: nothing.
    Dim Ignored As String
    Ignored = R.Dispatch("mousedown", 118, 12, 1, 0)
    Ignored = R.Dispatch("mouseup", 60, 12, 1, 0)
    Button = Button & Take()
    Press 118, 12
    Press 20, 40
    Button = Button & Take() & Cells.Folded & "|"
    Cells.ShowDropButtonWhen = fmShowDropButtonWhenNever
    Press 118, 12
    Button = Button & Take()
End Function

' As Excel 16 answered: F4 is the button, and Enter in the folded form is a character without a key.
Public Function Keys() As String
    Press 20, 12
    Log = ""
    Key 115
    Key 115
    Keys = Take() & Cells.Folded & "|"
    Key 13
    Keys = Keys & Take() & Cells.Folded
End Function

Public Function Pointing() As String
    Press 20, 12
    Letter "="
    Pointing = Take()
    Cells.TakePick "=Data!$B$2", 10
    Cells.TakePick "=Data!$B$2:$C$4", 15
    Letter "+"
    Pointing = Pointing & Take() & Cells.SelStart & "|"
    Press 20, 40
    Pointing = Pointing & Take()
    Cells.Locked = True
    Cells.TakePick "=1", 2
    Pointing = Pointing & Take() & Cells.Text
End Function

Public Function Clip() As String
    Cells.Text = "Data!$A$1"
    Cells.SelStart = 5
    Cells.SelLength = 4
    Cells.Cut
    Clip = Cells.Text & " " & Cells.CanPaste
    Cells.SelStart = 0
    Cells.RowSource = ""
    Cells.Paste
    Clip = Clip & " " & Cells.Text
    ' As in Excel 16.0.20729 the text goes in though the event sets Cancel.
    Cells.Text = "abcdef"
    Cells.SelStart = 2
    Cells.SelLength = 2
    Log = ""
    Cells.Paste
    Clip = Clip & "|" & Cells.Text & " " & Cells.SelStart & " " & Cells.SelLength & " " & Log
End Function

Public Function Tabs() As String
    Cells.Text = "Data!$A$1"
    R.EnterControl "Other"
    Log = ""
    Key 9
    Tabs = R.FocusName & " " & Cells.SelStart & " " & Cells.SelLength & "|" & Take()
End Function

Public Function ShowStates() As String
    Cells.Text = "Data!$A$1:$B$5"
    Other.Text = "other"
    F.Render 96, 96
End Function
Public Function ShowOpen() As String
    Cells.Text = "Data!$A$1"
    F.Render 96, 96
End Function
Public Function ShowFolded() As String
    Cells.Folded = True
    F.Render 96, 96
End Function
Public Function ShowNoMargin() As String
    Cells.Folded = False
    Cells.SelectionMargin = False
    F.Render 96, 96
End Function
Public Function UseFlat() As String
    OxUseLook "15921906,16777215,2105376,6316128,12829635,1987894,16777215,16777215,14742015,30"
    F.Repaint
    F.Render 96, 96
End Function
"#;

fn form(shaper: SharedShaper) -> (OxRuntime, Arc<SurfaceFactory>) {
    let mut modules = refedit::project().modules;
    for module in &mut modules {
        module.attributes.vb_exposed = false;
        module.attributes.vb_creatable = false;
    }
    runtime_with(modules, FORM.into(), "Asks", shaper)
}

#[test]
fn it_is_a_text_box_to_type_in() {
    let (mut form, _) = form(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Typing", vec![]),
        "enter press:97 change:a press:120 change:ay down:8 change:a down:8|exit|a|a|RefEdit|String"
    );
}

#[test]
fn its_button_folds_the_form_and_brings_it_back() {
    let (mut form, _) = form(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Button", vec![]),
        "enter|button:True|button:False||button:True exit|False|enter|"
    );
}

#[test]
fn f4_is_its_button_and_enter_brings_the_form_back() {
    let (mut form, _) = form(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Keys", vec![]),
        "down:115 button:True down:115|True|press:13|False"
    );
}

#[test]
fn what_the_person_points_at_counts_as_typed() {
    let (mut form, _) = form(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Pointing", vec![]),
        "enter press:61 change:=|change:=Data!$B$2 change:=Data!$B$2:$C$4 press:43 change:=Data!$B$2:$C$4+|16|exit||=Data!$B$2:$C$4+"
    );
}

/// As Excel 16 draws it: the text starts at the edge of the folded box.
#[test]
fn the_margin_before_its_text_goes_when_the_form_is_folded() {
    let (mut form, surface) = form(Arc::new(StubShaper));
    let mut left = |shown: &str| {
        call_text(&mut form, shown, vec![]);
        let scene = surface.scene().unwrap().unwrap();
        let texts = scene.nodes.iter().flat_map(|node| &node.prims);
        texts
            .filter_map(|prim| match prim {
                Prim::DrawText { run, rect, .. } => {
                    let run = scene.text_run(*run)?;
                    (run.source.to_string() == "Data!$A$1").then_some(rect.x)
                }
                _ => None,
            })
            .next()
            .unwrap()
    };
    let (open, folded, off) = (left("ShowOpen"), left("ShowFolded"), left("ShowNoMargin"));
    assert_eq!((open - folded, folded), (6.0, off));
}

#[test]
fn code_cuts_and_pastes_in_it() {
    let (mut form, _) = form(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Clip", vec![]),
        "Data! True $A$1Data!|ab$A$1ef 6 0 paste2 change:ab$A$1ef "
    );
}

#[test]
fn the_tab_key_selects_its_text() {
    let (mut form, _) = form(Arc::new(StubShaper));
    assert_eq!(call_text(&mut form, "Tabs", vec![]), "Cells 0 9|enter|");
}

/// The bytes of the form with a RefEdit that MS-OFORMS 3.4 shows, with a RefEdit of our own values in it.
fn saved_form() -> Vec<u8> {
    use std::io::Write;
    let bytes = |text: &str| -> Vec<u8> {
        let pairs = text.split_whitespace();
        pairs
            .map(|pair| u8::from_str_radix(pair, 16).unwrap())
            .collect()
    };
    let mut form = bytes(
        "00 04 24 00 08 0C 10 0C 01 00 00 00 FF FF 00 00 01 00 00 00 00 7D 00 00 \
         F2 16 00 00 31 12 00 00 9C 13 01 00 CE 89 00 00 \
         03 52 E3 0B 91 8F CE 11 9D E3 00 AA 00 4B B8 51 01 00 00 00 90 01 44 42 01 00 07 56 65 72 64 61 6E 61 \
         01 00 00 00 38 00 4B 00 00 00 00 00 00 00 \
         12 45 02 00 00 00 00 00 C0 00 00 00 00 00 00 46 12 1D D2 8B 42 EC CE 11 9E 0D 00 AA 00 60 02 F3 \
         18 45 02 00 00 00 00 00 C0 00 00 00 00 00 00 46 \
         01 00 00 00 2C 00 00 00 00 01 9D 9D 00 00 24 00 E5 01 00 00 08 00 00 80 01 00 00 00 48 00 00 00 \
         00 00 00 80 52 65 66 45 64 69 74 31 9D 06 00 00 45 08 00 00",
    );
    // Value "A1:B2", 72 by 18 points, a button that folds and always shows.
    let mut object = bytes(
        "00 02 24 00 01 01 54 80 00 00 00 00 1B 48 80 2C 02 03 9D 9D 05 00 00 80 \
         EC 09 00 00 7B 02 00 00 41 31 3A 42 32 9D 9D 9D",
    );
    let text = calcforms_formfile::new_record(calcforms_formfile::ControlKind::Label, (72.0, 18.0));
    let text = text.unwrap();
    // The label's font, behind its own properties.
    object.extend(&text[4 + usize::from(text[2])..]);
    form[0xa4..0xa8].copy_from_slice(&(object.len() as u32).to_le_bytes());
    let mut storage = cfb::CompoundFile::create(std::io::Cursor::new(Vec::new())).unwrap();
    storage.create_storage("/Own").unwrap();
    for (name, data) in [("f", form), ("o", object)] {
        let mut stream = storage.create_stream(format!("/Own/{name}")).unwrap();
        stream.write_all(&data).unwrap();
    }
    storage.into_inner().into_inner()
}

#[test]
fn a_saved_form_opens_with_it_and_a_host_can_point() {
    use calcforms_calcvba_adapter::office::{read_saved_form, ControlKind, WorkbookForm};
    use calcforms_calcvba_adapter::session::{FormInput, FormSession, Step};
    let saved = read_saved_form(&saved_form(), std::path::Path::new("/Own")).unwrap();
    let [control] = &saved.controls[..] else {
        panic!("{saved:?}")
    };
    assert_eq!(
        (control.kind, &*control.name, &*control.value),
        (ControlKind::RefEdit, "RefEdit1", "A1:B2")
    );
    let mut form = WorkbookForm::new("Ask", 200.0, 100.0);
    form.controls = saved.controls;
    form.original_source = "Private Sub RefEdit1_DropButtonClick()\n    Me.Caption = \"button\"\nEnd Sub\n\
        Private Sub RefEdit1_Change()\n    Me.Caption = TypeName(RefEdit1) & RefEdit1.Value\nEnd Sub\n"
        .into();
    form.project_modules = vec![calcvba_symbol::manifest::ModuleUnit {
        module_name: "Macros".into(),
        module_kind: calcvba_symbol::manifest::ModuleKind::Procedural,
        attributes: calcvba_symbol::manifest::ModuleAttributes::named("Macros"),
        source: "Public Sub Ask1()\n    Ask.Show\nEnd Sub\n".into(),
    }];
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    let caption = |step: Step| match step {
        Step::Form(open) => open.caption,
        step => panic!("{step:?}"),
    };
    session.start("Macros", "Ask1").unwrap();
    let box_now = || {
        let now = session.picking().unwrap();
        (now.folded, now.selection, now.text)
    };
    let now = session.picking().unwrap();
    assert_eq!((&*now.name, now.folded), ("RefEdit1", false));
    assert_eq!(now.place.map(f64::round), [48.0, 60.0, 72.0, 18.0]);
    let pick = FormInput::Pick {
        text: "Data!$C$3",
        caret: 9,
    };
    assert_eq!(caption(session.input(pick).unwrap()), "RefEditData!$C$3");
    assert_eq!(box_now(), (false, (9, 0), "Data!$C$3".into()));
    for kind in ["mousedown", "mouseup"] {
        let press = FormInput::Mouse {
            kind,
            x: 114,
            y: 69,
            button: 1,
            shift: 0,
        };
        session.input(press).unwrap();
    }
    assert!(box_now().0);
    // As in Excel 16 it is 250 pixels wide then, and keeps to its form.
    let folded = session.picking().unwrap().place;
    assert_eq!(folded[2].round(), 188.0);
    assert!(
        folded[0] >= 0.0 && folded[0] + folded[2] <= 189.0,
        "{folded:?}"
    );
    let enter = FormInput::Key {
        kind: "keydown",
        code: 13,
        shift: 0,
    };
    assert_eq!(caption(session.input(enter).unwrap()), "button");
    assert!(!box_now().0);
    let open = session.picking().unwrap().place;
    assert_eq!(open.map(f64::round), [48.0, 60.0, 72.0, 18.0]);
}

/// Code puts one on a form by its class string, which is not one of MSForms' own.
#[test]
fn code_adds_one_to_a_form() {
    use calcforms_calcvba_adapter::office::WorkbookForm;
    use calcforms_calcvba_adapter::session::{FormInput, FormSession, Step};
    let mut form = WorkbookForm::new("Ask", 200.0, 100.0);
    form.original_source = "Private WithEvents Box As RefEdit.RefEdit\nPublic Trail As String\n\
        Private Sub UserForm_Initialize()\n    Set Box = Me.Controls.Add(\"RefEdit.Ctrl\", \"Cells\")\n    \
        Trail = TypeName(Box) & Me.Controls.Count & Me.Controls(\"Cells\").Name\n    \
        Me.Controls(\"Cells\").Text = \"B2\"\n    \
        Trail = Trail & \" \" & Me.Controls.Add(\"RefEdit.Ctrl\").Name\n    \
        On Error Resume Next\n    Me.Controls.Add \"No.Such.1\"\n    Me.Caption = Trail & \" \" & Err.Number\nEnd Sub\n\
        Private Sub Box_Change()\n    Trail = Trail & \" change:\" & Box.Text\nEnd Sub\n"
        .into();
    form.project_modules = vec![calcvba_symbol::manifest::ModuleUnit {
        module_name: "Macros".into(),
        module_kind: calcvba_symbol::manifest::ModuleKind::Procedural,
        attributes: calcvba_symbol::manifest::ModuleAttributes::named("Macros"),
        source: "Public Function Go() As String\n    Ask.Show\nEnd Function\n".into(),
    }];
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    session.start("Macros", "Go").unwrap();
    let Step::Form(open) = session.input(FormInput::Enter("Cells")).unwrap() else {
        panic!("the form closed")
    };
    assert_eq!(open.caption, "RefEdit1Cells change:B2 RefEdit1 -2147221005");
    assert_eq!(session.picking().unwrap().text, "B2");
}

/// Pictures to look at: `CALCFORMS_PICTURES=<folder> cargo test --test refedit`.
#[test]
fn pictures_of_the_box() {
    let Some(folder) = std::env::var_os("CALCFORMS_PICTURES") else {
        return;
    };
    let Ok(font) = calcforms_pal_win::load_ui_font() else {
        return;
    };
    let id = calcforms_pal::scene::FontId(1);
    let shaper = calcforms_pal_win::AbGlyphShaper::new(id, font.clone());
    let (mut form, surface) = form(Arc::new(shaper));
    let mut fonts = calcforms_pal_win::FontTable::new();
    fonts.add(id, font);
    call_text(&mut form, "ShowStates", vec![]);
    for look in ["classic", "flat"] {
        let scene = surface.snapshot().unwrap().scene.unwrap();
        let path = std::path::Path::new(&folder).join(format!("refedit-{look}.png"));
        calcforms_pal_win::render_scene_to_png(&scene, 800, 240, &fonts, &path).unwrap();
        call_text(&mut form, "UseFlat", vec![]);
    }
}
