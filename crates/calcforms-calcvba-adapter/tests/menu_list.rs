//! `CalcFormsExtra.MenuList`: the rows of a menu.
mod common;
use calcforms_calcvba_adapter::extra;
use common::{call_text, runtime_with};
use std::sync::Arc;

const FORM: &str = r#"Option Explicit
Private F As UserForm
Private R As OxReducer
Private WithEvents Rows As MenuList
Private Log As String

Private Sub Rows_Chosen(ByVal Key As String)
    Log = Log & "chosen " & Key & " "
End Sub
Private Sub Rows_Submenu(ByVal Key As String, ByVal Top As Single, ByVal ByPointer As Boolean)
    Log = Log & "submenu " & Key & " " & Top & " " & ByPointer & " "
End Sub
Private Sub Rows_SubmenuLeft()
    Log = Log & "left submenu "
End Sub
Private Sub Rows_Leave(ByVal Way As exMenuWay)
    Log = Log & "leave" & Way & " "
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
    F.Height = 200
    Set Rows = New MenuList
    Rows.AddHeading "Edit"
    Rows.AddRow "cut", "Cu&t", "Ctrl+X"
    Rows.AddRow "copy", "&Copy", "Ctrl+C"
    Rows.AddLine
    Rows.AddRow "paste", "&Paste"
    Rows.AddRow "special", "Paste &Special..."
    Rows.AddRow "clear", "Clear && &Reset"
    Rows.AddRow "color", "C&olor"
    Rows.AddRow "size", "&Size"
    Rows.RowEnabled(4) = False
    Rows.RowChecked(6) = True
    Rows.HasSubmenu(7) = True
    F.Controls.AddControl Rows, "Rows"
    Rows.Width = 150
    Rows.Height = Rows.BestHeight
    Set R = New OxReducer
    R.Init F
    Ignored = R.Dispatch("show", 0, 0, 0, 0)
    F.Render 96, 96
    Rows.Width = Rows.BestWidth
End Sub

Private Function Took(ByVal What As String) As String
    Took = What & "=" & Rows.ListIndex & " " & Log & "| "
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
Private Function Mouse(ByVal Kind As String, ByVal Y As Long) As String
    Dim Ignored As String
    Ignored = R.Dispatch(Kind, 40, Y, IIf(Kind = "mousemove", 0, 1), 0)
    F.Render 96, 96
    Mouse = Took(Kind)
End Function

Public Function Keys() As String
    ' Over the line, onto the row that is off, and round from the last to the first.
    Keys = Key(40) & Key(40) & Key(40) & Key(13) & Key(35) & Key(40) & Key(13) & Key(38) & Key(36)
End Function
Public Function Ways() As String
    Rows.ListIndex = 7
    Ways = Key(39) & Key(13)
    Rows.SubmenuRow = 7
    Ways = Ways & Key(38) & Key(39) & Key(37) & Key(27)
End Function
Public Function Letters() As String
    ' One row has the access key C, two have S, none has E, and P's row is off.
    Letters = Letter("c") & Letter("s") & Letter("s") & Letter("e") & Letter("p")
    Letters = Letters & Rows.RowCaption(6)
End Function
Public Function Pointer() As String
    ' Rows are 16.5 points high from 2.25 on, and the line 5.25.
    Pointer = Mouse("mousemove", 30) & Mouse("mousemove", 60) & Mouse("mousemove", 110) & Mouse("mousemove", 54)
    Rows.SubmenuRow = 7
    Pointer = Pointer & Mouse("mousemove", 40) & Mouse("mousedown", 40) & Mouse("mouseup", 40)
    Pointer = Pointer & Mouse("mousedown", 65) & Mouse("mouseup", 65) & Mouse("mousedown", 110) & Mouse("mouseup", 110)
End Function
Public Function Short() As String
    Dim Best As Single
    Best = Rows.BestHeight
    Rows.Height = 60
    F.Render 96, 96
    Short = Best & " " & Key(35) & Rows.ScrollTop & " " & Key(38) & Key(38) & Key(38) & Rows.ScrollTop & " " & Key(36) & Rows.ScrollTop
    Short = Short & " " & Mouse("mousedown", 55) & Rows.ScrollTop & " " & R.RepeatDelay & " "
    Short = Short & Mouse("repeat", 55) & Rows.ScrollTop & " " & Mouse("mouseup", 55) & R.RepeatDelay
End Function
Public Function Look(ByVal Flat As Boolean) As String
    If Flat Then OxUseLook "15921906,16777215,2105376,6316128,12829635,1987894,16777215,16777215,14742015,30"
    Rows.ListIndex = 2
    F.Repaint
    F.Render 96, 96
    Look = CStr(Rows.BestWidth > 60)
End Function
"#;

fn menu(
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
    runtime_with(modules, FORM.into(), "Menus", shaper)
}

fn answer(member: &str) -> String {
    let (mut form, _) = menu(Arc::new(calcforms_pal::scene::StubShaper));
    call_text(&mut form, member, vec![])
}

#[test]
fn the_keys_go_through_the_rows() {
    assert_eq!(
        answer("Keys"),
        "key40=1 | key40=2 | key40=4 | key13=4 | key35=8 | key40=1 | key13=1 chosen cut | key38=8 | key36=1 | "
    );
}

#[test]
fn the_owner_hears_of_submenus_and_of_leaving() {
    assert_eq!(
        answer("Ways"),
        "key39=7 submenu color 106.5 False | key13=7 submenu color 106.5 False | \
         key38=6 left submenu | key39=6 | key37=6 leave0 | key27=6 leave1 | "
    );
}

#[test]
fn a_letter_chooses_the_only_row_with_that_access_key() {
    assert_eq!(
        answer("Letters"),
        "c=2 chosen copy | s=5 | s=8 | e=8 | p=4 | Clear & Reset"
    );
}

#[test]
fn the_pointer_marks_and_the_release_chooses() {
    assert_eq!(
        answer("Pointer"),
        "mousemove=1 | mousemove=4 | mousemove=7 submenu color 106.5 True | mousemove=7 | mousemove=2 left submenu | \
         mousedown=2 | mouseup=2 chosen copy | mousedown=4 | mouseup=4 | \
         mousedown=7 submenu color 106.5 False | mouseup=7 | "
    );
}

#[test]
fn rows_that_do_not_fit_scroll() {
    assert_eq!(
        answer("Short"),
        "141.75 key35=8 | 81.75 key38=7 | key38=6 | key38=5 | 64.5 key36=1 | 0 \
         mousedown=1 | 16.5 50 repeat=1 | 33 mouseup=1 | 0"
    );
}

/// Pictures to look at: `CALCFORMS_PICTURES=<folder> cargo test --test menu_list`.
#[test]
fn pictures_of_the_menu() {
    let Some(folder) = std::env::var_os("CALCFORMS_PICTURES") else {
        return;
    };
    let Ok(font) = calcforms_pal_win::load_ui_font() else {
        return;
    };
    let id = calcforms_pal::scene::FontId(1);
    let (mut form, surface) = menu(Arc::new(calcforms_pal_win::AbGlyphShaper::new(
        id,
        font.clone(),
    )));
    let mut fonts = calcforms_pal_win::FontTable::new();
    fonts.add(id, font);
    for (look, flat) in [("classic", false), ("flat", true)] {
        let flat = calcvba_runtime::variant::Variant::from_bool(flat);
        assert_eq!(call_text(&mut form, "Look", vec![flat]), "True");
        let scene = surface.snapshot().unwrap().scene.unwrap();
        let path = std::path::Path::new(&folder).join(format!("menu-{look}.png"));
        calcforms_pal_win::render_scene_to_png(&scene, 540, 540, &fonts, &path).unwrap();
    }
}
