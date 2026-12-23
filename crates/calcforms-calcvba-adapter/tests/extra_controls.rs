//! `CalcFormsExtra`: the controls that MSForms doesn't have.
mod common;
use calcforms_calcvba_adapter::extra;
use common::{call_text, runtime_with};
use std::sync::Arc;

/// `Wide` fills its place with the palette; `Box` opens it. Two sections of ten and two colors.
const FORM: &str = r#"Option Explicit
Private WithEvents F As UserForm
Private R As OxReducer
Private WithEvents Wide As ColorPalette
Private WithEvents Box As ColorPalette
Private WithEvents Done As CommandButton
Private Log As String

Private Sub Wide_Click()
    Log = Log & "wide:" & Wide.Value & ":" & Wide.Text & " "
End Sub
Private Sub Box_Change()
    Log = Log & "change:" & Box.Value & ":" & Hex$(Box.Color) & " "
End Sub
Private Sub Box_Click()
    Log = Log & "click "
End Sub
Private Sub Box_MoreClick()
    Log = Log & "more "
End Sub
Private Sub Done_Click()
    Log = Log & "done "
End Sub

Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Private Sub Dress(ByVal P As ColorPalette, ByVal Automatic As String, ByVal NoColor As String, ByVal More As String)
    P.Colors = "Theme Colors" & vbTab & "FFFFFF White" & vbTab & "000000 Black" & vbTab & "E7E6E6 Light Gray" & vbTab & "44546A Blue-Gray" & vbTab & _
        "4472C4 Blue" & vbTab & "ED7D31 Orange" & vbTab & "A5A5A5 Gray" & vbTab & "FFC000 Gold" & vbTab & "5B9BD5 Light Blue" & vbTab & "70AD47 Green" & vbLf & _
        "Standard Colors" & vbTab & "C00000" & vbTab & "FF0000 Red"
    P.AutomaticCaption = Automatic
    P.NoColorCaption = NoColor
    P.MoreCaption = More
End Sub

Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 412
    F.Height = 229.25
    Set Wide = New ColorPalette
    Dress Wide, "", "No Color", ""
    F.Controls.AddControl Wide, "Wide"
    Wide.Left = 10
    Wide.Top = 10
    Wide.Width = Wide.PaletteWidth
    Wide.Height = Wide.PaletteHeight
    Set Box = New ColorPalette
    Dress Box, "Automatic", "", "More Colors..."
    Box.DropDown = True
    F.Controls.AddControl Box, "Box"
    Box.Left = 200
    Box.Top = 10
    Box.Width = 60
    Box.Height = 18
    Set Done = F.Controls.Add("Forms.CommandButton.1", "Done")
    Done.Left = 220
    Done.Top = 60
    Done.Width = 60
    Done.Height = 20
    Done.Caption = "OK"
    Done.Default = True
    Done.Cancel = True
    Set R = New OxReducer
    R.Init F
    Dim Ignored As String
    Ignored = R.Dispatch("show", 0, 0, 0, 0)
End Sub

Private Sub CalcFormsHostPerformInitialize()
End Sub

Private Sub Press(ByVal X As Long, ByVal Y As Long)
    Dim Ignored As String
    Ignored = R.Dispatch("mousemove", X, Y, 0, 0)
    Ignored = R.Dispatch("mousedown", X, Y, 1, 0)
    Ignored = R.Dispatch("mouseup", X, Y, 1, 0)
    F.Render 96, 96
End Sub

Private Function Key(ByVal Code As Integer) As String
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Code, 0)
    Ignored = R.DispatchKey("keyup", Code, 0)
    F.Render 96, 96
End Function

Private Function Take() As String
    Take = Trim$(Log) & "|"
    Log = ""
End Function

Public Function Mouse() As String
    ' The palette's head is 15 high, its colors stand 15.75 apart: Blue is the fifth.
    Press 10 + 4 + 4 * 16 + 4, 10 + 20 + 4
    Mouse = Take()
    ' Between two colors nothing is chosen.
    Press 10 + 4 + 14, 10 + 20 + 4
    Mouse = Mouse & Take()
    ' The box opens the palette below it, over the button, and the first click is the palette's.
    Press 230, 15
    Mouse = Mouse & Box.DropDownOpen & "|"
    Press 200 + 8 + 16, 10 + 18 + 4 + 18 + 15 + 4
    Mouse = Mouse & Box.DropDownOpen & "|" & Take()
    ' A press beside the open palette only closes it.
    Press 230, 15
    Press 390, 190
    Mouse = Mouse & Box.DropDownOpen & "|" & Take()
End Function

Public Function Keys() As String
    Box.Value = 0
    Log = ""
    R.EnterControl "Box"
    Key 40
    Keys = Box.DropDownOpen & "|"
    ' Down from White is Black's neighbour in the next section, right of it Red; Enter takes it and
    ' does not press the default button.
    Key 40
    Key 39
    Key 13
    Keys = Keys & Box.DropDownOpen & "|" & Take()
    ' Escape closes the palette and does not cancel the form; the next one does.
    Key 40
    Key 27
    Keys = Keys & Box.DropDownOpen & "|" & Take()
    Key 27
    Keys = Keys & Take()
    ' Up from the first color is Automatic, and the last row is More Colors, which chooses nothing.
    Box.Value = 0
    Log = ""
    R.EnterControl "Box"
    Key 40
    Key 38
    Key 13
    Keys = Keys & Take() & Box.Text & "|"
    Key 40
    Key 40
    Key 40
    Key 40
    Key 13
    Keys = Keys & Take() & Box.Text
End Function

' MSForms counts controls from 0.
Public Function ByIndex() As String
    ByIndex = F.Controls.Item(0).Core.Name & " " & F.Controls(F.Controls.Count - 1).Core.Name & " " & F.Controls("Box").Core.Name
End Function

Public Function OpenBox() As String
    Wide.Value = 4
    Box.Value = 7
    Press 230, 15
    Dim Ignored As String
    Ignored = R.Dispatch("mousemove", 200 + 8 + 16, 10 + 18 + 4 + 18 + 15 + 4, 0, 0)
    F.Render 96, 96
End Function
Public Function UseFlat() As String
    OxUseLook "15921906,16777215,2105376,6316128,12829635,1987894,16777215,16777215,14742015,30"
    F.Repaint
    F.Render 96, 96
End Function
"#;

#[test]
fn a_color_is_chosen_with_the_mouse() {
    let (mut form, _) = palettes(Arc::new(calcforms_pal::scene::StubShaper));
    assert_eq!(
        call_text(&mut form, "Mouse", vec![]),
        "wide:4:Blue||True|False|change:1:0 click|False||"
    );
}

#[test]
fn a_color_is_chosen_with_the_keys() {
    let (mut form, _) = palettes(Arc::new(calcforms_pal::scene::StubShaper));
    assert_eq!(
        call_text(&mut form, "Keys", vec![]),
        "True|False|change:11:FF0000 click|False||done|change:-2:0 click|Automatic|more|Automatic"
    );
}

#[test]
fn a_forms_controls_are_found_by_number_and_by_name() {
    let (mut form, _) = palettes(Arc::new(calcforms_pal::scene::StubShaper));
    assert_eq!(call_text(&mut form, "ByIndex", vec![]), "Wide Done Box");
}

fn palettes(
    shaper: calcforms_calcvba_adapter::surface::SharedShaper,
) -> (
    calcforms_calcvba_adapter::runtime::OxRuntime,
    Arc<calcforms_calcvba_adapter::surface::SurfaceFactory>,
) {
    // In one project with the form and MSForms, the classes are private as theirs are.
    let mut modules = extra::project().modules;
    for module in &mut modules {
        module.attributes.vb_exposed = false;
        module.attributes.vb_creatable = false;
    }
    runtime_with(modules, FORM.into(), "Palettes", shaper)
}

/// Pictures to look at: `CALCFORMS_PICTURES=<folder> cargo test --test extra_controls`.
#[test]
fn pictures_of_the_palettes() {
    let Some(folder) = std::env::var_os("CALCFORMS_PICTURES") else {
        return;
    };
    let Ok(font) = calcforms_pal_win::load_ui_font() else {
        return;
    };
    let id = calcforms_pal::scene::FontId(1);
    let (mut form, surface) = palettes(Arc::new(calcforms_pal_win::AbGlyphShaper::new(
        id,
        font.clone(),
    )));
    let mut fonts = calcforms_pal_win::FontTable::new();
    fonts.add(id, font);
    call_text(&mut form, "OpenBox", vec![]);
    for look in ["classic", "flat"] {
        let scene = surface.snapshot().unwrap().scene.unwrap();
        let path = std::path::Path::new(&folder).join(format!("palettes-{look}.png"));
        calcforms_pal_win::render_scene_to_png(&scene, 1200, 600, &fonts, &path).unwrap();
        call_text(&mut form, "UseFlat", vec![]);
    }
}
