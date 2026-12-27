//! `CalcFormsExtra`'s buttons and groups for a ribbon, and its number box with a spin button.
mod common;
use calcforms_calcvba_adapter::{
    extra, runtime::OxRuntime, surface::SharedShaper, surface::SurfaceFactory,
};
use calcforms_pal::picture::Picture;
use calcforms_pal::scene::{Prim, StubShaper, TextKey, TextRun, TextShaper};
use common::{call_text, runtime_with};
use std::sync::Arc;

const FORM: &str = r#"Option Explicit
Private WithEvents F As UserForm
Private R As OxReducer
Private WithEvents Group As RibbonGroup
Private WithEvents Paste As RibbonButton
Private WithEvents Bold As RibbonButton
Private WithEvents Ink As RibbonButton
Private WithEvents Cells As RibbonButton
Private WithEvents Grey As RibbonButton
Private Box As TextBox
Private WithEvents Indent As SpinEdit
Private Log As String

Private Sub Indent_Change()
    Log = Log & Indent.Value & " "
End Sub
Private Sub Indent_Accepted()
    Log = Log & "enter "
End Sub
Private Sub Indent_Cancelled()
    Log = Log & "esc "
End Sub

Private Sub Group_LauncherClick()
    Log = Log & "launcher "
End Sub
Private Sub Paste_Click()
    Log = Log & "paste "
End Sub
Private Sub Paste_ArrowClick()
    Log = Log & "paste-menu "
End Sub
Private Sub Bold_Click()
    Log = Log & "bold:" & Bold.Value & " "
End Sub
Private Sub Ink_Click()
    Log = Log & "ink "
End Sub
Private Sub Ink_ArrowClick()
    Log = Log & "ink-menu "
End Sub
Private Sub Cells_Click()
    Log = Log & "wrong "
End Sub
Private Sub Cells_ArrowClick()
    Log = Log & "cells-menu "
End Sub
Private Sub Grey_Click()
    Log = Log & "wrong "
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub

Private Function Add(ByVal Name As String, ByVal Caption As String, ByVal L As Single, ByVal T As Single, ByVal W As Single, ByVal H As Single) As RibbonButton
    Set Add = New RibbonButton
    Add.Caption = Caption
    Add.Picture = "PICTURE"
    F.Controls.AddControl Add, Name
    Add.Left = L
    Add.Top = T
    Add.Width = W
    Add.Height = H
End Function

Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 312
    F.Height = 109.25
    Set Group = New RibbonGroup
    Group.Caption = "Clipboard"
    Group.Launcher = True
    F.Controls.AddControl Group, "Group"
    Group.Width = 250
    Group.Height = 78
    Set Paste = Add("Paste", "Paste", 4, 2, 36, 60)
    Paste.Large = True
    Paste.Arrow = exRibbonArrowSplit
    Set Bold = Add("Bold", "", 44, 2, 20, 18)
    Bold.Toggle = True
    Set Ink = Add("Ink", "", 66, 2, 30, 18)
    Ink.Arrow = exRibbonArrowSplit
    Ink.MarkColor = &HFF0000
    Set Cells = Add("Cells", "Conditional Formatting", 160, 2, 60, 60)
    Cells.Large = True
    Cells.Arrow = exRibbonArrowOnly
    Set Grey = Add("Grey", "Format Painter", 44, 22, 90, 18)
    Grey.Enabled = False
    Set Box = New TextBox
    F.Controls.AddControl Box, "Box"
    Box.Left = 98
    Box.Top = 2
    Box.Width = 56
    Box.Height = 18
    Dim Spin As SpinButton
    Set Spin = New SpinButton
    F.Controls.AddControl Spin, "Spin"
    Set Indent = New SpinEdit
    Indent.Join Box, Spin
    Indent.Unit = " cm"
    Indent.SetRange 0, 2, 0.5
    Set R = New OxReducer
    R.Init F
    Dim Ignored As String
    Ignored = R.Dispatch("show", 0, 0, 0, 0)
End Sub

Private Sub Move(ByVal X As Long, ByVal Y As Long)
    Dim Ignored As String
    Ignored = R.Dispatch("mousemove", X, Y, 0, 0)
End Sub
Private Sub Press(ByVal X As Long, ByVal Y As Long)
    Dim Ignored As String
    Move X, Y
    Ignored = R.Dispatch("mousedown", X, Y, 1, 0)
    Ignored = R.Dispatch("mouseup", X, Y, 1, 0)
    F.Render 96, 96
End Sub
Private Function Take() As String
    Take = Trim$(Log) & "|"
    Log = ""
End Function

Public Function Mouse() As String
    Dim Ignored As String
    Press 20, 15
    Press 20, 50
    Mouse = Take()
    Press 54, 10
    Press 54, 10
    Mouse = Mouse & Take()
    Press 72, 10
    Press 92, 10
    Mouse = Mouse & Take()
    Press 180, 15
    Press 60, 30
    Press 243, 71
    Press 230, 30
    Mouse = Mouse & Take()
    ' A press that is released elsewhere does nothing, and no click took the focus from Paste, where
    ' the form's opening put it.
    Ignored = R.Dispatch("mousedown", 54, 10, 1, 0)
    Ignored = R.Dispatch("mouseup", 230, 30, 1, 0)
    Mouse = Mouse & Take() & R.FocusName
End Function

Public Function Keys() As String
    Dim Name As Variant, Ignored As String
    For Each Name In Array("Paste", "Bold", "Cells")
        R.EnterControl CStr(Name)
        Ignored = R.DispatchKey("keydown", 32, 0)
        Ignored = R.DispatchKey("keydown", 40, 0)
        Keys = Keys & Take()
    Next Name
End Function

' What the pointer changes on the screen: each step is a new picture until it is back outside.
Public Function Pointer() As String
    Dim Start As String, Over As String
    Start = F.LastSceneToken
    Move 54, 10
    Over = F.LastSceneToken
    Pointer = (Over <> Start) & " "
    Move 55, 11
    Pointer = Pointer & (F.LastSceneToken = Over) & " "
    Move -1, -1
    Pointer = Pointer & (F.LastSceneToken = Over)
End Function

Private Sub Key(ByVal Code As Integer)
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Code, 0)
End Sub
Private Sub Enter(ByVal Text As String)
    Box.Text = Text
    Key 13
End Sub
' Presses at the two halves of the spin button, keys, and typed texts.
Public Function Numbers() As String
    Press 147, 6
    Press 147, 6
    Press 147, 16
    Numbers = Take() & R.FocusName & "|" & Box.Text & "|"
    R.EnterControl "Box"
    Key 38
    Key 38
    Key 38
    Key 38
    Numbers = Numbers & Take()
    Enter "1.25 CM"
    Enter "0.75"
    Enter "9"
    Enter "nothing"
    Numbers = Numbers & Take() & Box.Text & "|"
    Box.Text = "1"
    Key 27
    Numbers = Numbers & Take() & Box.Text & "|"
    Dim Ignored As String
    Box.SelStart = 0
    Box.SelLength = 9
    Ignored = R.DispatchChar("1")
    R.EnterControl "Paste"
    Numbers = Numbers & Take()
    Indent.Mixed = True
    Numbers = Numbers & Box.Text & "|"
    R.EnterControl "Box"
    Key 40
    Numbers = Numbers & Take()
End Function

Public Function Widths() As String
    Widths = CStr(Paste.BestWidth > 24) & " " & CStr(Cells.BestWidth < Grey.BestWidth)
End Function

Public Function MakeLow() As String
    Cells.Height = 54
    Cells.Font.Size = 9
    F.Render 96, 96
End Function
Public Function ShowStates() As String
    Bold.Value = True
    Cells.MenuOpen = True
    Move 72, 10
    F.Render 96, 96
End Function
Public Function UseFlat() As String
    OxUseLook "15921906,16777215,2105376,6316128,12829635,1987894,16777215,16777215,14742015,30"
    F.Repaint
    F.Render 96, 96
End Function
"#;

/// A picture of 2 by 2 pixels.
fn ribbon(shaper: SharedShaper) -> (OxRuntime, Arc<SurfaceFactory>) {
    let mut bmp = b"BM".to_vec();
    for value in [70_u32, 0, 54, 40, 2, 2, 1 | 24 << 16, 0, 16, 0, 0, 0, 0] {
        bmp.extend(value.to_le_bytes());
    }
    bmp.extend([
        200, 80, 20, 40, 160, 240, 0, 0, 60, 180, 90, 90, 90, 90, 0, 0,
    ]);
    let (_, picture) = Picture::keep(&bmp).unwrap();
    let mut modules = extra::project().modules;
    for module in &mut modules {
        module.attributes.vb_exposed = false;
        module.attributes.vb_creatable = false;
    }
    let form = FORM.replace("PICTURE", &picture.text());
    runtime_with(modules, form, "Ribbon", shaper)
}

#[test]
fn buttons_and_their_arrows_answer_the_mouse() {
    let (mut form, _) = ribbon(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Mouse", vec![]),
        "paste paste-menu|bold:True bold:False|ink ink-menu|cells-menu launcher||Paste"
    );
}

#[test]
fn buttons_and_their_arrows_answer_the_keys() {
    let (mut form, _) = ribbon(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Keys", vec![]),
        "paste paste-menu|bold:True|cells-menu cells-menu|"
    );
}

#[test]
fn a_button_shows_that_the_pointer_is_over_it() {
    let (mut form, _) = ribbon(Arc::new(StubShaper));
    assert_eq!(call_text(&mut form, "Pointer", vec![]), "True True False");
    assert_eq!(call_text(&mut form, "Widths", vec![]), "True True");
}

#[test]
fn a_number_box_takes_steps_and_typed_text() {
    let (mut form, _) = ribbon(Arc::new(StubShaper));
    assert_eq!(
        call_text(&mut form, "Numbers", vec![]),
        "0.5 1 0.5|Paste|0.5 cm|1 1.5 2|1.25 enter 0.75 enter 2 enter enter|2 cm|esc|2 cm|1||0.5|"
    );
}

/// A font whose lines are as high as those of Segoe UI.
#[derive(Debug)]
struct HighLines;

impl TextShaper for HighLines {
    fn shape(&self, key: &TextKey, text: &str) -> TextRun {
        let mut run = StubShaper.shape(key, text);
        let em = key.size_milli_pt as f32 / 1000.0;
        (run.metrics.ascent, run.metrics.descent) = (em * 1.079, em * 0.251);
        run
    }
}

#[test]
fn both_lines_of_a_large_button_stand_whole_in_it() {
    let (mut form, surface) = ribbon(Arc::new(HighLines));
    call_text(&mut form, "MakeLow", vec![]);
    let scene = surface.snapshot().unwrap().scene.unwrap();
    let words = |prim: &Prim| match prim {
        Prim::DrawText { run, rect, .. } => Some((scene.text_run(*run)?.source.to_string(), *rect)),
        _ => None,
    };
    let button = scene
        .nodes
        .iter()
        .find(|node| {
            node.prims
                .iter()
                .filter_map(words)
                .any(|(text, _)| text == "Formatting")
        })
        .unwrap();
    let room = button.clip.unwrap();
    assert_eq!(room.h, 54.0);
    let lines: Vec<_> = button.prims.iter().filter_map(words).collect();
    assert_eq!(lines.len(), 2);
    // A page may draw a line a pixel lower, which is 0.75 points.
    for (text, line) in &lines {
        assert!(
            line.y >= room.y + 24.0 && line.y + line.h + 0.75 <= room.y + room.h,
            "{text}: {line:?} in {room:?}"
        );
    }
    assert!(lines[1].1.y >= lines[0].1.y + lines[0].1.h - 0.01);
}

/// Pictures to look at: `CALCFORMS_PICTURES=<folder> cargo test --test ribbon_controls`.
#[test]
fn pictures_of_the_ribbon() {
    let Some(folder) = std::env::var_os("CALCFORMS_PICTURES") else {
        return;
    };
    let Ok(font) = calcforms_pal_win::load_ui_font() else {
        return;
    };
    let id = calcforms_pal::scene::FontId(1);
    let shaper = calcforms_pal_win::AbGlyphShaper::new(id, font.clone());
    let (mut form, surface) = ribbon(Arc::new(shaper));
    let mut fonts = calcforms_pal_win::FontTable::new();
    fonts.add(id, font);
    call_text(&mut form, "ShowStates", vec![]);
    for look in ["classic", "flat"] {
        let scene = surface.snapshot().unwrap().scene.unwrap();
        let path = std::path::Path::new(&folder).join(format!("ribbon-{look}.png"));
        calcforms_pal_win::render_scene_to_png(&scene, 1248, 440, &fonts, &path).unwrap();
        call_text(&mut form, "UseFlat", vec![]);
    }
}
