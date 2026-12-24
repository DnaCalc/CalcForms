//! A list box with several choices: what Ctrl does with the mouse and with the keys, and which rows look chosen.
mod common;
use calcforms_pal::scene::{Paint, Prim, StubShaper};
use calcvba_runtime::Variant;
use common::{call_text, runtime_with};
use std::sync::Arc;

const FORM: &str = r#"Option Explicit
Private F As UserForm
Private R As OxReducer
Private WithEvents Rows As ListBox
Private Changes As Long

Private Sub Rows_Change()
    Changes = Changes + 1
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
    Set R = New OxReducer
    R.Init F
    Set Rows = New ListBox
    Rows.Width = 100
    Rows.Height = 90
    Rows.AddItem "Red"
    Rows.AddItem "Green"
    Rows.AddItem "Blue"
    F.Controls.AddControl Rows, "Rows"
    Ignored = R.Dispatch("show", 0, 0, 0, 0)
End Sub
Public Function Kind(ByVal MultiSelect As Long) As String
    Rows.MultiSelect = MultiSelect
    F.Render 96, 96
    Kind = Chosen()
End Function
Public Function Chosen() As String
    Dim I As Long
    For I = 0 To Rows.ListCount - 1
        If Rows.Selected(I) Then Chosen = Chosen & I & " "
    Next I
    Chosen = Chosen & "at " & Rows.ListIndex & ", changes " & Changes
End Function
Public Function Press(ByVal Row As Long, ByVal Shift As Long) As String
    Dim Ignored As String
    Ignored = R.Dispatch("mousedown", 20, 6 + Row * 10, 1, Shift)
    Ignored = R.Dispatch("mouseup", 20, 6 + Row * 10, 1, Shift)
    F.Render 96, 96
    Press = Chosen()
End Function
Public Function Key(ByVal Code As Long, ByVal Shift As Long) As String
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Code, Shift)
    Ignored = R.DispatchKey("keyup", Code, Shift)
    F.Render 96, 96
    Key = Chosen()
End Function
Public Function Band() As String
    Band = CStr(OxThemeSelectionBackColor())
End Function
"#;

#[test]
fn ctrl_and_a_click_chooses_a_row_or_gives_it_up() {
    let (mut form, surface) = runtime_with(vec![], FORM.into(), "Choices", Arc::new(StubShaper));
    let band: u32 = call_text(&mut form, "Band", vec![]).parse().unwrap();
    // Rows drawn as chosen.
    let drawn = || {
        let scene = surface.snapshot().unwrap().scene.unwrap();
        let prims = scene.nodes.iter().flat_map(|node| &node.prims);
        prims
            .filter(|prim| match prim {
                Prim::FillRect {
                    paint: Paint::Solid(c),
                    ..
                } => u32::from(c.red) << 16 | u32::from(c.green) << 8 | u32::from(c.blue) == band,
                _ => false,
            })
            .count()
    };
    let mut ask = |member: &str, a: i32, b: i32| {
        let args = [a, b].map(Variant::from_i32);
        let args = args[..if member == "Kind" { 1 } else { 2 }].to_vec();
        call_text(&mut form, member, args)
    };
    const CTRL: i32 = 2;
    const DOWN: i32 = 40;
    ask("Kind", 2, 0);
    assert_eq!(drawn(), 0, "nothing is chosen yet");

    assert_eq!(ask("Press", 0, 0), "0 at 0, changes 1");
    assert_eq!(ask("Press", 2, CTRL), "0 2 at 2, changes 2");
    assert_eq!(drawn(), 2);
    assert_eq!(ask("Press", 0, CTRL), "2 at 0, changes 3");
    assert_eq!(ask("Press", 2, CTRL), "at 2, changes 4");
    assert_eq!(drawn(), 0, "the last one was given up");

    // With a key, Ctrl only moves the focus.
    assert_eq!(ask("Press", 0, 0), "0 at 0, changes 5");
    assert_eq!(ask("Key", DOWN, CTRL), "0 at 1, changes 5");
    assert_eq!(drawn(), 1);
}
