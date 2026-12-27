//! Where a control's text stands and which letter of it is underlined.
mod common;
use calcforms_pal::scene::{Prim, StubShaper, TextAlign};
use common::runtime_with;
use std::sync::Arc;

const FORM: &str = r#"Option Explicit
Private F As UserForm

Private Sub CalcFormsHostBuild()
    Dim Go As CommandButton, Note As Label, Box As TextBox, Drop As ComboBox, X As IOxControl, Width As Variant, Name As Variant, Rows As ListBox
    Set F = New UserForm
    F.Width = 200
    F.Height = 200
    Set Go = F.Controls.Add("Forms.CommandButton.1", "First")
    Go.Width = 150
    Go.Caption = "Create Chart"
    Go.Accelerator = "t"
    Set Go = F.Controls.Add("Forms.CommandButton.1", "Marked")
    Go.Width = 150
    Go.Caption = "Create Charts"
    Go.Accelerator = "t"
    Set X = Go
    X.Core.AcceleratorAt = 12
    For Each Width In Array(40, 150)
        Set Go = F.Controls.Add("Forms.CommandButton.1", "Cut" & Width)
        Go.Width = Width
        Go.Caption = "Cut at " & Width & " points"
        Set X = Go
        X.Core.DialogText = True
    Next
    For Each Name In Array("Own", "Dialog")
        Set Note = F.Controls.Add("Forms.Label.1", Name & "Label")
        Note.WordWrap = False
        Note.Caption = Name & " label"
        Set X = Note
        X.Core.DialogText = (Name = "Dialog")
        Set Rows = F.Controls.Add("Forms.ListBox.1", Name & "List")
        Rows.IntegralHeight = False
        Rows.Width = 90
        Rows.Height = 60
        Rows.Font.Name = "Segoe UI"
        Rows.Font.Size = 8.25
        Set X = Rows
        X.Core.DialogText = (Name = "Dialog")
        Rows.AddItem Name & " first"
        Rows.AddItem Name & " second"
    Next
    Set Note = F.Controls.Add("Forms.Label.1", "Lines")
    Note.WordWrap = True
    Note.Width = 40
    Note.Height = 60
    Note.Caption = "two to test"
    Note.Accelerator = "t"
    Set X = Note
    X.Core.AcceleratorAt = 5
    Set Box = F.Controls.Add("Forms.TextBox.1", "Wide")
    Box.Text = "wide"
    Set Box = F.Controls.Add("Forms.TextBox.1", "Narrow")
    Box.Text = "narrow"
    Box.SelectionMargin = False
    Set Drop = F.Controls.Add("Forms.ComboBox.1", "Drop")
    Drop.Width = 90
    Drop.Text = "drop"
    Drop.SelectionMargin = False
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
"#;

#[test]
fn a_host_says_which_letter_is_underlined_and_where_texts_start() {
    let (_form, surface) = runtime_with(vec![], FORM.into(), "Texts", Arc::new(StubShaper));
    let scene = surface.scene().unwrap().unwrap();
    let texts: Vec<_> = scene
        .nodes
        .iter()
        .flat_map(|node| &node.prims)
        .filter_map(|prim| match prim {
            Prim::DrawText {
                run, rect, align, ..
            } => {
                let run = scene.text_run(*run)?;
                Some((
                    run.source.to_string(),
                    run.key.accelerator_index,
                    rect.x,
                    rect.y,
                    *align,
                ))
            }
            _ => None,
        })
        .collect();
    let of = |text: &str| {
        texts
            .iter()
            .find(|drawn| drawn.0 == text)
            .unwrap_or_else(|| panic!("{text}: {texts:?}"))
    };
    assert_eq!(of("Create Chart").1, Some(4));
    assert_eq!(of("Create Charts").1, Some(11));
    // Only one of the pieces of a caption with several lines has the letter.
    assert_eq!(
        (of("two").1, of("to").1, of("test").1),
        (None, Some(0), None)
    );
    assert_eq!(
        (of("wide").2 - of("narrow").2, of("drop").2 - of("narrow").2),
        (6.0, 0.0)
    );
    // Only a text too wide for its button leaves the middle.
    assert_eq!(
        (
            of("Cut at 40 points").4,
            of("Cut at 150 points").4,
            of("Create Chart").4
        ),
        (TextAlign::Left, TextAlign::Center, TextAlign::Center)
    );
    assert_eq!(of("Dialog label").3 - of("Own label").3, -1.5);
    // Rows of 14 and of 13 pixels.
    let row = |name: &str| {
        (of(&format!("{name} second")).3 - of(&format!("{name} first")).3) * 96.0 / 72.0
    };
    assert_eq!((row("Own").round(), row("Dialog").round()), (14.0, 13.0));
}
