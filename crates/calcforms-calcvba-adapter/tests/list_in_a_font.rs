//! A list box takes the font of the form or frame that it comes on, before it stands there.
mod common;
use common::{call_text, runtime_for};

const HARNESS: &str = r#"Option Explicit
Private F As UserForm
Private Sub CalcFormsHostBuild()
    Set F = New UserForm
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Public Function Made() As String
    Dim Box As Frame, One As ListBox, Two As ListBox
    F.Font.Name = "Tahoma"
    F.Font.Size = 9.75
    Set One = F.Controls.Add("Forms.ListBox.1", "One")
    Set Box = F.Controls.Add("Forms.Frame.1", "Box")
    Set Two = Box.Controls.Add("Forms.ListBox.1", "Two")
    Two.AddItem "a"
    Made = One.Font.Name & " " & CLng(One.Font.Size * 100) & "|" & Two.Font.Name & " " & CLng(Two.Font.Size * 100) & " " & Two.ListCount
End Function
"#;

#[test]
fn a_list_box_takes_the_font_of_its_container() {
    let mut runtime = runtime_for(HARNESS.to_string(), "ListFontProbe");
    assert_eq!(
        call_text(&mut runtime, "Made", vec![]),
        "Tahoma 975|Tahoma 975 1"
    );
}
