//! The designer's grid is usable as an ordinary VBA class on a different form.
mod common;
use calcvba_symbol::manifest::{ModuleAttributes, ModuleKind, ModuleUnit};
use std::sync::Arc;
#[test]
fn keyboard_folding_and_scrolling_without_the_editor() {
    let grid = ModuleUnit {
        module_name: "PropertyGrid".into(),
        module_kind: ModuleKind::Class,
        attributes: ModuleAttributes::named("PropertyGrid"),
        source: include_str!("../../../vba/designer/PropertyGrid.cls").into(),
    };
    let code = r#"Option Explicit
Private F As UserForm
Private G As PropertyGrid

Private Sub CalcFormsHostBuild()
    Dim I As Long
    Set F = New UserForm
    Set G = New PropertyGrid
    F.Controls.AddControl G, "Fields"
    G.Width = 190
    G.Height = 93.75
    G.AddRow "Appearance", "", "heading"
    G.AddRow "Title", "Original", "text"
    G.AddRow "Position", "Left", "list"
    G.AddRow "Tint", "Blue", "color"
    G.AddRow "Picture", "Icon", "dialog"
    G.AddRow "Data", "", "heading"
    For I = 1 To 200
        G.AddRow "Item" & CStr(I), CStr(I), "text"
    Next I
    G.Refresh
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Public Function Exercise() As String
    Dim S As String, I As Long, K As String
    G.Navigate 36
    For I = 0 To 4
        S = S & G.CurrentEditor & " "
        G.Navigate 40
    Next I
    G.Navigate 36
    K = G.Pick(1)
    S = S & K & " " & G.RowCount & " "
    G.Navigate 13
    G.Navigate 35
    S = S & G.CurrentKey & " " & G.FirstRow & " "
    F.Render 96, 96
    G.Navigate 33
    S = S & G.CurrentKey & " "
    G.EditValue "Title", "Draft"
    Exercise = S & G.Draft & " " & G.FirstRow
    F.Render 96, 96
End Function"#;
    let (mut runtime, _) = common::runtime_with(
        vec![grid],
        code.into(),
        "GridExample",
        Arc::new(calcforms_pal::scene::StubShaper),
    );
    assert_eq!(
        common::call_text(&mut runtime, "Exercise", vec![]),
        "heading text list color dialog Appearance 202 Item200 201 Item195 Draft 1"
    );
}
