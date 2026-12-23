//! The library that the build compiled is the one that its sources give.

use calcforms_calcvba_adapter::office::{
    library_as_reference, library_declarations, library_image, library_project, library_reference,
};
use calcvba_host::{portability::Mode, Module};
use calcvba_symbol::{manifest, CatalogTypeLibResolver};

#[test]
fn a_project_compiles_the_same_against_the_compiled_library() {
    let library = library_project();
    let mut project = library.clone();
    project.project_name = "Dialogs".into();
    project.modules = vec![manifest::ModuleUnit {
        module_name: "Dialog".into(),
        module_kind: manifest::ModuleKind::Class,
        attributes: manifest::ModuleAttributes::named("Dialog"),
        source: "Private WithEvents Ok As MSForms.CommandButton
Private WithEvents Names As MSForms.ListBox
Public Function Build() As MSForms.UserForm
    Set Build = New MSForms.UserForm
    Set Ok = Build.Controls.Add(\"Forms.CommandButton.1\", \"Ok\")
    Set Names = Build.Controls.Add(\"Forms.ListBox.1\", \"Names\")
    Names.ListStyle = fmListStyleOption
End Function
Private Sub Ok_Click()
    Names.AddItem Ok.Caption
End Sub
Private Sub Names_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    KeyAscii = 0
End Sub
"
        .into(),
    }];
    project.references = vec![library_reference()];
    let resolver = &CatalogTypeLibResolver;
    project.reference_projects = vec![library_as_reference(&library)];
    let from_sources = Module::load_project_graph_with_portability(
        &[library, project.clone()],
        resolver,
        Mode::WindowsFaithful,
    )
    .unwrap();
    project.reference_projects = vec![library_declarations()];
    let compiled = Module::load_project_with_compiled_references(
        &project,
        &[library_image()],
        resolver,
        Mode::WindowsFaithful,
    )
    .unwrap();
    assert!(from_sources.to_image().unwrap() == compiled.to_image().unwrap());
}
