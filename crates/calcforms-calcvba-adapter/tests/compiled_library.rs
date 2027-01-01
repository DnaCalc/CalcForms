//! The library that the build compiled is the one that its sources give.

use calcforms_calcvba_adapter::office::{
    library_as_reference, library_declarations, library_image, library_project, library_reference,
};
use calcforms_calcvba_adapter::surface::{register_surface, SurfaceFactory};
use calcforms_calcvba_adapter::{extra, StubShaper};
use calcvba_com::PortableComProjection;
use calcvba_hal::adapters::builder::HostBuilder;
use calcvba_hal::model::{HalProfileId, HostPolicy};
use calcvba_host::{portability::Mode, Module};
use calcvba_symbol::{manifest, CatalogTypeLibResolver};
use std::sync::Arc;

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

#[test]
fn a_form_takes_a_control_of_the_library_beside_it() {
    let mut project = library_project();
    project.project_name = "Dialogs".into();
    project.modules = vec![manifest::ModuleUnit {
        module_name: "Dialog".into(),
        module_kind: manifest::ModuleKind::Class,
        attributes: manifest::ModuleAttributes::named("Dialog"),
        source: "Private WithEvents Fill As CalcFormsExtra.ColorPalette
Private Chosen As Long
Public Function Build() As MSForms.UserForm
    Set Build = New MSForms.UserForm
    Set Fill = New CalcFormsExtra.ColorPalette
    Fill.Colors = \"Standard\" & vbTab & \"C00000 Dark Red\"
    Fill.NoColorCaption = \"No Color\"
    Build.Controls.AddControl Fill, \"Fill\"
    Fill.Value = exPaletteNoColor
End Function
Private Sub Fill_Change()
    Chosen = Fill.Value
End Sub
Public Function Choice() As Long
    Choice = Chosen
End Function
"
        .into(),
    }];
    let mut start = project.modules[0].clone();
    start.module_name = "Start".into();
    start.module_kind = manifest::ModuleKind::Procedural;
    start.attributes = manifest::ModuleAttributes::named("Start");
    start.source = "Public Function Run() As Long
    Dim D As Dialog, F As MSForms.UserForm
    Set D = New Dialog
    Set F = D.Build()
    Run = D.Choice * 10 + F.Controls.Count
End Function
"
    .into();
    project.modules.push(start);
    project.references = vec![library_reference(), extra::reference()];
    project.reference_projects = vec![library_declarations(), extra::declarations()];
    let session = Module::load_project_with_compiled_references(
        &project,
        &[library_image(), extra::image()],
        &CatalogTypeLibResolver,
        Mode::WindowsFaithful,
    )
    .unwrap()
    .into_session(calcvba_host::Backend::Interpreter)
    .unwrap();
    let run = session.procedures().find(|p| p.name == "Run").unwrap();
    let run = session.bind_procedure(run).unwrap();
    let value = session.call_bound(&run, &[], u64::MAX).unwrap();
    assert_eq!(value, calcvba_runtime::Variant::from_i32(-29));
}

/// An application takes both libraries compiled, so each of the extra controls draws from there.
#[test]
fn every_extra_control_draws_from_the_compiled_libraries() {
    let mut project = library_project();
    project.project_name = "Dialogs".into();
    project.modules = vec![manifest::ModuleUnit {
        module_name: "Start".into(),
        module_kind: manifest::ModuleKind::Procedural,
        attributes: manifest::ModuleAttributes::named("Start"),
        source: "Public Function Run() As Long
    Dim F As MSForms.UserForm
    Dim Fill As New CalcFormsExtra.ColorPalette, Bold As New CalcFormsExtra.RibbonButton
    Dim Font As New CalcFormsExtra.RibbonGroup, Size As New CalcFormsExtra.SpinEdit
    Dim Rows As New CalcFormsExtra.MenuList, I As Long
    Set F = New MSForms.UserForm
    F.Width = 300
    F.Height = 300
    F.Controls.AddControl Fill, \"Fill\"
    F.Controls.AddControl Font, \"Font\"
    F.Controls.AddControl Bold, \"Bold\"
    Size.Join F.Controls.Add(\"Forms.TextBox.1\", \"Box\"), F.Controls.Add(\"Forms.SpinButton.1\", \"Spin\")
    Size.SetRange 0, 22, 0.5
    For I = 1 To 12
        Rows.AddRow \"row\" & I, \"Row &\" & I, \"Ctrl+\" & I
    Next I
    Rows.AddLine
    Rows.RowChecked(1) = True
    Rows.HasSubmenu(2) = True
    F.Controls.AddControl Rows, \"Rows\"
    Rows.Width = 100
    Rows.Height = 60
    Dim Styles As New CalcFormsExtra.Gallery, Sheets As New CalcFormsExtra.TreeList
    Styles.AddHeading \"Light\"
    Styles.Captions = exCaptionBelow
    For I = 1 To 30
        Styles.AddItem \"style\" & I, \"Style \" & I
        Sheets.AddItem \"Sheet \" & I, (I + 1) Mod 2, \"A1\"
    Next I
    Styles.Current = 3
    Dim Tabs As New CalcFormsExtra.SheetTabs, Zoom As New CalcFormsExtra.Slider
    Tabs.AddTab \"a\", \"Sheet1\", &HFF
    Tabs.AddTab \"b\", \"Sheet2\"
    Tabs.AddMark 1, \"1\", &HFF00
    Tabs.Active = 0
    Tabs.InView = 1
    F.Controls.AddControl Tabs, \"Tabs\"
    Zoom.SetRange 10, 400
    Zoom.Middle = 100
    Zoom.Value = 120
    F.Controls.AddControl Zoom, \"Zoom\"
    Sheets.CheckBoxes = True
    Sheets.Checked(2) = Null
    Sheets.Expanded(4) = False
    F.Controls.AddControl Styles, \"Styles\"
    Styles.Width = Styles.BestWidth + Styles.BarWidth
    Styles.Height = 90
    F.Controls.AddControl Sheets, \"Sheets\"
    Sheets.Width = 120
    Sheets.Height = 90
    F.Render 96, 96
    Rows.Height = Rows.BestHeight
    F.Render 96, 96
    Run = F.Controls.Count
End Function
"
        .into(),
    }];
    project.references = vec![library_reference(), extra::reference()];
    project.reference_projects = vec![library_declarations(), extra::declarations()];
    let objects = Arc::new(PortableComProjection::new());
    register_surface(
        &objects,
        Arc::new(SurfaceFactory::with_shaper(Arc::new(StubShaper))),
    );
    let host = HostBuilder::new()
        .profile(if cfg!(windows) {
            HalProfileId::Windows
        } else if cfg!(target_os = "macos") {
            HalProfileId::MacOs
        } else {
            HalProfileId::Linux
        })
        .policy(HostPolicy::native())
        .portable_objects(objects)
        .build();
    let session = Module::load_project_with_compiled_references(
        &project,
        &[library_image(), extra::image()],
        &CatalogTypeLibResolver,
        Mode::WindowsFaithful,
    )
    .unwrap()
    .with_host(host)
    .into_session(calcvba_host::Backend::Interpreter)
    .unwrap();
    let run = session.procedures().find(|p| p.name == "Run").unwrap();
    let run = session.bind_procedure(run).unwrap();
    let value = session.call_bound(&run, &[], u64::MAX).unwrap();
    assert_eq!(value, calcvba_runtime::Variant::from_i32(10));
}
