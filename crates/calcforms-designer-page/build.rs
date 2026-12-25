//! The build follows DNA Calc apps/dna-forms. Only this fixed VBA library is compiled.
use calcforms_calcvba_adapter::{extra, office};
use calcvba_host::{portability::Mode, Module};
use calcvba_symbol::manifest as m;
fn main() {
    println!("cargo:rerun-if-changed=../../vba/designer");
    let project = m::SymbolProjectManifest {
        project_name: "FormsDesigner".into(),
        project_kind: m::ProjectKind::Library,
        modules: vec![
            m::ModuleUnit {
                module_name: "Host".into(),
                module_kind: m::ModuleKind::Procedural,
                attributes: m::ModuleAttributes::named("Host"),
                source: include_str!("../../vba/designer/Host.bas").into(),
            },
            m::ModuleUnit {
                module_name: "Designer".into(),
                module_kind: m::ModuleKind::Procedural,
                attributes: m::ModuleAttributes::named("Designer"),
                source: include_str!("../../vba/designer/Designer.bas").into(),
            },
            m::ModuleUnit {
                module_name: "PropertyGrid".into(),
                module_kind: m::ModuleKind::Class,
                attributes: m::ModuleAttributes::named("PropertyGrid"),
                source: include_str!("../../vba/designer/PropertyGrid.cls").into(),
            },
        ],
        references: vec![office::library_reference(), extra::reference()],
        reference_projects: vec![office::library_declarations(), extra::declarations()],
        conditional_constants: Default::default(),
        conditional_compilation_target: Default::default(),
        codepage: None,
    };
    let image = Module::load_project_with_compiled_references(
        &project,
        &[office::library_image(), extra::image()],
        &calcvba_symbol::CatalogTypeLibResolver,
        Mode::WindowsFaithful,
    )
    .and_then(|m| m.to_image())
    .expect("compile the designer library");
    std::fs::write(
        std::path::PathBuf::from(std::env::var_os("OUT_DIR").unwrap()).join("designer.image"),
        image,
    )
    .unwrap();
}
