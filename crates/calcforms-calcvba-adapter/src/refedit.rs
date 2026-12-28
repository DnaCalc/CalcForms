//! `RefEdit`: Excel's control for a reference (`vba/refedit`), for its UserForms and for an application's own windows.
//! A project that uses it refers to MSForms first and then to this library.

use calcvba_symbol::manifest::{ModuleUnit, ProjectReference, ReferencedProjectManifest};

pub use crate::library::refedit_project as project;

/// The library compiled when this crate was built. It goes after
/// [`library_image`](crate::office::library_image), which it needs.
pub fn image() -> &'static [u8] {
    include_bytes!(concat!(env!("OUT_DIR"), "/refedit.image"))
}

/// What a project compiled against [`image`] needs to see of it.
pub fn declarations() -> ReferencedProjectManifest {
    crate::office::without_code(
        project(),
        include_str!(concat!(env!("OUT_DIR"), "/refedit.txt")),
    )
}

/// Lets the code of a project that refers to the library put its control on a form by class string. `modules` hold the
/// [support modules](crate::office::support_modules) of its forms.
pub fn let_code_add(modules: &mut [ModuleUnit]) {
    for module in modules {
        if module.module_name == "CalcFormsWorkbookLifetime" {
            module.source = module.source.replace(
                "' CalcFormsHostOtherControls",
                "Dim Known As New MSForms.OxReducer: Known.KnowControls New RefEdit.RefEditMaker",
            );
        }
    }
}

/// The entry for the library among a project's references.
pub fn reference() -> ProjectReference {
    crate::library::reference("RefEdit")
}
