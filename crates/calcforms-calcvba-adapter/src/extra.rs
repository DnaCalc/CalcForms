//! `CalcFormsExtra`: controls that MSForms doesn't have, for an application's own windows
//! (`vba/extra`). A project that uses them refers to MSForms first and then to this library.

use calcvba_symbol::manifest::{ProjectReference, ReferencedProjectManifest};

pub use crate::library::extra_project as project;

/// The library compiled when this crate was built. It goes after
/// [`library_image`](crate::office::library_image), which it needs.
pub fn image() -> &'static [u8] {
    include_bytes!(concat!(env!("OUT_DIR"), "/extra.image"))
}

/// What a project compiled against [`image`] needs to see of it.
pub fn declarations() -> ReferencedProjectManifest {
    crate::office::without_code(
        project(),
        include_str!(concat!(env!("OUT_DIR"), "/extra.txt")),
    )
}

/// The entry for the library among a project's references.
pub fn reference() -> ProjectReference {
    crate::library::reference("CalcFormsExtra")
}
