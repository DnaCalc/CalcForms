//! Embedded VBA library sources. Keep in the same roster as CalcForms.basproj. `build.rs` reads
//! this file too, to compile the library.

use calcvba_symbol::manifest::{
    ModuleAttributes, ModuleKind, ModuleUnit, ProjectKind, SymbolProjectManifest,
};

pub(crate) fn modules() -> Vec<ModuleUnit> {
    use ModuleKind::{Class, Procedural};
    [
        (
            "CalcFormsModel",
            Procedural,
            include_str!("../../../vba/calcforms/CalcFormsModel.bas"),
        ),
        (
            "IOxControl",
            Class,
            include_str!("../../../vba/calcforms/IOxControl.cls"),
        ),
        (
            "IOxControlHost",
            Class,
            include_str!("../../../vba/calcforms/IOxControlHost.cls"),
        ),
        (
            "IOxControlContainer",
            Class,
            include_str!("../../../vba/calcforms/IOxControlContainer.cls"),
        ),
        (
            "OxControlCore",
            Class,
            include_str!("../../../vba/calcforms/OxControlCore.cls"),
        ),
        (
            "Controls",
            Class,
            include_str!("../../../vba/calcforms/Controls.cls"),
        ),
        (
            "ReturnInteger",
            Class,
            include_str!("../../../vba/calcforms/ReturnInteger.cls"),
        ),
        (
            "ReturnBoolean",
            Class,
            include_str!("../../../vba/calcforms/ReturnBoolean.cls"),
        ),
        (
            "Font",
            Class,
            include_str!("../../../vba/calcforms/Font.cls"),
        ),
        (
            "Label",
            Class,
            include_str!("../../../vba/calcforms/Label.cls"),
        ),
        (
            "OxTextService",
            Class,
            include_str!("../../../vba/calcforms/OxTextService.cls"),
        ),
        (
            "OxListRows",
            Class,
            include_str!("../../../vba/calcforms/OxListRows.cls"),
        ),
        (
            "ReturnSingle",
            Class,
            include_str!("../../../vba/calcforms/ReturnSingle.cls"),
        ),
        (
            "OxScroller",
            Class,
            include_str!("../../../vba/calcforms/OxScroller.cls"),
        ),
        (
            "OxListView",
            Class,
            include_str!("../../../vba/calcforms/OxListView.cls"),
        ),
        (
            "OxPicture",
            Class,
            include_str!("../../../vba/calcforms/OxPicture.cls"),
        ),
        (
            "IOxCellBound",
            Class,
            include_str!("../../../vba/calcforms/IOxCellBound.cls"),
        ),
        (
            "TextBox",
            Class,
            include_str!("../../../vba/calcforms/TextBox.cls"),
        ),
        (
            "CommandButton",
            Class,
            include_str!("../../../vba/calcforms/CommandButton.cls"),
        ),
        (
            "CheckBox",
            Class,
            include_str!("../../../vba/calcforms/CheckBox.cls"),
        ),
        (
            "ListBox",
            Class,
            include_str!("../../../vba/calcforms/ListBox.cls"),
        ),
        (
            "ComboBox",
            Class,
            include_str!("../../../vba/calcforms/ComboBox.cls"),
        ),
        (
            "Frame",
            Class,
            include_str!("../../../vba/calcforms/Frame.cls"),
        ),
        (
            "Image",
            Class,
            include_str!("../../../vba/calcforms/Image.cls"),
        ),
        (
            "MultiPage",
            Class,
            include_str!("../../../vba/calcforms/MultiPage.cls"),
        ),
        (
            "Page",
            Class,
            include_str!("../../../vba/calcforms/Page.cls"),
        ),
        (
            "Pages",
            Class,
            include_str!("../../../vba/calcforms/Pages.cls"),
        ),
        (
            "SpinButton",
            Class,
            include_str!("../../../vba/calcforms/SpinButton.cls"),
        ),
        (
            "ScrollBar",
            Class,
            include_str!("../../../vba/calcforms/ScrollBar.cls"),
        ),
        ("Tab", Class, include_str!("../../../vba/calcforms/Tab.cls")),
        (
            "Tabs",
            Class,
            include_str!("../../../vba/calcforms/Tabs.cls"),
        ),
        (
            "TabStrip",
            Class,
            include_str!("../../../vba/calcforms/TabStrip.cls"),
        ),
        (
            "ToggleButton",
            Class,
            include_str!("../../../vba/calcforms/ToggleButton.cls"),
        ),
        (
            "OptionButton",
            Class,
            include_str!("../../../vba/calcforms/OptionButton.cls"),
        ),
        (
            "UserForm",
            Class,
            include_str!("../../../vba/calcforms/UserForm.cls"),
        ),
        (
            "OxAccessibilityService",
            Class,
            include_str!("../../../vba/calcforms/OxAccessibilityService.cls"),
        ),
        (
            "OxFrmMaterializer",
            Class,
            include_str!("../../../vba/calcforms/OxFrmMaterializer.cls"),
        ),
        (
            "OxInteractionManager",
            Class,
            include_str!("../../../vba/calcforms/OxInteractionManager.cls"),
        ),
        (
            "OxReducer",
            Class,
            include_str!("../../../vba/calcforms/OxReducer.cls"),
        ),
        (
            "OxTheme",
            Procedural,
            include_str!("../../../vba/calcforms/OxTheme.bas"),
        ),
        (
            "OxFlatLook",
            Procedural,
            include_str!("../../../vba/calcforms/OxFlatLook.bas"),
        ),
        (
            "OxControlPaint",
            Procedural,
            include_str!("../../../vba/calcforms/OxControlPaint.bas"),
        ),
        (
            "OxSceneBuilder",
            Class,
            include_str!("../../../vba/calcforms/OxSceneBuilder.cls"),
        ),
        (
            "CalcForms",
            Procedural,
            include_str!("../../../vba/calcforms/CalcForms.bas"),
        ),
        (
            "CalcFormsSmokeForm",
            Class,
            include_str!("../../../vba/calcforms/CalcFormsSmokeForm.cls"),
        ),
    ]
    .into_iter()
    .map(|(name, module_kind, source)| ModuleUnit {
        module_name: name.into(),
        module_kind,
        attributes: ModuleAttributes::named(name),
        source: source.into(),
    })
    .collect()
}

/// The MSForms library as a project: compile it before the project whose forms use it.
pub fn project() -> SymbolProjectManifest {
    let modules = modules()
        .into_iter()
        .map(|mut module| {
            // The referenced library exposes its current class surface to the
            // form source provider. W010 still owns narrowing its public API.
            if module.module_kind == ModuleKind::Class {
                module.attributes.vb_exposed = true;
                module.attributes.vb_creatable = matches!(
                    module.module_name.as_str(),
                    "UserForm" | "OxReducer" | "OxPicture"
                );
            }
            module
        })
        .collect();
    SymbolProjectManifest {
        project_name: "MSForms".into(),
        project_kind: ProjectKind::Library,
        modules,
        references: vec![],
        reference_projects: vec![],
        conditional_constants: Default::default(),
        conditional_compilation_target: Default::default(),
        codepage: None,
    }
}
