//! Embedded VBA library sources. Keep in the same roster as CalcForms.basproj. `build.rs` reads
//! this file too, to compile the library.

use calcvba_symbol::manifest::{
    ModuleAttributes, ModuleKind, ModuleUnit, ProjectKind, ProjectReference,
    ReferencedProjectManifest, SymbolProjectManifest,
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
            "IOxControlMaker",
            Class,
            include_str!("../../../vba/calcforms/IOxControlMaker.cls"),
        ),
        (
            "IOxDropDown",
            Class,
            include_str!("../../../vba/calcforms/IOxDropDown.cls"),
        ),
        (
            "IOxRepeat",
            Class,
            include_str!("../../../vba/calcforms/IOxRepeat.cls"),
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
                // Excel meets a control as a COM object, so `"x" & C` over a control in a
                // Variant reads its value; over a VBA class it would drop the operation.
                module.attributes.com_class = true;
                module.attributes.vb_creatable = matches!(
                    module.module_name.as_str(),
                    "UserForm"
                        | "OxReducer"
                        | "OxPicture"
                        | "OxScroller"
                        | "OxControlCore"
                        | "ReturnInteger"
                        | "ReturnBoolean"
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

/// The controls that MSForms doesn't have, as a project that refers to [`project`].
pub fn extra_project() -> SymbolProjectManifest {
    let modules = [
        (
            "OxPaletteView",
            include_str!("../../../vba/extra/OxPaletteView.cls"),
        ),
        (
            "ColorPalette",
            include_str!("../../../vba/extra/ColorPalette.cls"),
        ),
        (
            "RibbonButton",
            include_str!("../../../vba/extra/RibbonButton.cls"),
        ),
        (
            "RibbonGroup",
            include_str!("../../../vba/extra/RibbonGroup.cls"),
        ),
        ("MenuList", include_str!("../../../vba/extra/MenuList.cls")),
        ("Gallery", include_str!("../../../vba/extra/Gallery.cls")),
        (
            "SheetTabs",
            include_str!("../../../vba/extra/SheetTabs.cls"),
        ),
        ("Slider", include_str!("../../../vba/extra/Slider.cls")),
        ("TreeList", include_str!("../../../vba/extra/TreeList.cls")),
        ("SpinEdit", include_str!("../../../vba/extra/SpinEdit.cls")),
        ("ExPaint", include_str!("../../../vba/extra/ExPaint.bas")),
    ]
    .into_iter()
    .map(|(name, source)| {
        let mut attributes = ModuleAttributes::named(name);
        attributes.vb_exposed = true;
        attributes.vb_creatable = true;
        attributes.com_class = name != "ExPaint";
        ModuleUnit {
            module_name: name.into(),
            module_kind: if name == "ExPaint" {
                ModuleKind::Procedural
            } else {
                ModuleKind::Class
            },
            attributes,
            source: source.into(),
        }
    })
    .collect();
    SymbolProjectManifest {
        project_name: "CalcFormsExtra".into(),
        modules,
        references: vec![reference("MSForms")],
        reference_projects: vec![as_reference(&project())],
        ..project()
    }
}

/// Excel's RefEdit control, as the project of that name that a workbook refers to. It refers to [`project`].
pub fn refedit_project() -> SymbolProjectManifest {
    let class = |name: &str, source: &str| {
        let mut attributes = ModuleAttributes::named(name);
        attributes.vb_exposed = true;
        attributes.vb_creatable = true;
        attributes.com_class = true;
        ModuleUnit {
            module_name: name.into(),
            module_kind: ModuleKind::Class,
            attributes,
            source: source.into(),
        }
    };
    SymbolProjectManifest {
        project_name: "RefEdit".into(),
        modules: vec![
            class("RefEdit", include_str!("../../../vba/refedit/RefEdit.cls")),
            class(
                "RefEditMaker",
                include_str!("../../../vba/refedit/RefEditMaker.cls"),
            ),
        ],
        references: vec![reference("MSForms")],
        reference_projects: vec![as_reference(&project())],
        ..project()
    }
}

/// The entry for the library `name` among a project's references.
pub fn reference(name: &str) -> ProjectReference {
    ProjectReference::Project {
        referenced_project_name: name.into(),
    }
}

/// `library` as the project that refers to it needs to see it.
pub fn as_reference(library: &SymbolProjectManifest) -> ReferencedProjectManifest {
    ReferencedProjectManifest {
        project_name: library.project_name.clone(),
        project_kind: library.project_kind,
        modules: library.modules.clone(),
        conditional_constants: Default::default(),
        conditional_compilation_target: None,
    }
}
