//! Office UserForm ingestion. Office containers and source extraction belong to
//! calcvba-office, and [`crate::designer`] decodes the saved controls. This module writes the VBA
//! that builds them. Behavior and rendering remain in the VBA library, including original handlers.
//!
//! Excel's RefEdit comes from the library of that name ([`crate::refedit`]). [`WorkbookForm::missing`] names the other
//! controls from outside MSForms.
//! [`WorkbookForm::omitted`] names the saved properties that have no effect yet.

use std::collections::HashSet;
#[cfg(feature = "files")]
use std::path::Path;

pub use crate::designer::{
    fit as picture_fit, names as saved_names, read as read_saved_form, ControlKind,
    PersistedControl, PersistedPage, SavedForm,
};

#[cfg(feature = "engine")]
use crate::{
    host_services::HostServices,
    runtime::OxRuntime,
    surface::{register_surface, SharedShaper, SurfaceFactory},
};
#[cfg(feature = "files")]
use calcvba_office::{ModuleKind, OfficeFile, ReadLimits};
use calcvba_symbol::manifest::{ModuleAttributes, ModuleUnit, SymbolProjectManifest};
#[cfg(feature = "engine")]
use std::sync::Arc;

type Result<T> = std::result::Result<T, String>;

/// The modules that the form's project gets from here.
const RESERVED: [&str; 4] = [
    "CalcFormsWorkbookHost",
    "CalcFormsWorkbookLifetime",
    "ICalcFormsLifecycle",
    "CalcFormsUserForms",
];

/// The faces that the present text renderers draw alike.
const FACES: [&str; 3] = ["Tahoma", "MS Sans Serif", "Microsoft Sans Serif"];

fn is_default_face(name: &str) -> bool {
    FACES.iter().any(|face| face.eq_ignore_ascii_case(name))
}

#[derive(Clone, Debug)]
pub struct WorkbookForm {
    pub name: String,
    pub caption: String,
    /// The client area, in MSForms points. The OS supplies the window frame.
    pub width: f64,
    pub height: f64,
    /// Where a window opens: 0 at Left and Top, 1 centred on its owner, 2 on the screen, 3 where the
    /// system puts it.
    pub start_up_position: i16,
    /// An `OLE_COLOR`; the button face when absent.
    pub back_color: Option<u32>,
    /// The picture file behind the controls.
    pub picture: Option<Vec<u8>>,
    /// The icon or cursor file that is the mouse pointer over the form where its MousePointer is 99.
    pub mouse_icon: Option<Vec<u8>>,
    /// How the form shows its picture, as [`PersistedControl::properties`].
    pub properties: Vec<(&'static str, String)>,
    /// In the designer's order. A Frame or MultiPage comes before the controls in it.
    pub controls: Vec<PersistedControl>,
    /// Controls that are neither MSForms' own nor RefEdit. The form opens without them, and its code finds their names
    /// as object variables that are Nothing.
    pub missing: Vec<String>,
    /// Saved properties of the form itself that the VBA library does not have yet.
    pub form_omitted: Vec<&'static str>,
    /// Whether the host gives the form's project Excel's `Application`, for the cells of `RowSource`
    /// and `ControlSource`. Without it a saved source is omitted, and setting one raises error 380.
    pub cells: bool,
    pub original_source: String,
    /// Self-contained standard modules from the same Office project.
    pub project_modules: Vec<ModuleUnit>,
}

impl WorkbookForm {
    /// An empty form that no file holds. Its caller adds the controls and the code.
    pub fn new(name: &str, width: f64, height: f64) -> Self {
        Self {
            name: name.into(),
            caption: name.into(),
            width,
            height,
            start_up_position: 1,
            back_color: None,
            picture: None,
            mouse_icon: None,
            properties: vec![],
            controls: vec![],
            missing: vec![],
            form_omitted: vec![],
            cells: false,
            original_source: String::new(),
            project_modules: vec![],
        }
    }

    /// The face to draw the whole form with. The current host registers one face per form.
    pub fn font_name(&self) -> &str {
        self.controls
            .iter()
            .filter(|control| control.kind.has_font())
            .map(|control| control.font_name.as_str())
            .find(|name| FACES.iter().any(|face| face.eq_ignore_ascii_case(name)))
            .unwrap_or(FACES[0])
    }

    /// The saved properties that this form is shown without, such as `Logo.Picture`.
    pub fn omitted(&self) -> Vec<String> {
        let mut omitted: Vec<_> = self
            .form_omitted
            .iter()
            .map(|property| format!("{}.{property}", self.name))
            .collect();
        let unread = |picture: &Option<Vec<u8>>| {
            picture
                .as_ref()
                .is_some_and(|file| !calcforms_pal::picture::Picture::is_known(file))
        };
        if unread(&self.picture) {
            omitted.push(format!("{}.Picture", self.name));
        }
        if unread(&self.mouse_icon) {
            omitted.push(format!("{}.MouseIcon", self.name));
        }
        for control in &self.controls {
            if unread(&control.picture) {
                omitted.push(format!("{}.Picture", control.name));
            }
            if unread(&control.mouse_icon) {
                omitted.push(format!("{}.MouseIcon", control.name));
            }
            omitted.extend(
                control
                    .omitted
                    .iter()
                    .copied()
                    .filter(|property| !(self.cells && property.ends_with("Source")))
                    .map(|property| format!("{}.{property}", control.name)),
            );
        }
        omitted
    }

    /// Compile the selected form with the embedded VBA library and initialize it
    /// on VM3. Window creation belongs to the host; the returned Scene can also
    /// be inspected and rendered without a desktop.
    #[cfg(feature = "engine")]
    pub fn runtime(
        &self,
        shaper: SharedShaper,
        host_services: HostServices,
    ) -> Result<(OxRuntime, Arc<SurfaceFactory>)> {
        self.runtime_with_entry(shaper, host_services, None)
    }

    /// Run an original, parameterless workbook entry before attaching its default form.
    #[cfg(feature = "engine")]
    pub fn runtime_with_entry(
        &self,
        shaper: SharedShaper,
        host_services: HostServices,
        entry: Option<&str>,
    ) -> Result<(OxRuntime, Arc<SurfaceFactory>)> {
        let programs = calcvba_bind::bind_projects(
            &self.projects(entry)?,
            &calcvba_symbol::CatalogTypeLibResolver,
        )
        .map_err(|error| format!("bind UserForm project: {error}"))?;
        let bundles = programs
            .iter()
            .map(calcvba_oxir::elaborate::elaborate)
            .collect::<std::result::Result<Vec<_>, _>>()
            .map_err(|error| format!("compile UserForm project: {error}"))?;
        let projection = Arc::new(calcvba_com::PortableComProjection::new());
        let surface = Arc::new(SurfaceFactory::with_shaper(shaper));
        register_surface(&projection, surface.clone());
        let profile = calcvba_engine::HostProfileProvider::new()
            .with_portable_com_projection(projection)
            .with_host_policy(calcvba_hal::model::HostPolicy::native());
        let engine = calcvba_engine::Engine::new(calcvba_engine::HostConfig::vm3())
            .with_host_profile_provider(profile);
        let mut session = engine
            .prepare_image_session(calcvba_oxir::OxImage::new(bundles))
            .map_err(|error| format!("prepare UserForm VM3: {error}"))?;
        let host = session
            .create_class_instance("CalcFormsWorkbookHost")
            .map_err(|error| format!("create workbook host: {}", error.message()))?;
        session
            .invoke_member_values(
                host.clone(),
                "Start",
                Some(calcvba_bundle::ProjectMemberKind::Method),
                vec![],
            )
            .map_err(|error| format!("workbook entry: {}", error.message()))?;
        let mut runtime = OxRuntime::attach_default(session, host, host_services)?
            .with_member_prefix("CalcFormsHost");
        runtime.render()?;
        Ok((runtime, surface))
    }

    /// Whether the form or the code has Excel's RefEdit, whose library its project then refers to.
    pub fn uses_refedit(&self) -> bool {
        let names_it = |source: &str| source.to_ascii_lowercase().contains("refedit");
        self.controls
            .iter()
            .any(|control| control.kind == ControlKind::RefEdit)
            || names_it(&self.original_source)
            || self
                .project_modules
                .iter()
                .any(|module| names_it(&module.source))
    }

    /// The libraries and the workbook's project with this form, ready to compile. `entry`
    /// is the procedure that the private class `CalcFormsWorkbookHost` runs.
    pub(crate) fn projects(&self, entry: Option<&str>) -> Result<Vec<SymbolProjectManifest>> {
        let library = library_project();
        if library
            .modules
            .iter()
            .any(|module| module.module_name.eq_ignore_ascii_case(&self.name))
        {
            return Err(format!(
                "form name {:?} collides with a library module",
                self.name
            ));
        }
        let mut modules = vec![self.module()?];
        if modules.iter().any(|module| {
            RESERVED
                .iter()
                .any(|reserved| module.module_name.eq_ignore_ascii_case(reserved))
        }) {
            return Err("workbook uses a reserved host module name".into());
        }
        for module in &self.project_modules {
            if RESERVED
                .iter()
                .any(|reserved| module.module_name.eq_ignore_ascii_case(reserved))
            {
                return Err("workbook uses a reserved host module name".into());
            }
            if modules
                .iter()
                .any(|m| m.module_name.eq_ignore_ascii_case(&module.module_name))
            {
                return Err(format!(
                    "workbook module name collision: {}",
                    module.module_name
                ));
            }
            modules.push(module.clone());
        }
        let entry = entry
            .map(|name| {
                if !name.split('.').all(valid_name) || name.split('.').count() > 2 {
                    return Err("invalid workbook entry procedure".to_string());
                }
                Ok(format!("    Call {name}\n"))
            })
            .transpose()?
            .unwrap_or_default();
        modules.push(ModuleUnit {
            module_name: "CalcFormsWorkbookHost".into(),
            module_kind: calcvba_symbol::manifest::ModuleKind::Class,
            attributes: ModuleAttributes::named("CalcFormsWorkbookHost"),
            source: format!("Option Explicit\nPrivate Sub Start()\n{entry}End Sub\nPrivate Function DefaultForm() As {}\n    Set DefaultForm = {}\nEnd Function\n", self.name, self.name),
        });
        modules.extend(support_modules([self.name.as_str()]));
        let mut libraries = vec![library];
        let mut references = vec![library_reference()];
        if self.uses_refedit() {
            crate::refedit::let_code_add(&mut modules);
            libraries.push(crate::refedit::project());
            references.push(crate::refedit::reference());
        }
        let manifest = SymbolProjectManifest {
            project_name: "CalcFormsWorkbook".into(),
            project_kind: calcvba_symbol::manifest::ProjectKind::Library,
            modules,
            references,
            reference_projects: libraries.iter().map(library_as_reference).collect(),
            conditional_constants: Default::default(),
            conditional_compilation_target: Default::default(),
            codepage: None,
        };
        libraries.push(manifest);
        Ok(libraries)
    }
    /// Compose host-owned private entrypoints and persisted control fields with
    /// the original form's declarations and procedure bodies. The VBA compiler
    /// binds the ordinary Name_Event handlers to the actual WithEvents controls.
    pub fn module(&self) -> Result<ModuleUnit> {
        self.module_and_generated_lines().map(|(module, _)| module)
    }

    /// [`Self::module`] and which of its lines, from 0, are not the original form's.
    pub fn module_and_generated_lines(&self) -> Result<(ModuleUnit, std::ops::Range<usize>)> {
        if self
            .original_source
            .to_ascii_lowercase()
            .contains("calcformshost")
        {
            return Err("form source uses the reserved CalcFormsHost member prefix".into());
        }
        if !valid_name(&self.name) {
            return Err(format!("invalid form name {:?}", self.name));
        }
        let source = self.original_source.replace("\r\n", "\n");
        let lines: Vec<_> = source
            .lines()
            .filter(|line| !line.trim_start().starts_with("Attribute VB_"))
            .collect();
        let procedure = lines
            .iter()
            .position(|line| procedure_name(line).is_some())
            .unwrap_or(lines.len());
        let declarations = lines[..procedure].join("\n");
        let procedures = lines[procedure..].join("\n");
        let mut members = String::from("Implements ICalcFormsLifecycle\n");
        let mut build = format!("    CalcFormsHostKnowControls\n    Set CalcFormsHostForm = New MSForms.UserForm\n    CalcFormsHostForm.Name = {}\n    CalcFormsHostForm.Caption = {}\n    CalcFormsHostForm.Width = {}\n    CalcFormsHostForm.Height = {}\n", literal(&self.name), literal(&self.caption), points(self.width)?, points(self.height)?);
        if let Some(color) = self.back_color {
            build.push_str(&format!(
                "    CalcFormsHostForm.BackColor = {}\n",
                color as i32
            ));
        }
        let picture = self.picture.as_deref().and_then(picture_state);
        let icon = self.mouse_icon.as_deref().and_then(icon_state);
        for (property, value) in picture.iter().chain(&icon).chain(&self.properties) {
            build.push_str(&format!("    CalcFormsHostForm.{property} = {value}\n"));
        }
        build.push_str(&format!(
            "    CalcFormsHostPlace = {}\n",
            self.start_up_position
        ));
        self.build_controls(&mut members, &mut build)?;
        build.push_str("    Set CalcFormsHostReducer = New MSForms.OxReducer\n    CalcFormsHostReducer.Init CalcFormsHostForm\n");
        let handled = |event: &str| {
            let handler = format!("UserForm_{event}");
            procedures
                .lines()
                .filter_map(procedure_name)
                .any(|name| name.eq_ignore_ascii_case(&handler))
        };
        // The form's own mouse and keyboard events go to the handlers that the form's code has.
        let mut form = String::from("Private WithEvents CalcFormsHostForm As MSForms.UserForm");
        const MOUSE: (&str, &str) = (
            "ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single",
            "Button, Shift, X, Y",
        );
        const KEY: (&str, &str) = (
            "ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer",
            "KeyCode, Shift",
        );
        for (event, (parameters, arguments)) in [
            ("Click", ("", "")),
            (
                "DblClick",
                ("ByVal Cancel As MSForms.ReturnBoolean", "Cancel"),
            ),
            ("MouseDown", MOUSE),
            ("MouseMove", MOUSE),
            ("MouseUp", MOUSE),
            ("KeyDown", KEY),
            (
                "KeyPress",
                ("ByVal KeyAscii As MSForms.ReturnInteger", "KeyAscii"),
            ),
            ("KeyUp", KEY),
            (
                "Scroll",
                (
                    "ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle",
                    "ActionX, ActionY, RequestDx, RequestDy, ActualDx, ActualDy",
                ),
            ),
        ] {
            if handled(event) {
                form.push_str(&format!(
                    "\nPrivate Sub CalcFormsHostForm_{event}({parameters})\n    UserForm_{event} {arguments}\nEnd Sub"
                ));
            }
        }
        let mut host = include_str!("../../../vba/calcforms/runtime/WorkbookFormHost.vba")
            .replace("Private CalcFormsHostForm As MSForms.UserForm", &form)
            .replace(
                "Private CalcFormsHostReducer As MSForms.OxReducer\n",
                &format!(
                    "Private CalcFormsHostReducer As MSForms.OxReducer\n{}",
                    if self.cells { CELLS } else { "" }
                ),
            );
        host.push_str(include_str!(
            "../../../vba/calcforms/runtime/WorkbookFormLifetime.vba"
        ));
        for (token, name) in [
            ("INITIALIZE", "Initialize"),
            ("ACTIVATE", "Activate"),
            ("DEACTIVATE", "Deactivate"),
            ("TERMINATE", "Terminate"),
            ("QUERY_CLOSE", "QueryClose"),
            ("RESIZE", "Resize"),
        ] {
            let handler = format!("UserForm_{name}");
            let call = if !handled(name) {
                String::new()
            } else if name == "QueryClose" {
                format!("    {handler} Cancel, CloseMode")
            } else {
                format!("    {handler}")
            };
            let call = match name {
                "Activate" => format!("    If CalcFormsHostActive Then Exit Sub\n    CalcFormsHostActive = True\n{call}"),
                "Deactivate" => format!("    If Not CalcFormsHostActive Then Exit Sub\n    CalcFormsHostActive = False\n{call}"),
                _ => call,
            };
            host = host.replace(&format!("%{token}%"), &call);
        }
        for control in &self.controls {
            hide_member(&mut host, &control.name);
            for page in &control.pages {
                hide_member(&mut host, &page.name);
            }
        }
        let input = self
            .controls
            .iter()
            .find(|control| control.kind == ControlKind::TextBox)
            .map(|control| format!("{}.Text", control.name))
            .unwrap_or_else(|| "\"\"".into());
        host = host
            .replace("%INPUT%", &input)
            .replace("%FORM_NAME%", &self.name)
            // Last, because the form's own texts can hold any of these words.
            .replace("%BUILD%", &build);
        let mut attributes = ModuleAttributes::named(&self.name);
        attributes.vb_predeclared_id = true;
        // CalcVBA currently persists FormModule items but does not emit their
        // classes. Designer fields and the VBA base implementation belong to
        // this source provider; procedure bodies remain application source.
        let first = procedure.max(1);
        let generated = format!("{members}\n{host}\n");
        let lines = first..first + generated.lines().count();
        Ok((
            ModuleUnit {
                module_name: self.name.clone(),
                module_kind: calcvba_symbol::manifest::ModuleKind::Class,
                attributes,
                source: format!("{declarations}\n{generated}{procedures}\n"),
            },
            lines,
        ))
    }

    /// The variable of each page, by control and page: its own name, or a private one where a control or
    /// an earlier page has that name.
    fn page_variables(&self) -> Vec<Vec<String>> {
        let mut taken: HashSet<String> = self
            .controls
            .iter()
            .map(|control| control.name.to_lowercase())
            .collect();
        self.controls
            .iter()
            .enumerate()
            .map(|(at, control)| {
                if control.kind != ControlKind::MultiPage {
                    return Vec::new();
                }
                let pages = control.pages.iter().enumerate();
                pages
                    .map(|(index, page)| {
                        if taken.insert(page.name.to_lowercase()) {
                            page.name.clone()
                        } else {
                            format!("CalcFormsHostPage{at}x{index}")
                        }
                    })
                    .collect()
            })
            .collect()
    }

    /// Declares each control and writes the statements that make it. A control gets its saved state
    /// before its variable is set, so that its handlers do not run: loading a form raises no events.
    pub(crate) fn build_controls(&self, members: &mut String, build: &mut String) -> Result<()> {
        // The names stand in the generated code as they are.
        for control in &self.controls {
            let pages = (control.kind == ControlKind::MultiPage).then_some(&control.pages);
            let pages = pages.into_iter().flatten().map(|page| &page.name);
            if let Some(bad) = pages.chain([&control.name]).find(|name| !valid_name(name)) {
                return Err(format!("invalid control name {bad:?}"));
            }
        }
        let page_variables = self.page_variables();
        let mut kinds: Vec<ControlKind> = Vec::new();
        let own_font = self.properties.iter().any(|(property, value)| {
            property.starts_with("Font.") && *property != "Font.Size" && *value != literal(FACES[0])
        });
        let fonts = own_font
            || self.controls.iter().any(|control| {
                matches!(control.kind, ControlKind::Frame | ControlKind::MultiPage)
                    && (!is_default_face(&control.font_name)
                        || control.bold
                        || control.italic
                        || control.underline
                        || control.strikethrough)
            });
        for (at, control) in self.controls.iter().enumerate() {
            let class = control.kind.class_name();
            let library = control.kind.library();
            let new = format!("CalcFormsHostNew{class}");
            if !kinds.contains(&control.kind) {
                kinds.push(control.kind);
                build.push_str(&format!("    Dim {new} As {library}.{class}\n"));
            }
            members.push_str(&format!(
                "Public WithEvents {} As {library}.{class}\n",
                control.name
            ));
            // A container is made before what stands in it.
            let parent = control
                .parent
                .map(|parent| (parent, self.controls[..at].get(parent)));
            let owner = match (parent, control.page) {
                (None, _) => Some("CalcFormsHostForm"),
                (Some((_, Some(parent))), None) if parent.kind == ControlKind::Frame => {
                    Some(parent.name.as_str())
                }
                (Some((parent, Some(_))), Some(page)) => {
                    page_variables[parent].get(page).map(String::as_str)
                }
                _ => None,
            }
            .ok_or_else(|| format!("{} stands in no container", control.name))?;
            let name = literal(&control.name);
            build.push_str(&if library == "MSForms" {
                format!("    Set {new} = {owner}.Controls.Add(\"Forms.{class}.1\", {name})\n")
            } else {
                format!("    Set {new} = New {library}.{class}\n    {owner}.Controls.AddControl {new}, {name}\n")
            });
            for (property, value) in control_state(control, fonts)? {
                build.push_str(&format!("    {new}.{property} = {value}\n"));
            }
            if self.cells && !(control.row_source.is_empty() && control.control_source.is_empty()) {
                build.push_str(&format!(
                    "    {new}.Core.LoadSources {}, {}\n",
                    literal(&control.row_source),
                    literal(&control.control_source)
                ));
            }
            build.push_str(&format!("    Set {} = {new}\n", control.name));
            match control.kind {
                ControlKind::ListBox => build.push_str(&format!("    {new}.MarkFromDesigner\n")),
                ControlKind::MultiPage => {
                    build.push_str(&format!("    {new}.Pages.Clear\n"));
                    for (page, variable) in control.pages.iter().zip(&page_variables[at]) {
                        let scope = if *variable == page.name {
                            "Public"
                        } else {
                            "Private"
                        };
                        members.push_str(&format!("{scope} {variable} As MSForms.Page\n"));
                        build.push_str(&format!(
                            "    Set {variable} = {new}.Pages.Add({}, {})\n",
                            literal(&page.name),
                            literal(&page.caption),
                        ));
                        let picture = page.picture.as_deref().and_then(picture_state);
                        for (property, value) in picture.iter().chain(&page.properties) {
                            build.push_str(&format!("    {variable}.{property} = {value}\n"));
                        }
                    }
                }
                ControlKind::TabStrip => {
                    build.push_str(&format!("    {new}.Tabs.Clear\n"));
                    for (index, tab) in control.pages.iter().enumerate() {
                        build.push_str(&format!(
                            "    {new}.Tabs.Add {}, {}\n",
                            literal(&tab.name),
                            literal(&tab.caption)
                        ));
                        for (property, value) in &tab.properties {
                            build.push_str(&format!(
                                "    {new}.Tabs({index}).{property} = {value}\n"
                            ));
                        }
                    }
                }
                _ => {}
            }
            // The selected page or tab, once there are any.
            if matches!(control.kind, ControlKind::MultiPage | ControlKind::TabStrip)
                && !["", "0", "-1"].contains(&control.value.as_str())
            {
                build.push_str(&format!("    {new}.Value = {}\n", whole(control)?));
            }
        }
        let mut names: Vec<&str> = Vec::new();
        for control in &self.controls {
            names.push(&control.name);
            if control.kind == ControlKind::MultiPage {
                names.extend(control.pages.iter().map(|page| page.name.as_str()));
            }
        }
        for name in &self.missing {
            if valid_name(name) && !names.iter().any(|other| other.eq_ignore_ascii_case(name)) {
                names.push(name);
                members.push_str(&format!("Public {name} As Object\n"));
            }
        }
        build.push_str("    CalcFormsHostForm.MarkDesigned\n");
        Ok(())
    }
}

/// Reading a workbook file.
#[cfg(feature = "files")]
impl WorkbookForm {
    /// Load a selected, self-contained UserForm from an actual Office workbook.
    /// Nothing in this path starts Office or executes the workbook's entry macros.
    pub fn open(path: impl AsRef<Path>, form_name: &str) -> Result<Self> {
        Self::select(OfficeFile::open(path), form_name)
    }

    /// [`Self::open`] for a workbook that is already in memory, as in a browser.
    pub fn read(workbook: &[u8], form_name: &str) -> Result<Self> {
        Self::select(
            OfficeFile::read(workbook, &ReadLimits::default()),
            form_name,
        )
    }

    fn select(office: calcvba_office::Result<OfficeFile>, form_name: &str) -> Result<Self> {
        let office = office.map_err(|error| format!("read Office project: {error}"))?;
        let module = office
            .project
            .modules
            .iter()
            .find(|module| {
                module.kind == ModuleKind::Form && module.name.eq_ignore_ascii_case(form_name)
            })
            .ok_or_else(|| format!("workbook has no UserForm {form_name:?}"))?;
        let (frm, frx) = office
            .project
            .form_files(&module.name)
            .map_err(|error| format!("export Office form: {error}"))?;
        let mut form = Self::from_export(&module.name, &module.source, &frm, &frx)?;
        form.project_modules = office
            .project
            .modules
            .iter()
            .filter(|module| module.kind == ModuleKind::Standard)
            .map(|module| ModuleUnit {
                module_name: module.name.clone(),
                module_kind: calcvba_symbol::manifest::ModuleKind::Procedural,
                attributes: ModuleAttributes::named(&module.name),
                source: module
                    .source
                    .lines()
                    .filter(|line| !line.trim_start().starts_with("Attribute VB_"))
                    .collect::<Vec<_>>()
                    .join("\n"),
            })
            .collect();
        Ok(form)
    }

    fn from_export(name: &str, source: &str, frm: &str, frx: &[u8]) -> Result<Self> {
        if !valid_name(name) {
            return Err("invalid VBA form name".into());
        }
        let resource = frm
            .lines()
            .find(|line| line.trim_start().starts_with("OleObjectBlob"))
            .ok_or("form has no OleObjectBlob")?;
        if !resource.trim_end().ends_with(":0000") {
            return Err("nonzero OleObjectBlob offsets are not supported".into());
        }
        if frx.len() < 24
            || &frx[..4] != b"LB\x08\0"
            || u32::from_le_bytes(frx[4..8].try_into().map_err(|_| "resource length")?) as usize
                != frx.len() - 24
        {
            return Err("invalid VBE form resource header".into());
        }
        let saved = crate::designer::read(&frx[24..], std::path::Path::new("/"))?;
        let caption = frm
            .lines()
            .find_map(|line| {
                let (key, value) = line.trim().split_once('=')?;
                (key.trim() == "Caption")
                    .then(|| value.trim().trim_matches('"').replace("\"\"", "\""))
            })
            .unwrap_or_else(|| name.into());
        let dimension = |key: &str| -> Result<f64> {
            let value = frm
                .lines()
                .find_map(|line| {
                    let (name, value) = line.trim().split_once('=')?;
                    (name.trim() == key).then_some(value.trim())
                })
                .ok_or_else(|| format!("form is missing {key}"))?;
            let twips = value.parse::<f64>().map_err(|_| format!("invalid {key}"))?;
            if !twips.is_finite() || twips <= 0.0 || twips > 200_000.0 {
                return Err(format!("unsupported {key} {twips}"));
            }
            Ok(twips / 20.0)
        };
        // Excel leaves the line out for 0.
        let start_up_position = frm
            .lines()
            .filter_map(|line| line.trim().split_once('='))
            .find(|(key, _)| key.trim().eq_ignore_ascii_case("StartUpPosition"))
            .and_then(|(_, value)| value.split('\'').next()?.trim().parse().ok())
            .filter(|position| (0..=3).contains(position))
            .unwrap_or(0);
        Ok(Self {
            name: name.into(),
            caption,
            start_up_position,
            width: dimension("ClientWidth")?,
            height: dimension("ClientHeight")?,
            controls: saved.controls,
            missing: saved.missing,
            back_color: saved.back_color,
            picture: saved.picture,
            mouse_icon: saved.mouse_icon,
            properties: saved.properties,
            form_omitted: saved.omitted,
            cells: false,
            original_source: source.into(),
            project_modules: vec![],
        })
    }
}

/// The form's cells, through the workbook's own `Application`.
const CELLS: &str = r#"' A list of whole columns goes as far down as its sheet has cells: it can't have a million rows.
Private Function CalcFormsHostListed(ByVal Cells As Object) As Object
    Dim Last As Long
    Set CalcFormsHostListed = Cells
    On Error Resume Next
    If Cells.Rows.Count < Cells.Worksheet.Rows.Count Then Exit Function
    With Cells.Worksheet.UsedRange
        Last = .Row + .Rows.Count - 1
    End With
    Set CalcFormsHostListed = Cells.Resize(Last)
    Err.Clear
End Function
Private Sub CalcFormsHostForm_ReadCells(ByVal Address As String, ByVal Heads As Boolean, ByRef Value As Variant, ByRef Done As Boolean)
    On Error Resume Next
    If Heads Then
        Value = Application.Range(Address).Rows(1).Offset(-1, 0).Value
    Else
        Value = CalcFormsHostListed(Application.Range(Address)).Value
    End If
    Done = (Err.Number = 0)
End Sub
Private Sub CalcFormsHostForm_WriteCells(ByVal Address As String, ByVal Value As Variant, ByRef Done As Boolean)
    On Error Resume Next
    Application.Range(Address).Value = Value
    Done = (Err.Number = 0)
End Sub
"#;

pub use crate::library::project as library_project;

/// The entry for [`library_project`] among a project's references.
pub fn library_reference() -> calcvba_symbol::manifest::ProjectReference {
    crate::library::reference("MSForms")
}

/// [`library_project`] as the project that refers to it needs to see it.
pub use crate::library::as_reference as library_as_reference;

/// The library compiled when this crate was built, for
/// `calcvba_host::Module::load_project_with_compiled_references`. A project that uses it refers to
/// [`library_declarations`].
pub fn library_image() -> &'static [u8] {
    include_bytes!(concat!(env!("OUT_DIR"), "/library.image"))
}

/// What a project compiled against [`library_image`] needs to see of the library: its public
/// declarations, without the code.
pub fn library_declarations() -> calcvba_symbol::manifest::ReferencedProjectManifest {
    without_code(
        library_project(),
        include_str!(concat!(env!("OUT_DIR"), "/library.txt")),
    )
}

/// `library` with the declarations that the build wrote, one text for each module.
pub(crate) fn without_code(
    mut library: SymbolProjectManifest,
    declarations: &str,
) -> calcvba_symbol::manifest::ReferencedProjectManifest {
    let mut declarations = declarations.split('\0');
    for module in &mut library.modules {
        module.source = declarations
            .next()
            .expect("the build wrote one text for each module")
            .into();
    }
    library_as_reference(&library)
}

/// What a project with forms has once beside its form modules ([`WorkbookForm::module`]): `Load`,
/// `Unload`, `UserForms`, and the interface that the forms implement for them. `forms` are the names of
/// the forms, which `UserForms.Add` makes.
pub fn support_modules<'f>(forms: impl IntoIterator<Item = &'f str>) -> [ModuleUnit; 3] {
    use calcvba_symbol::manifest::ModuleKind::{Class, Procedural};
    let mut modules = [
        (
            "CalcFormsWorkbookLifetime",
            Procedural,
            include_str!("../../../vba/calcforms/runtime/WorkbookLifetime.vba"),
        ),
        (
            "ICalcFormsLifecycle",
            Class,
            include_str!("../../../vba/calcforms/runtime/ICalcFormsLifecycle.vba"),
        ),
        (
            "CalcFormsUserForms",
            Class,
            include_str!("../../../vba/calcforms/runtime/CalcFormsUserForms.vba"),
        ),
    ]
    .map(|(name, module_kind, source)| ModuleUnit {
        module_name: name.into(),
        module_kind,
        attributes: ModuleAttributes::named(name),
        source: source.into(),
    });
    let mut new_form = String::from(
        "Private Function NewForm(ByVal Name As String) As Object\n    Select Case Name\n",
    );
    // A form of another name composes to no class.
    for form in forms.into_iter().filter(|form| valid_name(form)) {
        new_form.push_str(&format!(
            "        Case LCase$({}): Set NewForm = New {form}\n",
            literal(form)
        ));
    }
    new_form.push_str("        Case Else: Err.Raise 424\n    End Select\nEnd Function\n");
    let [.., user_forms] = &mut modules;
    user_forms.source.push_str(&new_form);
    modules
}

/// Takes the public procedures of this name out of `host`: a control hides the form's own member of its
/// name, so with a control "Font" `Me.Font` is that control.
fn hide_member(host: &mut String, name: &str) {
    let mut hidden = false;
    let mut kept = String::with_capacity(host.len());
    for line in host.split_inclusive('\n') {
        hidden |= line.starts_with("Public ")
            && procedure_name(line).is_some_and(|own| own.eq_ignore_ascii_case(name));
        if !hidden {
            kept.push_str(line);
        }
        hidden &= !line.starts_with("End ");
    }
    *host = kept;
}

/// The name of the procedure that starts on `line`.
fn procedure_name(line: &str) -> Option<&str> {
    let scope = |word: &&str| {
        ["Public", "Private", "Friend", "Static"]
            .iter()
            .any(|scope| word.eq_ignore_ascii_case(scope))
    };
    let mut words = line.split_whitespace().skip_while(scope);
    let kind = words.next()?;
    let is_property = kind.eq_ignore_ascii_case("Property");
    if !(is_property || kind.eq_ignore_ascii_case("Sub") || kind.eq_ignore_ascii_case("Function")) {
        return None;
    }
    let name = if is_property {
        words.nth(1)
    } else {
        words.next()
    };
    // A name on a next line is one that nobody asks for.
    Some(name.map_or("", |name| name.split('(').next().unwrap_or(name)))
}

/// A length that generated code can hold.
fn points(value: f64) -> Result<f64> {
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| format!("a length is {value}"))
}

/// The value of a control that keeps a whole number.
fn whole(control: &PersistedControl) -> Result<i32> {
    let value = control.value.trim().parse();
    value.map_err(|_| format!("{} has the unknown value {:?}", control.name, control.value))
}

/// The properties to set on a new control, in order, and their values as VBA expressions. A new control
/// has its container's font: `fonts` says that some container has another one than the default.
fn control_state(control: &PersistedControl, fonts: bool) -> Result<Vec<(&'static str, String)>> {
    use ControlKind as K;
    let kind = control.kind;
    let mut state = Vec::new();
    // A height that is not a whole number of rows stays only without IntegralHeight.
    if kind == K::ListBox && !control.integral_height {
        state.push(("IntegralHeight", "False".into()));
    }
    for (property, value) in [
        ("Left", control.left),
        ("Top", control.top),
        ("Width", control.width),
        ("Height", control.height),
    ] {
        state.push((property, points(value)?.to_string()));
    }
    for (property, value) in [
        ("Core.Visible", control.visible),
        ("Core.Enabled", control.enabled),
    ] {
        if !value {
            state.push((property, "False".into()));
        }
    }
    state.push(("Core.TabStop", boolean(control.tab_stop).into()));
    if kind != K::Image {
        state.push(("Core.TabIndex", control.tab_index.to_string()));
    }
    if kind.has_font() {
        state.push(("Core.FontSize", points(control.font_size)?.to_string()));
        // MS Sans Serif stands for the default face in every form that the library is measured on.
        if !is_default_face(&control.font_name) {
            state.push(("Font.Name", literal(&control.font_name)));
        } else if fonts {
            state.push(("Font.Name", literal(FACES[0])));
        }
        for (property, value) in [
            ("Font.Bold", control.bold),
            ("Font.Italic", control.italic),
            ("Font.Underline", control.underline),
            ("Font.Strikethrough", control.strikethrough),
        ] {
            if value || fonts {
                state.push((property, boolean(value).into()));
            }
        }
    }
    for (property, color) in [
        ("Core.BackColor", control.back_color),
        ("Core.ForeColor", control.fore_color),
        ("Core.BorderColor", control.border_color),
    ] {
        if let Some(color) = color {
            state.push((property, (color as i32).to_string()));
        }
    }
    for (property, style) in [
        ("Core.BorderStyle", control.border_style),
        ("Core.SpecialEffect", control.special_effect),
    ] {
        if let Some(style) = style {
            state.push((property, style.to_string()));
        }
    }
    for (property, text) in [("Tag", &control.tag), ("ControlTipText", &control.tip)] {
        if !text.is_empty() {
            state.push((property, literal(text)));
        }
    }
    if kind.has_caption() {
        state.push(("Caption", literal(&control.caption)));
    }
    if let Some(letter) = control.accelerator {
        if kind.has_caption() && kind != K::Frame {
            state.push(("Accelerator", literal(&letter.to_string())));
        }
    }
    match kind {
        K::Label => state.push(("WordWrap", boolean(control.word_wrap).into())),
        K::CommandButton => {
            state.push(("Default", boolean(control.default_button).into()));
            state.push(("Cancel", boolean(control.cancel_button).into()));
        }
        K::TextBox => {
            state.push(("MultiLine", boolean(control.multi_line).into()));
            state.push(("Text", literal(&control.value)));
        }
        K::RefEdit => state.push(("Text", literal(&control.value))),
        K::ComboBox | K::ListBox => {
            if kind == K::ComboBox && !control.value.is_empty() {
                state.push(("Text", literal(&control.value)));
            }
            for (property, value) in [
                ("ColumnCount", control.column_count.map(i32::from)),
                ("BoundColumn", control.bound_column.map(i32::from)),
                ("TextColumn", control.text_column.map(i32::from)),
                (
                    "MultiSelect",
                    control
                        .multi_select
                        .filter(|_| kind == K::ListBox)
                        .map(i32::from),
                ),
            ] {
                if let Some(value) = value {
                    state.push((property, value.to_string()));
                }
            }
        }
        K::CheckBox | K::OptionButton | K::ToggleButton => {
            if kind != K::ToggleButton && !control.group_name.is_empty() {
                state.push(("GroupName", literal(&control.group_name)));
            }
            // A third state is saved as "2".
            let value = match control.value.as_str() {
                "" | "0" => "False",
                "1" => "True",
                "2" => "Null",
                other => {
                    return Err(format!("{} has the unknown value {other:?}", control.name));
                }
            };
            state.push(("Value", value.into()));
        }
        K::ScrollBar | K::SpinButton => {
            // The format's defaults differ from the ones a new control gets.
            let last = if kind == K::ScrollBar { 32767 } else { 100 };
            state.push(("Min", control.min.unwrap_or(0).to_string()));
            state.push(("Max", control.max.unwrap_or(last).to_string()));
            state.push(("SmallChange", control.small_change.unwrap_or(1).to_string()));
            if kind == K::ScrollBar {
                state.push(("LargeChange", control.large_change.unwrap_or(1).to_string()));
            }
            if let Some(orientation) = control.orientation {
                state.push(("Orientation", orientation.to_string()));
            }
            // A control without saved state stands at a new one's value.
            if !control.value.is_empty() {
                state.push(("Value", whole(control)?.to_string()));
            }
        }
        _ => {}
    }
    state.extend(control.properties.iter().cloned());
    state.extend(control.picture.as_deref().and_then(picture_state));
    state.extend(control.mouse_icon.as_deref().and_then(icon_state));
    Ok(state)
}

/// Keeps the picture for the program that draws the form. A file of an unknown kind shows nothing.
fn picture_state(file: &[u8]) -> Option<(&'static str, String)> {
    let (_, picture) = calcforms_pal::picture::Picture::keep(file)?;
    Some(("Picture", literal(&picture.text())))
}

fn icon_state(file: &[u8]) -> Option<(&'static str, String)> {
    picture_state(file).map(|(_, picture)| ("MouseIcon", picture))
}

fn boolean(value: bool) -> &'static str {
    if value {
        "True"
    } else {
        "False"
    }
}
pub(crate) use calcforms_formfile::{literal, valid_name};
