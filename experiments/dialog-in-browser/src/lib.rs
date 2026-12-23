//! Trial: one DNA Calc dialog drawn by CalcForms, with CalcForms' VBA on CalcVBA's VM.
//!
//! DNA Calc's dialog model says what the dialog holds and what a key does. This crate is the drawer:
//! it builds the controls from the model, passes input to CalcForms and the changes back to the model.

#[path = "../../../crates/calcforms-calcvba-adapter/src/library.rs"]
mod library;
#[path = "../../../../dnacalc/apps/dna-kit/src/dialog/model.rs"]
#[allow(dead_code)]
pub mod model;
pub mod series;
#[path = "../../../crates/calcforms-calcvba-adapter/src/surface.rs"]
#[allow(dead_code)]
mod surface;
#[cfg(target_arch = "wasm32")]
mod web;

use calcforms_pal::scene::Scene;
use calcvba_hal::adapters::builder::HostBuilder;
use calcvba_hal::callbacks::HostCallbacks;
use calcvba_host::{Backend, BoundProcedure, Module, OwnedSession};
use calcvba_runtime::Variant;
use calcvba_symbol::manifest as m;
use dna_skin_runtime::commands::KeyInput;
use model::{FieldId, Focus, KeyAction, Kind, State, Value, caption};
use std::collections::BTreeMap;
use std::sync::Arc;
use surface::{SharedShaper, SurfaceFactory};

type Result<T> = std::result::Result<T, String>;

struct Quiet;
impl HostCallbacks for Quiet {
    fn on_msg_box(&self, _: &str, _: i32) -> i32 {
        1
    }
    fn on_input_box(&self, _: &str, default: &str) -> String {
        default.into()
    }
    fn on_status_bar(&self, _: &str) {}
    fn on_debug_print(&self, _: &str) {}
}

/// The compiled CalcForms library and the dialog's own VBA. One serves every dialog opened after it.
pub struct Runtime {
    session: OwnedSession,
    calls: BTreeMap<String, BoundProcedure>,
    surface: Arc<SurfaceFactory>,
}

impl Runtime {
    pub fn new(shaper: SharedShaper) -> Result<Self> {
        let mut library = library::modules();
        for module in &mut library {
            // Two test switches read the environment, which a browser refuses. An empty text leaves them off.
            for switch in ["CALCFORMS_PROFILE_TIMINGS", "CALCFORMS_AUDIT_INVALIDATION"] {
                module.source = module
                    .source
                    .replace(&format!("Environ(\"{switch}\")"), "\"\"");
            }
            if module.module_kind == m::ModuleKind::Class {
                module.attributes.vb_exposed = true;
                module.attributes.vb_creatable = true;
            }
        }
        let unit = |name: &str, module_kind, source: &str| m::ModuleUnit {
            module_name: name.into(),
            module_kind,
            attributes: m::ModuleAttributes::named(name),
            source: source.into(),
        };
        let project =
            |name: &str, modules, references, reference_projects| m::SymbolProjectManifest {
                project_name: name.into(),
                project_kind: m::ProjectKind::Library,
                modules,
                references,
                reference_projects,
                conditional_constants: Default::default(),
                conditional_compilation_target: Default::default(),
                codepage: None,
            };
        let own = project(
            "DnaCalcDialogs",
            vec![
                unit(
                    "Watch",
                    m::ModuleKind::Class,
                    include_str!("../vba/Watch.cls"),
                ),
                unit(
                    "Dialog",
                    m::ModuleKind::Procedural,
                    include_str!("../vba/Dialog.bas"),
                ),
            ],
            vec![m::ProjectReference::Project {
                referenced_project_name: "MSForms".into(),
            }],
            vec![m::ReferencedProjectManifest {
                project_name: "MSForms".into(),
                project_kind: m::ProjectKind::Library,
                modules: library.clone(),
                conditional_constants: Default::default(),
                conditional_compilation_target: None,
            }],
        );
        let surface = Arc::new(SurfaceFactory::with_shaper(shaper));
        let objects = Arc::new(calcvba_com::PortableComProjection::new());
        surface::register_surface(&objects, surface.clone());
        let host = HostBuilder::new()
            .profile(if cfg!(target_arch = "wasm32") {
                calcvba_hal::model::HalProfileId::Wasm
            } else {
                calcvba_hal::model::HalProfileId::Linux
            })
            .policy(
                calcvba_hal::model::HostPolicy::native()
                    .with_wasm_runtime_class(calcvba_hal::model::WasmRuntimeClass::BrowserSandbox),
            )
            .callbacks(Arc::new(Quiet))
            .portable_objects(objects)
            .build();
        let graph = [project("MSForms", library, vec![], vec![]), own];
        let session = Module::load_project_graph(&graph, &calcvba_symbol::CatalogTypeLibResolver)
            .map_err(|error| format!("compile: {error}"))?
            .with_host(host)
            .into_session(Backend::Interpreter)
            .map_err(|error| format!("prepare: {error}"))?;
        let mut calls = BTreeMap::new();
        for procedure in session.procedures() {
            if let Ok(bound) = session.bind_procedure(procedure) {
                calls.insert(procedure.name.clone(), bound);
            }
        }
        Ok(Self {
            session,
            calls,
            surface,
        })
    }

    fn call(&self, name: &str, args: &[Variant]) -> Result<Variant> {
        let bound = self
            .calls
            .get(name)
            .ok_or_else(|| format!("no procedure {name}"))?;
        self.session
            .call_bound(bound, args, u64::MAX)
            .map_err(|error| format!("{name}: {error}"))
    }

    fn ask(&self, name: &str) -> Result<String> {
        Ok(self
            .call(name, &[])?
            .as_bstr()
            .map(|text| text.to_string())
            .unwrap_or_default())
    }
}

fn s(text: &str) -> Variant {
    Variant::from_string(text)
}
fn n(value: f64) -> Variant {
    Variant::from_f64(value)
}

/// How the dialog ended.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Closed {
    Accept,
    Cancel,
}

pub struct Dialog<'a> {
    runtime: &'a Runtime,
    pub state: State,
    enabled: BTreeMap<FieldId, bool>,
    /// The middle of each control, in points: CalcForms has no call that moves the focus by name.
    middle: BTreeMap<String, (i32, i32)>,
    pub size: (f64, f64),
}

const EDGE: f64 = 9.0;
const ROW: f64 = 16.5;

impl<'a> Dialog<'a> {
    pub fn open(runtime: &'a Runtime, state: State) -> Result<Self> {
        let fields = state.spec.tabs[state.tab].fields.clone();
        let mut calls: Vec<(&str, Vec<Variant>)> = Vec::new();
        let mut middle = BTreeMap::new();
        let mut place = |name: &str, x: f64, y: f64, w: f64, h: f64| {
            middle.insert(
                name.to_owned(),
                ((x + w.min(24.0) / 2.0) as i32, (y + h / 2.0) as i32),
            );
        };
        // Option groups side by side, then check boxes, then edit boxes two to a row.
        let (mut x, mut y) = (EDGE, EDGE);
        let groups: Vec<_> = fields
            .iter()
            .filter(|field| matches!(field.kind, Kind::Options(_)))
            .collect();
        let tallest = groups
            .iter()
            .map(|field| {
                if let Kind::Options(list) = &field.kind {
                    list.len()
                } else {
                    0
                }
            })
            .max()
            .unwrap_or(0);
        let height = 15.0 + tallest as f64 * ROW + 4.0;
        for field in &groups {
            let Kind::Options(list) = &field.kind else {
                continue;
            };
            calls.push((
                "AddGroup",
                vec![
                    s(field.id),
                    s(&caption(field.label).0),
                    n(x),
                    n(y),
                    n(82.0),
                    n(height),
                ],
            ));
            for (row, choice) in list.iter().enumerate() {
                let name = format!("{}={}", field.id, choice.value);
                let top = 6.0 + row as f64 * ROW;
                place(&name, x + 6.0, y + 6.0 + top, 70.0, 15.0);
                calls.push((
                    "AddOption",
                    vec![
                        s(field.id),
                        s(&name),
                        s(&caption(&choice.label).0),
                        n(6.0),
                        n(top),
                        n(70.0),
                        n(15.0),
                    ],
                ));
            }
            x += 88.0;
        }
        let width = (x - 6.0 + EDGE).max(200.0);
        if !groups.is_empty() {
            y += height + 7.0;
        }
        for field in fields.iter().filter(|field| field.kind == Kind::Check) {
            place(field.id, EDGE, y, 90.0, 15.0);
            calls.push((
                "AddCheck",
                vec![
                    s(field.id),
                    s(&caption(field.label).0),
                    n(EDGE),
                    n(y),
                    n(90.0),
                    n(15.0),
                ],
            ));
            y += 20.0;
        }
        x = EDGE;
        for field in fields
            .iter()
            .filter(|field| matches!(field.kind, Kind::Edit { .. }))
        {
            calls.push((
                "AddLabel",
                vec![
                    s(&format!("{}:label", field.id)),
                    s(&format!("{}:", caption(field.label).0)),
                    n(x),
                    n(y + 3.0),
                    n(56.0),
                    n(14.0),
                ],
            ));
            place(field.id, x + 58.0, y, 66.0, 18.0);
            calls.push((
                "AddText",
                vec![s(field.id), n(x + 58.0), n(y), n(66.0), n(18.0)],
            ));
            x += 134.0;
        }
        y += 28.0;
        for (name, text, kind, back) in [
            ("ok", state.spec.accept, "default", 2.0),
            ("cancel", "Cancel", "cancel", 1.0),
        ] {
            let left = width - EDGE - back * 60.0 - (back - 1.0) * 6.0;
            place(name, left, y, 60.0, 20.0);
            calls.push((
                "AddButton",
                vec![s(name), s(text), n(left), n(y), n(60.0), n(20.0), s(kind)],
            ));
        }
        let size = (width, y + 20.0 + EDGE);
        runtime.call("Begin", &[s(state.spec.title), n(size.0), n(size.1)])?;
        for (name, args) in calls {
            runtime.call(name, &args)?;
        }
        let mut dialog = Self {
            runtime,
            state,
            enabled: BTreeMap::new(),
            middle,
            size,
        };
        for field in &fields {
            dialog.write(field.id)?;
        }
        dialog.enable()?;
        runtime.call("Show", &[])?;
        Ok(dialog)
    }

    /// The model's value of a field into its controls.
    fn write(&self, id: FieldId) -> Result<()> {
        match self.state.value(id) {
            Some(Value::Choice(Some(value))) => self
                .runtime
                .call("SetOption", &[s(&format!("{id}={value}"))])?,
            Some(Value::Flag(value)) => self.runtime.call(
                "SetCheck",
                &[s(id), Variant::from_bool(value.unwrap_or(false))],
            )?,
            Some(Value::Text(text)) => self.runtime.call("SetText", &[s(id), s(text)])?,
            _ => return Ok(()),
        };
        Ok(())
    }

    /// Tells CalcForms which fields became usable or grey.
    fn enable(&mut self) -> Result<bool> {
        let mut any = false;
        for field in self.state.spec.tabs[self.state.tab].fields.clone() {
            let now = series::enabled(&self.state, field.id);
            if self.enabled.insert(field.id, now).unwrap_or(true) == now {
                continue;
            }
            any = true;
            let set = |name: &str| {
                self.runtime
                    .call("SetEnabled", &[s(name), Variant::from_bool(now)])
            };
            match &field.kind {
                Kind::Options(list) => {
                    for choice in list {
                        set(&format!("{}={}", field.id, choice.value))?;
                    }
                }
                Kind::Edit { .. } => {
                    set(field.id)?;
                    set(&format!("{}:label", field.id))?;
                }
                _ => {
                    set(field.id)?;
                }
            }
        }
        Ok(any)
    }

    /// Takes what CalcForms changed into the model. The dialog's answer when a button closed it.
    fn settle(&mut self) -> Result<Option<Closed>> {
        let mut closed = None;
        for line in self.runtime.ask("TakeChanges")?.lines() {
            let (name, value) = line.split_once('\t').unwrap_or((line, ""));
            match name {
                "ok" => closed = Some(Closed::Accept),
                "cancel" => closed = Some(Closed::Cancel),
                _ => {
                    let (id, choice) = name
                        .split_once('=')
                        .map_or((name, None), |(id, choice)| (id, Some(choice)));
                    let Some(field) = self
                        .state
                        .field(id)
                        .map(|field| (field.id, field.kind.clone()))
                    else {
                        continue;
                    };
                    self.state.set(
                        field.0,
                        match (field.1, choice) {
                            (_, Some(choice)) => Value::Choice(Some(choice.into())),
                            (Kind::Check, _) => Value::Flag(Some(value == "1")),
                            _ => Value::Text(value.into()),
                        },
                    );
                }
            }
        }
        if self.enable()? {
            self.runtime.call("Render", &[])?;
        }
        Ok(closed)
    }

    fn focus(&self) -> Result<Focus> {
        let name = self.runtime.ask("Focus")?;
        let id = name.split('=').next().unwrap_or_default();
        Ok(self
            .state
            .field(id)
            .map_or(Focus::Frame, |field| Focus::Field(field.id)))
    }

    pub fn focus_name(&self) -> Result<String> {
        self.runtime.ask("Focus")
    }

    pub fn mouse(&mut self, kind: &str, x: i32, y: i32, shift: i16) -> Result<Option<Closed>> {
        self.runtime.call(
            "Mouse",
            &[
                s(kind),
                Variant::from_i32(x),
                Variant::from_i32(y),
                Variant::from_i16(1),
                Variant::from_i16(shift),
            ],
        )?;
        self.settle()
    }

    fn click(&mut self, name: &str) -> Result<Option<Closed>> {
        let Some(&(x, y)) = self.middle.get(name) else {
            return Ok(None);
        };
        self.mouse("mousedown", x, y, 0)?;
        self.mouse("mouseup", x, y, 0)
    }

    /// One key: the dialog's own keys first, by DNA Calc's rules, then the control's.
    pub fn key(&mut self, input: &KeyInput, code: i16) -> Result<Option<Closed>> {
        let action =
            if input.key == "Enter" && matches!(self.focus_name()?.as_str(), "ok" | "cancel") {
                KeyAction::Keep
            } else {
                self.state
                    .key(input, self.focus()?, &|id| series::enabled(&self.state, id))
            };
        match action {
            KeyAction::Accept => return Ok(Some(Closed::Accept)),
            KeyAction::Cancel => return Ok(Some(Closed::Cancel)),
            KeyAction::Focus(id) | KeyAction::Switch(id) => return self.click(id),
            KeyAction::Choose(id, value) => return self.click(&format!("{id}={value}")),
            _ => {}
        }
        let shift = i16::from(input.shift) + 2 * i16::from(input.ctrl) + 4 * i16::from(input.alt);
        self.runtime.call(
            "Key",
            &[
                s("keydown"),
                Variant::from_i16(code),
                Variant::from_i16(shift),
            ],
        )?;
        let printable = input.key.chars().count() == 1 && !input.ctrl && !input.alt && !input.meta;
        if printable
            && matches!(self.focus()?, Focus::Field(id) if matches!(self.state.field(id).map(|f| &f.kind), Some(Kind::Edit { .. })))
        {
            self.runtime.call("Char", &[s(&input.key)])?;
        }
        self.runtime.call(
            "Key",
            &[
                s("keyup"),
                Variant::from_i16(code),
                Variant::from_i16(shift),
            ],
        )?;
        self.settle()
    }

    pub fn paste(&mut self, text: &str) -> Result<Option<Closed>> {
        self.runtime.call("Clipboard", &[s(text)])?;
        self.runtime.call(
            "Key",
            &[s("keydown"), Variant::from_i16(86), Variant::from_i16(2)],
        )?;
        self.settle()
    }

    pub fn accessibility(&self) -> Result<String> {
        self.runtime.ask("Accessibility")
    }

    pub fn scene(&self) -> Result<Scene> {
        self.runtime
            .surface
            .snapshot()?
            .scene
            .ok_or_else(|| "nothing drawn".into())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use calcforms_pal::scene::StubShaper;

    fn press(key: &str, alt: bool) -> KeyInput {
        KeyInput {
            key: key.into(),
            ctrl: false,
            alt,
            shift: false,
            meta: false,
            alt_graph: false,
            composing: false,
        }
    }

    #[test]
    fn the_series_dialog_works() {
        let runtime = Runtime::new(Arc::new(StubShaper)).unwrap();
        let mut dialog = Dialog::open(&runtime, series::state()).unwrap();
        assert!(!dialog.scene().unwrap().nodes.is_empty());
        println!("focus at first: {}", dialog.focus_name().unwrap());

        // Alt+D chooses Date, which makes the date units usable and Trend grey.
        dialog.key(&press("d", true), 68).unwrap();
        assert_eq!(dialog.state.choice(series::TYPE), Some("date"));
        println!("{}", dialog.accessibility().unwrap());

        // Alt+P moves to Stop value, and typing goes there.
        dialog.key(&press("p", true), 80).unwrap();
        assert_eq!(dialog.focus_name().unwrap(), series::STOP);
        dialog.key(&press("4", false), 52).unwrap();
        dialog.key(&press("2", false), 50).unwrap();
        assert_eq!(dialog.state.text(series::STOP), "42");
        assert_eq!(dialog.key(&press("Backspace", false), 8).unwrap(), None);
        assert_eq!(dialog.state.text(series::STOP), "4");

        // Tab goes to OK, and Enter and Escape close.
        dialog.key(&press("Tab", false), 9).unwrap();
        println!("after Tab: {}", dialog.focus_name().unwrap());
        assert_eq!(dialog.focus_name().unwrap(), "ok");
        assert_eq!(
            dialog.key(&press("Escape", false), 27).unwrap(),
            Some(Closed::Cancel)
        );
        let (x, y) = dialog.middle["ok"];
        dialog.mouse("mousedown", x, y, 0).unwrap();
        assert_eq!(
            dialog.mouse("mouseup", x, y, 0).unwrap(),
            Some(Closed::Accept)
        );

        // The same runtime opens it again, with its first values.
        let again = Dialog::open(&runtime, series::state()).unwrap();
        assert_eq!(again.state.choice(series::TYPE), Some("linear"));
    }
}
