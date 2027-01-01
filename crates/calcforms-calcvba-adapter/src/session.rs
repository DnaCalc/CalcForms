//! A workbook form on `calcvba-host`, for a host that cannot block: a page in a browser.
//!
//! `Show` is a loop in the form's own VBA (`WorkbookFormLifetime.vba`). It asks `CalcForms.Pump`
//! for the next input. With none there the call asks to wait, CalcVBA parks the macro, and
//! [`FormSession`] returns a [`Step`]. The next input or answer goes on from that call.

use crate::office::WorkbookForm;
use crate::surface::{register_surface, SharedShaper, SurfaceFactory};
use calcforms_pal::scene::ImageHandle;
use calcvba_com::platform::portable::{PortableDispatch, PortableObjectFactory};
use calcvba_com::PortableComProjection;
use calcvba_hal::adapters::builder::HostBuilder;
use calcvba_hal::callbacks::HostCallbacks;
use calcvba_hal::error::{HalError, HalResult};
use calcvba_hal::model::{CapabilityId, HalDescriptor, HalProfileId, HostPolicy, WasmRuntimeClass};
use calcvba_hal::traits::*;
use calcvba_hal::{wait, InputBoxCall, MsgBoxCall};
use calcvba_host::{Backend, BoundProcedure, Module, OwnedSession};
use calcvba_host_api::CallProgress;
use calcvba_runtime::Variant;
use std::collections::VecDeque;
use std::sync::{Arc, Mutex, MutexGuard};

type Result<T> = std::result::Result<T, String>;

/// A form that its macro shows and waits for. Sizes are of the client area, in points.
#[derive(Clone, Debug, PartialEq)]
pub struct OpenForm {
    pub name: String,
    pub caption: String,
    pub width: f64,
    pub height: f64,
}

/// A question of VBA's own that the macro waits for.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Prompt {
    MsgBox {
        text: String,
        title: String,
        buttons: i32,
    },
    InputBox {
        text: String,
        title: String,
        default: String,
    },
}

/// The answer to a [`Prompt`].
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Reply {
    Button(i32),
    /// Empty when the person cancels.
    Text(String),
}

/// Where the macro is.
#[derive(Clone, Debug)]
pub enum Step {
    /// It ended with this value.
    Returned(Variant),
    /// It waits for input to this form, the innermost one that is open.
    Form(OpenForm),
    Prompt(Prompt),
}

/// Input to the innermost open form. Positions are in points of its client area.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum FormInput<'a> {
    /// `kind`: `mousedown`, `mousemove`, `mouseup` or `dblclick`.
    Mouse {
        kind: &'a str,
        x: i32,
        y: i32,
        button: i16,
        shift: i16,
    },
    /// `kind`: `keydown` or `keyup`.
    Key {
        kind: &'a str,
        code: i16,
        shift: i16,
    },
    Text(&'a str),
    /// The text a paste will insert.
    Clipboard(&'a str),
    /// The person moved the focus to this control without the mouse or a key.
    Enter(&'a str),
    /// The person pointed at cells while a RefEdit had the focus: the box's whole text now, and
    /// where the caret stands in it.
    Pick {
        text: &'a str,
        caret: i32,
    },
    /// Fold the form to its RefEdit, or bring it back.
    Fold(bool),
    /// The window's own close button.
    Close,
}

/// A RefEdit that has the focus.
#[derive(Clone, Debug, PartialEq)]
pub struct Picking {
    pub name: String,
    /// The form shows only this box, so that the person sees the cells.
    pub folded: bool,
    /// The first chosen letter and how many there are, in UTF-16 units.
    pub selection: (i32, i32),
    /// Left, top, width and height on the form, in points.
    pub place: [f64; 4],
    pub text: String,
}

impl Picking {
    /// What a form tells its host at `CalcForms.Pump.Picks`; `None` when no RefEdit has the focus.
    pub fn read(told: &str) -> Option<Self> {
        let mut parts = told.splitn(9, '\t');
        let name = parts.next().filter(|name| !name.is_empty())?.to_owned();
        let folded = parts.next()? == "1";
        let mut number = || parts.next()?.parse::<i32>().ok();
        let selection = (number()?, number()?);
        let place = [number()?, number()?, number()?, number()?];
        Some(Self {
            name,
            folded,
            selection,
            place: place.map(|thousandths| f64::from(thousandths) / 1000.0),
            text: parts.next()?.to_owned(),
        })
    }
}

impl FormInput<'_> {
    /// What a host's `CalcForms.Pump.NextInput` returns for this input.
    pub fn turn(&self) -> String {
        match self {
            FormInput::Mouse {
                kind,
                x,
                y,
                button,
                shift,
            } => format!("mouse\t{kind}\t{x}\t{y}\t{button}\t{shift}"),
            FormInput::Key { kind, code, shift } => format!("key\t{kind}\t{code}\t{shift}"),
            FormInput::Text(text) => format!("char\t{text}"),
            FormInput::Clipboard(text) => format!("clipboard\t{text}"),
            FormInput::Enter(name) => format!("enter\t{name}"),
            FormInput::Pick { text, caret } => format!("pick\t{caret}\t{text}"),
            FormInput::Fold(folded) => format!("fold\t{}", i32::from(*folded)),
            FormInput::Close => "close".into(),
        }
    }
}

#[derive(Default)]
struct Waiting {
    turns: VecDeque<String>,
    answer: Option<String>,
    copied: Option<String>,
    repeats: Option<i32>,
    /// The windows of the open forms, the innermost last.
    open: Vec<Window>,
    windows: i32,
    prompt: Option<Prompt>,
    reply: Option<Reply>,
}

struct Window {
    id: i32,
    form: OpenForm,
    /// Each form keeps its own mouse pointer, so the outer one's comes back.
    pointer: i32,
    pointer_picture: Option<ImageHandle>,
    picking: Option<Picking>,
}

impl Waiting {
    /// The macro waits no more. What it last copied and answered can still be asked for.
    fn end(&mut self) {
        *self = Self {
            answer: self.answer.take(),
            copied: self.copied.take(),
            windows: self.windows,
            ..Self::default()
        };
    }
    fn step(&self) -> Option<Step> {
        match (&self.prompt, self.open.last()) {
            (Some(prompt), _) => Some(Step::Prompt(prompt.clone())),
            (None, Some(open)) => Some(Step::Form(open.form.clone())),
            (None, None) => None,
        }
    }
    fn is_waiting(&self) -> bool {
        self.prompt.is_some() || !self.open.is_empty()
    }
}

#[derive(Clone, Default)]
struct Pump(Arc<Mutex<Waiting>>);

impl Pump {
    fn state(&self) -> MutexGuard<'_, Waiting> {
        self.0
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }
    /// The answer to `prompt`, or a wait for it.
    fn ask(
        &self,
        prompt: Prompt,
        profile: HalProfileId,
        member: &'static str,
    ) -> HalResult<Variant> {
        let mut state = self.state();
        if let Some(reply) = state.reply.take() {
            state.prompt = None;
            return Ok(match reply {
                Reply::Button(button) => Variant::from_i32(button),
                Reply::Text(text) => Variant::from_string(text),
            });
        }
        let detail = if wait::request() {
            state.prompt = Some(prompt);
            "waits for its answer"
        } else {
            "cannot wait for an answer here"
        };
        Err(HalError::adapter_fault(
            profile,
            CapabilityId::UiInteraction,
            member,
            detail,
        ))
    }
}

impl PortableObjectFactory for Pump {
    fn create(&self) -> Box<dyn PortableDispatch> {
        Box::new(self.clone())
    }
}

impl PortableDispatch for Pump {
    fn invoke(&self, member: &str, args: &[Variant]) -> Result<Variant> {
        let argument = |index: usize| args.get(index).map(text).unwrap_or_default();
        let number = |index: usize| args.get(index).and_then(Variant::as_f64).unwrap_or(0.0);
        let window = args.first().and_then(Variant::as_i32).unwrap_or(0);
        let mut state = self.state();
        match member.to_ascii_lowercase().as_str() {
            // Only a modal form waits here. This host shows no other.
            "opened" if args.get(4).and_then(Variant::as_bool) == Some(true) => {
                state.windows += 1;
                let id = state.windows;
                state.open.push(Window {
                    id,
                    form: OpenForm {
                        name: argument(0),
                        caption: argument(1),
                        width: number(2),
                        height: number(3),
                    },
                    pointer: 0,
                    pointer_picture: None,
                    picking: None,
                });
                return Ok(Variant::from_i32(id));
            }
            "opened" => return Ok(Variant::from_i32(0)),
            "changed" => {
                if let Some(Window { form, .. }) =
                    state.open.iter_mut().find(|open| open.id == window)
                {
                    form.caption = argument(1);
                    form.width = number(2);
                    form.height = number(3);
                }
            }
            "nextinput" => {
                if state.open.last().is_none_or(|open| open.id != window) {
                    return Err("only the innermost open form takes input".into());
                }
                return match state.turns.pop_front() {
                    Some(turn) => Ok(Variant::from_string(turn)),
                    None if wait::request() => Err("waits for input".into()),
                    None => Err("a modal form cannot wait for input here".into()),
                };
            }
            "corner" | "waitinginput" => return Ok(Variant::from_string("")),
            "copied" => state.copied = Some(argument(1)),
            "pointer" => {
                if let Some(open) = state.open.iter_mut().find(|open| open.id == window) {
                    open.pointer = args.get(1).and_then(Variant::as_i32).unwrap_or(0);
                    let picture = args.get(2).and_then(Variant::as_bstr);
                    open.pointer_picture =
                        picture.and_then(|number| number.to_string().parse().ok().map(ImageHandle));
                }
            }
            "picks" => {
                if let Some(open) = state.open.iter_mut().find(|open| open.id == window) {
                    open.picking = Picking::read(&argument(1));
                }
            }
            "repeat" => state.repeats = args.get(1).and_then(Variant::as_i32),
            "answer" => state.answer = Some(argument(0)),
            "closed" => state.open.retain(|open| open.id != window),
            _ => return Err(format!("CalcForms.Pump has no {member}")),
        }
        Ok(Variant::empty())
    }
    fn get(&self, member: &str) -> Result<Variant> {
        self.invoke(member, &[])
    }
    fn put(&self, member: &str, _: Variant) -> Result<()> {
        Err(format!("CalcForms.Pump.{member} cannot be set"))
    }
    fn member_names(&self) -> Vec<String> {
        [
            "Opened",
            "Corner",
            "Changed",
            "NextInput",
            "WaitingInput",
            "Copied",
            "Pointer",
            "Picks",
            "Repeat",
            "Answer",
            "Closed",
        ]
        .map(String::from)
        .to_vec()
    }
}

/// The base host with prompts that wait.
struct FormHost {
    base: Arc<dyn HostServices>,
    pump: Pump,
}

impl HostServices for FormHost {
    fn profile(&self) -> HalProfileId {
        self.base.profile()
    }
    fn descriptor(&self) -> HalDescriptor {
        self.base.descriptor()
    }
    fn policy(&self) -> &HostPolicy {
        self.base.policy()
    }
    fn console(&self) -> &dyn ConsoleHal {
        self.base.console()
    }
    fn ui(&self) -> &dyn UiInteractionHal {
        self
    }
    fn events(&self) -> &dyn EventPumpHal {
        self.base.events()
    }
    fn fs(&self) -> &dyn FileSystemHal {
        self.base.fs()
    }
    fn process(&self) -> &dyn ProcessEnvHal {
        self.base.process()
    }
    fn com(&self) -> &dyn ComHal {
        self.base.com()
    }
    fn time_locale(&self) -> &dyn TimeLocaleHal {
        self.base.time_locale()
    }
    fn dynlink(&self) -> &dyn DynamicLinkHal {
        self.base.dynlink()
    }
    fn diag(&self) -> &dyn DiagnosticsHal {
        self.base.diag()
    }
    fn enter_com_policy(&self) -> calcvba_com::ComPolicyScope {
        self.base.enter_com_policy()
    }
    fn enter_policy(&self) -> calcvba_hal::capability::HostPolicyScope {
        self.base.enter_policy()
    }
}

impl UiInteractionHal for FormHost {
    fn msg_box(&self, call: MsgBoxCall) -> HalResult<Variant> {
        let prompt = Prompt::MsgBox {
            text: text(&call.prompt),
            title: text(&call.title),
            buttons: call.buttons.as_i32().unwrap_or(0),
        };
        self.pump.ask(prompt, self.profile(), "msg_box")
    }
    fn input_box(&self, call: InputBoxCall) -> HalResult<Variant> {
        let prompt = Prompt::InputBox {
            text: text(&call.prompt),
            title: text(&call.title),
            default: text(&call.default),
        };
        self.pump.ask(prompt, self.profile(), "input_box")
    }
}

/// `Debug.Print` and the status bar go nowhere; prompts do not come here.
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

fn text(value: &Variant) -> String {
    value
        .as_bstr()
        .map(|text| text.to_string())
        .unwrap_or_default()
}

/// A workbook's code with one of its forms, compiled and ready to run on CalcVBA's VM.
pub struct FormSession {
    session: OwnedSession,
    pump: Pump,
    surface: Arc<SurfaceFactory>,
}

impl FormSession {
    #[allow(
        clippy::arc_with_non_send_sync,
        reason = "CalcVBA takes its host in an Arc"
    )]
    pub fn new(form: &WorkbookForm, shaper: SharedShaper) -> Result<Self> {
        let surface = Arc::new(SurfaceFactory::with_shaper(shaper));
        let pump = Pump::default();
        let objects = Arc::new(PortableComProjection::new());
        register_surface(&objects, surface.clone());
        objects.register_object("CalcForms.Pump", Arc::new(pump.clone()));
        let base = HostBuilder::new()
            .profile(if cfg!(target_arch = "wasm32") {
                HalProfileId::Wasm
            } else if cfg!(windows) {
                HalProfileId::Windows
            } else if cfg!(target_os = "macos") {
                HalProfileId::MacOs
            } else {
                HalProfileId::Linux
            })
            .policy(HostPolicy::native().with_wasm_runtime_class(WasmRuntimeClass::BrowserSandbox))
            .callbacks(Arc::new(Quiet))
            .portable_objects(objects)
            .build();
        let mut project = form.projects(None)?.pop().expect("the form's own project");
        project.reference_projects = vec![crate::office::library_declarations()];
        let mut images = vec![crate::office::library_image()];
        if form.uses_refedit() {
            project
                .reference_projects
                .push(crate::refedit::declarations());
            images.push(crate::refedit::image());
        }
        let session = Module::load_project_with_compiled_references(
            &project,
            &images,
            &calcvba_symbol::CatalogTypeLibResolver,
            calcvba_host::portability::Mode::for_project(&project),
        )
        .map_err(|error| format!("compile: {error}"))?
        .with_host(Arc::new(FormHost {
            base,
            pump: pump.clone(),
        }))
        .into_session(Backend::Interpreter)
        .map_err(|error| format!("prepare: {error}"))?;
        Ok(Self {
            session,
            pump,
            surface,
        })
    }

    /// What the form drew last.
    pub fn surface(&self) -> &Arc<SurfaceFactory> {
        &self.surface
    }

    /// Run a public procedure of a standard module, without arguments.
    pub fn start(&self, module: &str, procedure: &str) -> Result<Step> {
        let bound = self.bind(module, procedure)?;
        {
            let mut state = self.pump.state();
            if state.is_waiting() {
                return Err("a macro is still waiting".into());
            }
            *state = Waiting::default();
        }
        self.step(self.session.call_bound_waiting(&bound, &[], u64::MAX))
    }

    fn bind(&self, module: &str, name: &str) -> Result<BoundProcedure> {
        let procedure = self
            .session
            .procedures()
            .find(|procedure| {
                procedure.module.eq_ignore_ascii_case(module)
                    && procedure.name.eq_ignore_ascii_case(name)
            })
            .ok_or_else(|| format!("no procedure {module}.{name}"))?;
        self.session
            .bind_procedure(procedure)
            .map_err(|error| error.to_string())
    }

    /// One input to the innermost form. The step is that same form when the macro still waits there.
    pub fn input(&self, input: FormInput<'_>) -> Result<Step> {
        self.turn(input.turn())
    }

    fn turn(&self, turn: String) -> Result<Step> {
        {
            let mut state = self.pump.state();
            if state.prompt.is_some() || state.open.is_empty() {
                return Err("no form waits for input".into());
            }
            state.repeats = None;
            state.turns.push_back(turn);
        }
        self.step(self.session.resume_waiting())
    }

    /// Answer the prompt that the macro waits for.
    pub fn answer(&self, reply: Reply) -> Result<Step> {
        {
            let mut state = self.pump.state();
            match (&state.prompt, &reply) {
                (None, _) => return Err("no prompt waits for an answer".into()),
                (Some(Prompt::MsgBox { .. }), Reply::Button(_))
                | (Some(Prompt::InputBox { .. }), Reply::Text(_)) => {}
                _ => return Err("the prompt waits for another kind of answer".into()),
            }
            state.reply = Some(reply);
        }
        self.step(self.session.resume_waiting())
    }

    /// After the last turn, how many milliseconds a held press waits until its `repeat` turn; the first time
    /// five times as long.
    pub fn repeats(&self) -> Option<i32> {
        self.pump.state().repeats
    }
    /// The mouse pointer that the open form asks for, by the numbers of `fmMousePointer`.
    pub fn pointer(&self) -> i32 {
        self.pump.state().open.last().map_or(0, |open| open.pointer)
    }

    /// The picture that is the mouse pointer where that is `fmMousePointerCustom`, if it has one.
    pub fn pointer_picture(&self) -> Option<ImageHandle> {
        self.pump.state().open.last()?.pointer_picture
    }

    /// The RefEdit that has the focus in the open form.
    pub fn picking(&self) -> Option<Picking> {
        self.pump.state().open.last()?.picking.clone()
    }

    /// The text the person copied or cut since the last call, for the clipboard.
    pub fn take_copied(&self) -> Option<String> {
        self.pump.state().copied.take()
    }

    /// The name of the control with the focus.
    pub fn focus(&self) -> Result<String> {
        self.read("focus".into())
    }

    /// One row for each control, for assistive technology.
    pub fn accessibility(&self) -> Result<String> {
        self.read("accessibility".into())
    }

    /// Call a public method of the open form and give its result as text.
    pub fn call(&self, member: &str, argument: Option<&str>) -> Result<String> {
        if member.contains('\t') {
            return Err(format!("no form has a method {member:?}"));
        }
        self.read(match argument {
            Some(argument) => format!("call\t{member}\t{argument}"),
            None => format!("call\t{member}"),
        })
    }

    fn read(&self, turn: String) -> Result<String> {
        self.pump.state().answer = None;
        self.turn(turn)?;
        self.pump
            .state()
            .answer
            .take()
            .ok_or_else(|| "the form gave no answer".into())
    }

    /// What the macro waits for now, `None` when none waits. A method called with
    /// [`FormSession::call`] can open a prompt or another form, or close this one.
    pub fn waits_for(&self) -> Option<Step> {
        self.pump.state().step()
    }

    /// Give the macro up and reset the project, as the VBE's Reset does: its forms go without their
    /// events, and its variables start again.
    pub fn cancel(&self) -> Result<()> {
        self.session.cancel_waiting();
        *self.pump.state() = Waiting::default();
        self.session.reset().map_err(|error| error.to_string())
    }

    fn step(
        &self,
        progress: std::result::Result<CallProgress, calcvba_host::Error>,
    ) -> Result<Step> {
        let mut state = self.pump.state();
        match progress {
            Ok(CallProgress::Waiting) => state
                .step()
                .ok_or_else(|| "the macro waits for nothing".into()),
            // An error or `End` leaves the forms no chance to say that they closed.
            Ok(CallProgress::Returned(value)) => {
                state.end();
                Ok(Step::Returned(value))
            }
            Err(error) => {
                state.end();
                Err(error.to_string())
            }
        }
    }
}
