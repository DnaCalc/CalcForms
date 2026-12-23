//! `Show` keeps the macro waiting while the form is open. The input and the answers are Excel's,
//! recorded from the same workbook (`docs/evidence/W010…/run9-validation-key-native`).
use calcforms_calcvba_adapter::office::WorkbookForm;
use calcforms_calcvba_adapter::session::{FormInput, FormSession, Prompt, Reply, Step};
use calcforms_pal::scene::StubShaper;
use calcvba_symbol::manifest::{ModuleAttributes, ModuleKind, ModuleUnit};
use serde_json::{json, Value};
use std::path::Path;
use std::sync::Arc;

fn root() -> std::path::PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../..")
}

fn order_entry(entry: &str) -> WorkbookForm {
    let workbook =
        std::fs::read(root().join("fixtures/workbooks/data-entry/order-entry.xlsm")).unwrap();
    let mut form = WorkbookForm::read(&workbook, "OrderEntryForm").unwrap();
    form.project_modules.push(ModuleUnit {
        module_name: "ModalEntry".into(),
        module_kind: ModuleKind::Procedural,
        attributes: ModuleAttributes::named("ModalEntry"),
        source: entry.into(),
    });
    form
}

fn key(session: &FormSession, code: i16) -> Step {
    let step = session
        .input(FormInput::Key {
            kind: "keydown",
            code,
            shift: 0,
        })
        .unwrap();
    if !matches!(step, Step::Form(_)) {
        return step;
    }
    session
        .input(FormInput::Key {
            kind: "keyup",
            code,
            shift: 0,
        })
        .unwrap()
}

fn returned(step: Step) -> String {
    match step {
        Step::Returned(value) => value.as_bstr().unwrap().to_string(),
        other => panic!("{other:?}"),
    }
}

#[test]
fn a_modal_form_gives_excels_recorded_answers_while_its_macro_waits() {
    let native: Value = serde_json::from_slice(&std::fs::read(root().join("docs/evidence/W010_complete_msforms_object_model_parity/beads/oxforms-jbjp.105.1/run9-validation-key-native/observations.json")).unwrap()).unwrap();
    let native = native["cases"][0]["observations"]
        .as_array()
        .unwrap()
        .clone();
    let form = order_entry(
        "Public Steps As Long\n\
         Public Function Orders() As String\n\
         Steps = 1\n\
         OrderEntryForm.Show\n\
         Orders = OrderEntryForm.State & \"#\" & OrderEntryForm.Trace\n\
         Steps = 2\n\
         OrderEntryForm.Show vbModal\n\
         Orders = Orders & \"#\" & OrderEntryForm.State\n\
         End Function\n\
         Public Function Progress() As String\n\
         Progress = CStr(Steps)\n\
         End Function\n",
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    let Step::Form(open) = session.start("ModalEntry", "Orders").unwrap() else {
        panic!("Show does not wait")
    };
    assert_eq!(
        (open.name.as_str(), open.caption.as_str()),
        ("OrderEntryForm", form.caption.as_str())
    );
    assert!((open.width - form.width).abs() < 0.01 && (open.height - form.height).abs() < 0.01);
    assert!(session.surface().snapshot().unwrap().node_count > 20);

    let mut at = 0;
    let mut same = |step: &str| {
        let row = json!({
            "step": step,
            "state": session.call("State", None).unwrap(),
            "trace": session.call("Trace", None).unwrap(),
            "focus": session.focus().unwrap(),
        });
        assert_eq!(row, native[at], "{step}");
        at += 1;
    };
    same("initial");
    session.input(FormInput::Text("x")).unwrap();
    same("type-x");
    key(&session, 8);
    same("erase");
    key(&session, 9);
    same("tab-veto");
    for (step, text) in [("type-A", "A"), ("type-d", "d"), ("type-a", "a")] {
        session.input(FormInput::Text(text)).unwrap();
        same(step);
    }
    key(&session, 9);
    same("tab-accept");
    // Escape clicks Cancel, whose handler hides the form: the macro goes on, and shows it again.
    assert!(matches!(key(&session, 27), Step::Form(_)));
    // The native reshow and this one differ only in how the form was shown.
    let reshow = native.iter().find(|row| row["step"] == "reshow").unwrap();
    assert_eq!(session.call("State", None).unwrap(), reshow["state"]);
    assert_eq!(session.focus().unwrap(), reshow["focus"]);
    // The window's close button unloads it. The macro then reads a new default form.
    let result = returned(session.input(FormInput::Close).unwrap());
    let parts: Vec<_> = result.split('#').collect();
    let cancel = native.iter().find(|row| row["step"] == "cancel").unwrap();
    let reload = native.iter().find(|row| row["step"] == "reload").unwrap();
    assert_eq!(parts[0], cancel["state"]);
    assert_eq!(parts[1], cancel["trace"]);
    assert_eq!(
        parts[2],
        reload["state"]
            .as_str()
            .unwrap()
            .replace("visible=True", "visible=False")
    );
    assert_eq!(
        returned(session.start("ModalEntry", "Progress").unwrap()),
        "2"
    );
}

#[test]
fn a_handlers_message_waits_with_the_form_and_the_macro() {
    let mut form = order_entry(
        "Public Function Ask() As String\nOrderEntryForm.Show\nAsk = \"after \" & OrderEntryForm.Trace\nEnd Function\n",
    );
    let source = form.original_source.replace(
        "Record \"Cancel.Click\"",
        "Record \"Asked:\" & MsgBox(\"Discard?\", vbYesNo, \"Orders\")",
    );
    assert_ne!(source, form.original_source);
    form.original_source = source;
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    session.start("ModalEntry", "Ask").unwrap();
    let asked = session
        .input(FormInput::Key {
            kind: "keydown",
            code: 27,
            shift: 0,
        })
        .unwrap();
    let Step::Prompt(prompt) = asked else {
        panic!("{asked:?}")
    };
    assert_eq!(
        prompt,
        Prompt::MsgBox {
            text: "Discard?".into(),
            title: "Orders".into(),
            buttons: 4
        }
    );
    assert!(
        session.input(FormInput::Close).is_err(),
        "the form waits for the message"
    );
    let result = returned(session.answer(Reply::Button(6)).unwrap());
    assert!(
        result.starts_with("after ") && result.ends_with("|Asked:6"),
        "{result}"
    );
    // A macro that is given up leaves the workbook usable.
    session.start("ModalEntry", "Ask").unwrap();
    session.cancel().unwrap();
    assert!(session.focus().is_err());
    assert!(matches!(
        session.start("ModalEntry", "Ask").unwrap(),
        Step::Form(_)
    ));
}

#[test]
fn text_that_is_copied_or_cut_reaches_the_host() {
    let form = order_entry(
        "Public Function Ask() As String\nOrderEntryForm.Show\nAsk = \"\"\nEnd Function\n",
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    session.start("ModalEntry", "Ask").unwrap();
    let press = |code, shift| {
        session
            .input(FormInput::Key {
                kind: "keydown",
                code,
                shift,
            })
            .unwrap();
        session.take_copied()
    };
    // Letters outside the ANSI code page stay themselves.
    for letter in ["\u{65e5}", "\u{44f}"] {
        session.input(FormInput::Text(letter)).unwrap();
    }
    press(36, 1);
    assert_eq!(press(88, 2).as_deref(), Some("\u{65e5}\u{44f}"));
    for letter in ["A", "d", "a"] {
        session.input(FormInput::Text(letter)).unwrap();
    }
    assert_eq!(press(67, 2), None, "nothing is selected");
    assert_eq!(press(36, 1), None);
    assert_eq!(press(67, 2).as_deref(), Some("Ada"));
    // The same text again: the clipboard may have changed meanwhile.
    assert_eq!(press(67, 2).as_deref(), Some("Ada"));
    assert_eq!(press(88, 2).as_deref(), Some("Ada"));
    assert_eq!(press(88, 2), None, "the box is empty now");
}

#[test]
fn assistive_technology_learns_where_controls_stand_and_can_enter_one() {
    let form = order_entry(
        "Public Function Ask() As String\nOrderEntryForm.Show\nAsk = \"\"\nEnd Function\n",
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    session.start("ModalEntry", "Ask").unwrap();
    let first = session.focus().unwrap();
    let list = || {
        let rows = session.accessibility().unwrap();
        calcforms_pal::accessibility::AccessibilitySnapshot::parse(&rows).unwrap()
    };
    let shown = list();
    let other = shown
        .nodes
        .iter()
        .find(|node| node.focusable && node.enabled && node.visible && node.name != first)
        .unwrap();
    assert!(
        other.place[2] > 0 && other.place[3] > 0,
        "{:?}",
        other.place
    );
    session.input(FormInput::Enter(&other.name)).unwrap();
    assert_eq!(session.focus().unwrap(), other.name);
    assert!(list().by_name(&other.name).unwrap().focused);
    session.input(FormInput::Enter("NoSuchControl")).unwrap();
    assert_eq!(session.focus().unwrap(), other.name);
}

#[test]
fn the_host_learns_which_pointer_to_show() {
    let form = order_entry(
        "Public Function Ask() As String\nOrderEntryForm.Show\nAsk = \"\"\nEnd Function\n",
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    session.start("ModalEntry", "Ask").unwrap();
    let rows = session.accessibility().unwrap();
    let shown = calcforms_pal::accessibility::AccessibilitySnapshot::parse(&rows).unwrap();
    let over = |role: &str| {
        let node = shown.nodes.iter().find(|node| node.role == role).unwrap();
        session
            .input(FormInput::Mouse {
                kind: "mousemove",
                x: node.place[0] as i32 + 4,
                y: node.place[1] as i32 + 4,
                button: 0,
                shift: 0,
            })
            .unwrap();
        session.pointer()
    };
    assert_eq!(
        (over("textbox"), over("button"), over("textbox")),
        (3, 0, 3)
    );
}
