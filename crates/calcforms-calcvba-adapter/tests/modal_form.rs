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
    // The one that waits is not lost to another.
    assert!(session.start("ModalEntry", "Ask").is_err());
    assert!(matches!(session.waits_for(), Some(Step::Form(_))));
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
                x: node.place[0] + 4,
                y: node.place[1] + 4,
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
    assert_eq!(session.repeats(), None);
}

#[test]
fn the_host_learns_that_a_held_press_repeats() {
    let form = order_entry(
        "Public Function Ask() As String\nDim Spin As Object\n\
         Set Spin = OrderEntryForm.Controls.Add(\"Forms.SpinButton.1\", \"Held\")\n\
         Spin.Move 0, 0, 15, 30\nSpin.Delay = 30\nOrderEntryForm.Show\nEnd Function\n",
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    session.start("ModalEntry", "Ask").unwrap();
    let mouse = |kind| {
        session
            .input(FormInput::Mouse {
                kind,
                x: 5,
                y: 5,
                button: 1,
                shift: 0,
            })
            .unwrap();
        session.repeats()
    };
    assert_eq!(mouse("mousemove"), None);
    assert_eq!(mouse("mousedown"), Some(30));
    assert_eq!(mouse("repeat"), Some(30));
    assert_eq!(mouse("mouseup"), None);
    let shown = session.accessibility().unwrap();
    let shown = calcforms_pal::accessibility::AccessibilitySnapshot::parse(&shown).unwrap();
    assert_eq!(shown.by_name("Held").unwrap().value, "2");
}

/// Code as people write it around their forms, and what it answers.
#[test]
fn common_form_code_works() {
    let mut wrong = Vec::new();
    for (body, expected) in [
        (
            "OrderEntryForm.Controls(\"NameInput\").Value = \"x\"\n\
             Ask = OrderEntryForm.Controls(\"NameInput\").Text",
            "x",
        ),
        (
            "Dim C As MSForms.Control\n\
             For Each C In OrderEntryForm.Controls\n\
             Ask = Ask & C.Name & \" \"\n\
             Next",
            "NameLabel NameInput StatusLabel SaveButton CancelButton TeamLabel TeamChoice ProductsLabel Products ShippingFrame StandardShipping PriorityShipping PaymentFrame InvoicePayment PrepaidPayment Sections Notes ReviewPrompt ",
        ),
        (
            "Dim C As Control\n\
             For Each C In OrderEntryForm.Controls\n\
             Ask = Ask & C.Left & \" \"\n\
             Next",
            "12 12 12 228 318 12 12 216 216 12 12 12 216 12 12 12 12 12 ",
        ),
        (
            "Dim C As Object\n\
             For Each C In OrderEntryForm.Controls\n\
             If TypeOf C Is MSForms.TextBox Then Ask = Ask & C.Name\n\
             Next",
            "NameInputNotes",
        ),
        (
            "Dim C As Variant\n\
             For Each C In OrderEntryForm.Controls\n\
             Ask = Ask & TypeName(C) & C.Name\n\
             Next",
            "LabelNameLabelTextBoxNameInputLabelStatusLabelCommandButtonSaveButtonCommandButtonCancelButtonLabelTeamLabelComboBoxTeamChoiceLabelProductsLabelListBoxProductsFrameShippingFrameOptionButtonStandardShippingOptionButtonPriorityShippingFramePaymentFrameOptionButtonInvoicePaymentOptionButtonPrepaidPaymentMultiPageSectionsTextBoxNotesLabelReviewPrompt",
        ),
        (
            "With OrderEntryForm.Controls.Add(\"Forms.Label.1\", \"L\")\n\
             .Caption = \"hi\"\n\
             .Left = 5\n\
             Ask = .Caption & .Left\n\
             End With",
            "hi5",
        ),
        (
            "OrderEntryForm!NameInput.Text = \"b\"\n\
             Ask = OrderEntryForm!NameInput.Text",
            "b",
        ),
        (
            "OrderEntryForm.Controls.Item(\"NameInput\").Text = \"x\"\n\
             Ask = OrderEntryForm.Controls.Item(\"NameInput\").Value",
            "x",
        ),
        (
            "OrderEntryForm.Controls(1).Text = \"x\"\n\
             Ask = OrderEntryForm.Controls(1).Value",
            "x",
        ),
        (
            "OrderEntryForm.Controls(\"NameInput\").Left = 7\n\
             Ask = OrderEntryForm.Controls(\"NameInput\").Left",
            "7",
        ),
        (
            "Ask = OrderEntryForm.Controls(\"ShippingFrame\").Controls(0).Caption",
            "Standard",
        ),
        (
            "Dim L As MSForms.Label\n\
             Set L = OrderEntryForm.Controls.Add(\"Forms.Label.1\")\n\
             L.Caption = \"q\"\n\
             Ask = L.Name",
            "Label1",
        ),
        (
            "Dim C As MSForms.Control\n\
             Set C = OrderEntryForm.Controls(\"NameInput\")\n\
             C.Text = \"zz\"\n\
             C.Move 1, 2\n\
             C.SetFocus\n\
             Ask = C.Text & C.Left & C.Parent.Name",
            "zz1OrderEntryForm",
        ),
        (
            "Dim X As Object\n\
             On Error Resume Next\n\
             Set X = OrderEntryForm.Controls(\"None\")\n\
             Ask = Err.Number & Err.Description",
            "-2147024809Could not find the specified object.",
        ),
        (
            "Ask = OrderEntryForm(\"NameInput\").Name",
            "NameInput",
        ),
        (
            "OrderEntryForm.NameInput.Text = \"f\"\n\
             Ask = OrderEntryForm.NameInput",
            "f",
        ),
        (
            "Ask = OrderEntryForm.Controls(\"ShippingFrame\").Controls(0).Caption",
            "Standard",
        ),
        (
            "With OrderEntryForm.Controls(\"TeamChoice\")\n\
             .Clear\n\
             .AddItem \"a\"\n\
             .AddItem \"b\"\n\
             .ListIndex = 1\n\
             Ask = .Value & .ListCount & .List(0)\n\
             End With",
            "b2a",
        ),
        (
            "Dim V(1, 1) As String\n\
             V(0,0)=\"a\": V(0,1)=\"b\": V(1,0)=\"c\": V(1,1)=\"d\"\n\
             With OrderEntryForm.Controls(\"Products\")\n\
             .ColumnCount = 2\n\
             .List = V\n\
             Ask = .List(1, 1) & .ListCount & UBound(.List, 2)\n\
             .List(1, 1) = \"z\"\n\
             Ask = Ask & .Column(1, 1)\n\
             End With",
            "d21z",
        ),
        (
            "OrderEntryForm.Controls(\"Products\").List = Array(\"p\", \"q\")\n\
             Ask = Join(Array(OrderEntryForm.Controls(\"Products\").List(0), OrderEntryForm.Controls(\"Products\").ListCount))",
            "p 2",
        ),
        (
            "OrderEntryForm.Controls(\"TeamChoice\").List = Split(\"a,b,c\", \",\")\n\
             Ask = OrderEntryForm.Controls(\"TeamChoice\").ListCount",
            "3",
        ),
        (
            "With OrderEntryForm.Controls(\"Products\")\n\
             .MultiSelect = fmMultiSelectMulti\n\
             .List = Array(1, 2, 3)\n\
             .Selected(1) = True\n\
             .Selected(2) = True\n\
             Dim I As Long\n\
             For I = 0 To .ListCount - 1\n\
             If .Selected(I) Then Ask = Ask & .List(I)\n\
             Next\n\
             End With",
            "23",
        ),
        (
            "Dim B As Object\n\
             Set B = OrderEntryForm.Controls.Add(\"Forms.CommandButton.1\", \"Bx\", True)\n\
             Ask = OrderEntryForm.Controls.Count\n\
             OrderEntryForm.Controls.Remove \"Bx\"\n\
             Ask = Ask & OrderEntryForm.Controls.Count",
            "1918",
        ),
        (
            "Dim F As OrderEntryForm\n\
             Set F = New OrderEntryForm\n\
             F.Caption = \"x\"\n\
             F.Tag = \"t\"\n\
             Ask = F.Caption & F.Tag & F.Name & F.Visible\n\
             Unload F",
            "xtOrderEntryFormFalse",
        ),
        (
            "Load OrderEntryForm\n\
             Ask = UserForms.Count & UserForms(0).Name\n\
             Unload OrderEntryForm\n\
             Ask = Ask & UserForms.Count",
            "1OrderEntryForm0",
        ),
        (
            "Dim F As Object\n\
             Set F = UserForms.Add(\"OrderEntryForm\")\n\
             Ask = F.Name & TypeName(F)",
            "OrderEntryFormOrderEntryForm",
        ),
        (
            "Dim F As Object\n\
             Set F = OrderEntryForm\n\
             Ask = Named(F) & Boxed(OrderEntryForm.NameInput)\n\
             End Function\n\
             Function Named(F As Object) As String\n\
             Named = F.Caption\n\
             End Function\n\
             Function Boxed(B As MSForms.TextBox) As String\n\
             Boxed = B.Name",
            "CalcForms order entryNameInput",
        ),
        (
            "Ask = Named(OrderEntryForm)\n\
             End Function\n\
             Function Named(F As MSForms.UserForm) As String\n\
             Named = F.Controls.Count",
            "18",
        ),
        (
            "Dim C As Control\n\
             Set C = OrderEntryForm.NameInput\n\
             Select Case TypeName(C)\n\
             Case \"TextBox\"\n\
             C.Value = \"\"\n\
             Case \"CheckBox\"\n\
             C.Value = False\n\
             End Select\n\
             Ask = TypeName(C) & \"[\" & C & \"]\"",
            "TextBox[]",
        ),
        (
            "With OrderEntryForm.NameInput.Font\n\
             .Bold = True\n\
             .Size = 12\n\
             .Name = \"Arial\"\n\
             End With\n\
             Ask = OrderEntryForm.NameInput.Font.Size & OrderEntryForm.NameInput.Font.Bold & OrderEntryForm.NameInput.Font",
            "12TrueArial",
        ),
        (
            "OrderEntryForm.NameInput.Tag = 5\n\
             Ask = OrderEntryForm.NameInput.Tag & OrderEntryForm.NameInput.ControlTipText",
            "5",
        ),
        (
            "With OrderEntryForm.Controls(\"Sections\")\n\
             .Value = 1\n\
             Ask = .Pages.Count & .Pages(1).Caption & .SelectedItem.Caption & .Pages(0).Controls.Count\n\
             End With",
            "2ReviewReview1",
        ),
        (
            "OrderEntryForm.Controls(\"Products\").ListIndex = -1\n\
             Ask = IsNull(OrderEntryForm.Controls(\"Products\").Value) & OrderEntryForm.Controls(\"Products\").ListIndex",
            "True-1",
        ),
        (
            "OrderEntryForm.NameInput.BackColor = vbRed\n\
             OrderEntryForm.NameInput.ForeColor = RGB(1,2,3)\n\
             OrderEntryForm.NameInput.BackColor = &H80000005\n\
             Ask = Hex(OrderEntryForm.NameInput.BackColor)",
            "80000005",
        ),
        (
            "Dim C As MSForms.Control\n\
             For Each C In OrderEntryForm.Controls(\"ShippingFrame\").Controls\n\
             If TypeOf C Is MSForms.OptionButton Then\n\
             If C.Value Then Ask = Ask & C.Caption\n\
             End If\n\
             Next\n\
             Ask = Ask & \".\"",
            "Standard.",
        ),
        (
            "CallByName OrderEntryForm.Controls(\"NameInput\"), \"Text\", VbLet, \"cb\"\n\
             Ask = CallByName(OrderEntryForm, \"Caption\", VbGet) & CallByName(OrderEntryForm.NameInput, \"Text\", VbGet)",
            "CalcForms order entrycb",
        ),
        (
            "On Error Resume Next\n\
             UserForms.Add \"Nope\"\n\
             Ask = Err.Number",
            "424",
        ),
        (
            "Ask = TypeName(OrderEntryForm.ActiveControl)",
            "Nothing",
        ),
        (
            "Dim F As Object\n\
             Set F = OrderEntryForm.Controls(\"ShippingFrame\")\n\
             F.Controls.Add \"Forms.TextBox.1\", \"InFrame\"\n\
             Ask = F(\"InFrame\").Name & F!InFrame.Name & OrderEntryForm!inframe.Name",
            "InFrameInFrameInFrame",
        ),
        (
            "Dim F As Object\n\
             Set F = OrderEntryForm.Controls(\"ShippingFrame\")\n\
             F.Controls.Add \"Forms.TextBox.1\", \"InFrame\"\n\
             Dim C As Object, N As Long\n\
             For Each C In OrderEntryForm.Controls\n\
             N = N + 1\n\
             If TypeName(C) = \"TextBox\" Then Ask = Ask & C.Name & \" \"\n\
             Next\n\
             Ask = Ask & (N = OrderEntryForm.Controls.Count) & (OrderEntryForm.Controls(N - 1) Is C)",
            "NameInput Notes InFrame TrueFalse",
        ),
        (
            "Dim F As Object\n\
             Set F = OrderEntryForm.Controls(\"ShippingFrame\")\n\
             F.Controls.Add \"Forms.TextBox.1\", \"InFrame\"\n\
             Dim N As Long\n\
             N = OrderEntryForm.Controls.Count\n\
             OrderEntryForm.Controls.Remove \"InFrame\"\n\
             Ask = N - OrderEntryForm.Controls.Count",
            "1",
        ),
        (
            "Dim X As Object, I As Variant\n\
             On Error Resume Next\n\
             For Each I In Array(99, -1)\n\
             Set X = OrderEntryForm.Controls(I)\n\
             Ask = Ask & Err.Number & Err.Description\n\
             Err.Clear\n\
             Next",
            "-2147024809Invalid argument.-2147024809Invalid argument.",
        ),
        (
            "Dim F As Object\n\
             Set F = OrderEntryForm.Controls(\"ShippingFrame\")\n\
             Ask = F.Controls.Add(\"Forms.TextBox.1\").Name & OrderEntryForm.Controls.Add(\"Forms.TextBox.1\").Name\n\
             Dim N As Long\n\
             N = OrderEntryForm.Controls.Count\n\
             Ask = Ask & OrderEntryForm.Controls(N - 2).Name & OrderEntryForm.Controls(N - 1).Name",
            "TextBox1TextBox2TextBox1TextBox2",
        ),
        (
            "Dim X As Variant\n\
             On Error Resume Next\n\
             For Each X In Array(\"NameInput\", \"None\", 99)\n\
             OrderEntryForm.Controls.Remove X\n\
             Ask = Ask & Err.Number & Err.Description\n\
             Err.Clear\n\
             Next",
            "444Could not delete the controls. This method can't be used in this context. -2147024809Invalid argument.-2147024809Invalid argument.",
        ),
        (
            "With OrderEntryForm.Controls(\"Products\")\n\
             .MultiSelect = fmMultiSelectMulti\n\
             .List = Array(1, 2, 3)\n\
             .Selected(2) = True\n\
             .ListIndex = 2\n\
             .List = Array(1, 2, 3)\n\
             Ask = .ListIndex & .Selected(2)\n\
             .Clear\n\
             Ask = Ask & .ListIndex\n\
             .AddItem 1\n\
             Ask = Ask & .ListIndex & .Selected(0)\n\
             End With",
            "0False-10False",
        ),
        (
            "Dim Book As Object, Name As String\n\
             Set Book = OrderEntryForm.Controls(\"Sections\")\n\
             Name = Book.Pages(1).Name\n\
             Ask = (Book(Name).Name = Name) & (Book(1).Name = Name) & Book.Pages(0)(\"Notes\").Name",
            "TrueTrueNotes",
        ),
        // An operator over a control in a Variant is an ordinary one, as over any object of a library.
        (
            "Dim C As Variant, T As Variant\n\
             OrderEntryForm.NameInput.Text = \"4\"\n\
             Set C = OrderEntryForm.NameInput\n\
             T = \"x\"\n\
             Ask = T & C & \"|\" & (C & T) & \"|\" & (C + 1) & \"|\" & (1 + C)",
            "x4|4x|5|5",
        ),
    ] {
        let form = order_entry(&format!(
            "Public Function Ask() As String\n{body}\nEnd Function\n"
        ));
        let answer = FormSession::new(&form, Arc::new(StubShaper))
            .and_then(|session| session.start("ModalEntry", "Ask"));
        let answer = format!("{answer:?}");
        if !answer.contains(&format!("BStr({expected:?})")) {
            wrong.push(format!("{body}\n=> {answer}"));
        }
    }
    assert!(wrong.is_empty(), "{}", wrong.join("\n\n"));
}
