//! DNA Calc's own tests of workbook forms (calc-host-vba `tests/userforms.rs`, answers recorded from
//! Excel 16.0 build 20625), with the person's input as real mouse clicks and keys. The worksheet
//! behind them is a stand-in: two modules that keep the cells.
use calcforms_calcvba_adapter::office::{
    ControlKind, PersistedControl, PersistedPage, WorkbookForm,
};
use calcforms_calcvba_adapter::session::{FormInput, FormSession, Step};
use calcforms_pal::scene::StubShaper;
use calcvba_symbol::manifest::{ModuleAttributes, ModuleKind, ModuleUnit};
use std::sync::Arc;

const SHEET: &str = r#"Private Names(0 To 63) As String, Values(0 To 63) As Variant, Used As Long
Public Function Worksheets(ByVal Index As Variant) As TestSheet
    Set Worksheets = New TestSheet
End Function
Public Function CellIndex(ByVal Name As String) As Long
    For CellIndex = 0 To Used - 1
        If Names(CellIndex) = Name Then Exit Function
    Next CellIndex
    Names(Used) = Name
    Used = Used + 1
End Function
Public Function ReadCell(ByVal Name As String) As Variant
    ReadCell = Values(CellIndex(Name))
End Function
Public Sub WriteCell(ByVal Name As String, ByVal Value As Variant)
    Values(CellIndex(Name)) = Value
End Sub
Public Function AllCells() As String
    Dim Row As Long, Cell As Variant
    For Row = 1 To 7
        Cell = ReadCell("A" & Row)
        If VarType(Cell) = vbBoolean Then Cell = UCase$(CStr(Cell))
        AllCells = AllCells & Cell & vbLf
    Next Row
End Function
"#;
const APPLICATION: &str = r#"Public Function Range(ByVal Address As String) As TestRange
    If Left$(Address, 7) <> "Sheet1!" Then Err.Raise 1004
    Set Range = New TestRange
    Range.Address = Mid$(Address, 8)
End Function
"#;
const TEST_SHEET: &str = r#"Public Function Range(ByVal Address As String) As TestRange
    Set Range = New TestRange
    Range.Address = Address
End Function
"#;
const TEST_RANGE: &str = r#"Public Address As String
Public Function Rows(ByVal Index As Long) As TestRange
    Set Rows = Me
End Function
Public Function Offset(ByVal Down As Long, ByVal Across As Long) As TestRange
    Set Offset = Me
End Function
Public Property Get Value2() As Variant
    Dim Ends() As String, Rows() As Variant, First As Long, Row As Long
    If InStr(Address, ":") = 0 Then
        Value2 = ThisWorkbook.ReadCell(Address)
        Exit Property
    End If
    Ends = Split(Address, ":")
    First = CLng(Mid$(Ends(0), 2))
    ReDim Rows(1 To CLng(Mid$(Ends(1), 2)) - First + 1, 1 To 1)
    For Row = 1 To UBound(Rows, 1)
        Rows(Row, 1) = ThisWorkbook.ReadCell(Left$(Address, 1) & (First + Row - 1))
    Next Row
    Value2 = Rows
End Property
Public Property Let Value2(ByVal NewValue As Variant)
    ThisWorkbook.WriteCell Address, NewValue
End Property
Public Property Get Value() As Variant
    Value = Value2
End Property
Public Property Let Value(ByVal NewValue As Variant)
    Value2 = NewValue
End Property
"#;

fn unit(name: &str, module_kind: ModuleKind, source: &str) -> ModuleUnit {
    ModuleUnit {
        module_name: name.into(),
        module_kind,
        attributes: ModuleAttributes::named(name),
        source: source.into(),
    }
}

fn control(name: &str, kind: ControlKind, top: f64, caption: &str) -> PersistedControl {
    let mut control = PersistedControl::new(name.into(), kind);
    control.left = 12.0;
    control.top = top;
    control.width = 120.0;
    control.height = 18.0;
    control.caption = caption.into();
    if kind.is_check() {
        control.value = "0".into();
    }
    control
}

fn order_form(code: &str, module: &str) -> WorkbookForm {
    use ControlKind::*;
    let mut form = WorkbookForm::new("OrderForm", 270.0, 180.0);
    form.caption = "Order".into();
    let mut ok = control("OkButton", CommandButton, 150.0, "OK");
    ok.default_button = true;
    ok.accelerator = Some('O');
    let mut cancel = control("CancelButton", CommandButton, 150.0, "Cancel");
    cancel.left = 140.0;
    cancel.cancel_button = true;
    let mut list = control("ColourList", ListBox, 70.0, "");
    list.height = 60.0;
    form.controls = vec![
        control("NameLabel", Label, 6.0, "Name"),
        control("NameBox", TextBox, 22.0, ""),
        control("RushCheck", CheckBox, 46.0, "Rush"),
        list,
        ok,
        cancel,
    ];
    for (tab, control) in form.controls.iter_mut().enumerate() {
        control.tab_index = tab as i16;
    }
    with_code(form, code, module)
}

fn with_code(mut form: WorkbookForm, code: &str, module: &str) -> WorkbookForm {
    form.cells = true;
    form.original_source = code.into();
    form.project_modules = vec![
        unit("Module1", ModuleKind::Procedural, module),
        unit("ThisWorkbook", ModuleKind::Procedural, SHEET),
        unit("Application", ModuleKind::Procedural, APPLICATION),
        unit("TestSheet", ModuleKind::Class, TEST_SHEET),
        unit("TestRange", ModuleKind::Class, TEST_RANGE),
    ];
    form
}

/// What the person does.
enum Do {
    /// Types over the whole text of a box, after a click on it if the focus is elsewhere.
    Type(&'static str, &'static str),
    Click(&'static str),
    /// Clicks a row of a list.
    Row(&'static str, i32),
    DoubleClickRow(&'static str, i32),
    /// A key code and its shift state.
    Key(i16, i16),
    Close,
}
use Do::*;

struct Person<'a> {
    form: &'a WorkbookForm,
    session: FormSession,
}

impl Person<'_> {
    fn mouse(&self, kinds: &[&str], name: &str, down: Option<i32>) -> Step {
        let control = self
            .form
            .controls
            .iter()
            .find(|control| control.name == name)
            .unwrap();
        let x = (control.left + 20.0) as i32;
        let y = control.top as i32 + down.unwrap_or(control.height as i32 / 2);
        let mut step = None;
        for kind in kinds {
            step = Some(
                self.session
                    .input(FormInput::Mouse {
                        kind,
                        x,
                        y,
                        button: 1,
                        shift: 0,
                    })
                    .unwrap(),
            );
            if !matches!(step, Some(Step::Form(_))) {
                break;
            }
        }
        step.unwrap()
    }
    fn key(&self, code: i16, shift: i16) -> Step {
        self.session
            .input(FormInput::Key {
                kind: "keydown",
                code,
                shift,
            })
            .unwrap()
    }
    fn act(&self, act: &Do) -> Step {
        const CLICK: [&str; 2] = ["mousedown", "mouseup"];
        match *act {
            Type(name, text) => {
                if self.session.focus().unwrap() != name {
                    self.mouse(&CLICK, name, None);
                }
                self.key(65, 2);
                self.session.input(FormInput::Text(text)).unwrap()
            }
            Click(name) => self.mouse(&CLICK, name, None),
            Row(name, row) => self.mouse(&CLICK, name, Some(6 + 10 * row)),
            DoubleClickRow(name, row) => self.mouse(
                &["mousedown", "mouseup", "dblclick", "mouseup"],
                name,
                Some(6 + 10 * row),
            ),
            Key(code, shift) => self.key(code, shift),
            Close => self.session.input(FormInput::Close).unwrap(),
        }
    }
}

/// Runs `Module1.<entry>` with this input, to its end. The answer is cells A1 to A7.
fn run(form: &WorkbookForm, entry: &str, acts: &[Do]) -> Vec<String> {
    let person = Person {
        form,
        session: FormSession::new(form, Arc::new(StubShaper)).unwrap(),
    };
    let mut step = person.session.start("Module1", entry).unwrap();
    for (at, act) in acts.iter().enumerate() {
        assert!(
            matches!(step, Step::Form(_)),
            "act {at}: {step:?} {:?}",
            cells(&person.session)
        );
        step = person.act(act);
    }
    assert!(matches!(step, Step::Returned(_)), "{step:?}");
    cells(&person.session)
}

fn cells(session: &FormSession) -> Vec<String> {
    match session.start("ThisWorkbook", "AllCells") {
        Ok(Step::Returned(value)) => value
            .as_bstr()
            .unwrap()
            .to_string()
            .lines()
            .map(String::from)
            .collect(),
        other => vec![format!("{other:?}")],
    }
}

const FORM_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Sub UserForm_Initialize()
    ColourList.AddItem "Red"
    ColourList.AddItem "Green"
    ColourList.AddItem "Blue"
    NameLabel.Caption = "Your name"
End Sub
Private Sub NameBox_Change()
    NameLabel.Caption = "Hello " & NameBox.Text
End Sub
Private Sub OkButton_Click()
    With ThisWorkbook.Worksheets(1)
        .Range("A1").Value2 = NameBox.Text
        .Range("A2").Value2 = RushCheck.Value
        If Not IsNull(ColourList.Value) Then .Range("A3").Value2 = ColourList.Value
        .Range("A4").Value2 = NameLabel.Caption
    End With
    Me.Hide
End Sub
Private Sub CancelButton_Click()
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = "cancelled"
    Me.Hide
End Sub
"#;

const EVENTS_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Trail As String
Private Sub Note(ByVal what As String)
    Trail = Trail & what & " "
End Sub
Private Sub Mark(ByVal step As String)
    Trail = Trail & "| " & step & ": "
End Sub
Private Sub UserForm_Initialize()
    Mark "a": CheckBox1.Value = True: CheckBox1.Value = True
    Mark "b": OptionButton2.Value = True
    Mark "b2": OptionButton1.Value = True
    Mark "c": TextBox1.Text = "x": TextBox1.Text = "x": TextBox1.Value = "y"
    Mark "d": ListBox1.AddItem "a": ListBox1.AddItem "b": ListBox1.ListIndex = 1
    Mark "e": ComboBox1.AddItem "p": ComboBox1.Value = "p"
    Mark "e2": ComboBox1.Value = "zz"
    Mark "e3": ComboBox1.Value = "P"
    Mark "f": ListBox1.Value = "a"
    Mark "f2": ListBox1.ListIndex = -1
    Mark "g": ListBox1.ListIndex = 0: ListBox1.Clear
    Mark "g2": ComboBox1.Clear
    Mark "h": CheckBox1.Value = Null
    Mark "h2": CheckBox1.Value = False
    Mark "i": OptionButton1.Value = False
    Mark "j": CommandButton1.Value = True
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = Trail
    ThisWorkbook.Worksheets(1).Range("A2").Value2 = "[" & ComboBox1.Text & "] " & ComboBox1.ListIndex
End Sub
Private Sub CheckBox1_Change(): Note "CheckBox1_Change": End Sub
Private Sub CheckBox1_Click(): Note "CheckBox1_Click": End Sub
Private Sub OptionButton1_Change(): Note "OptionButton1_Change": End Sub
Private Sub OptionButton1_Click(): Note "OptionButton1_Click": End Sub
Private Sub OptionButton2_Change(): Note "OptionButton2_Change": End Sub
Private Sub OptionButton2_Click(): Note "OptionButton2_Click": End Sub
Private Sub TextBox1_Change(): Note "TextBox1_Change": End Sub
Private Sub ListBox1_Change(): Note "ListBox1_Change": End Sub
Private Sub ListBox1_Click(): Note "ListBox1_Click": End Sub
Private Sub ComboBox1_Change(): Note "ComboBox1_Change": End Sub
Private Sub ComboBox1_Click(): Note "ComboBox1_Click": End Sub
Private Sub CommandButton1_Click(): Note "CommandButton1_Click": End Sub
"#;

const LIFE_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub UserForm_Initialize()
    Note "Initialize(" & NameBox.Text & ")"
    NameBox.Text = "set"
End Sub
Private Sub UserForm_Activate()
    Note "Activate"
End Sub
Private Sub UserForm_Terminate()
    Note "Terminate"
End Sub
Private Sub UserForm_Resize()
    Note "Resize" & Me.InsideHeight
End Sub
Private Sub OkButton_Click()
    Me.Height = 200
    Me.Hide
End Sub
Private Sub CancelButton_Click()
    If True Then Unload Me: Note "after-unload(" & NameBox.Text & ")"
End Sub
"#;

const BOUND_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub UserForm_Initialize()
    Note "rows=" & ColourList.ListCount & ":" & ColourList.List(1, 0)
    On Error Resume Next
    ColourList.AddItem "x"
    Note "add=" & Err.Number
    Err.Clear
    ColourList.Clear
    Note "clear=" & Err.Number
    Err.Clear
    ColourList.RowSource = "Nope!A1"
    Note "bad=" & Err.Number & ":" & ColourList.RowSource
    On Error GoTo 0
    ThisWorkbook.Worksheets(1).Range("C11").Value2 = "Teal"
    Note "follow=" & ColourList.List(1, 0)
    Note "name=" & NameBox.Text
    NameBox.Text = "code"
    Note "cell=" & ThisWorkbook.Worksheets(1).Range("D10").Value2
End Sub
Private Sub OkButton_Click()
    Note "typed=" & ThisWorkbook.Worksheets(1).Range("D10").Value2
    Me.Hide
End Sub
"#;

const QUERY_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Asked As Long
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub UserForm_Activate()
    Note "Activate"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Asked = Asked + 1
    Note "QueryClose" & CloseMode
    If Asked = 1 Then Cancel = True
End Sub
Private Sub UserForm_Terminate()
    Note "Terminate"
End Sub
"#;

const FOCUS_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub UserForm_Activate()
    Note "Activate"
End Sub
Private Sub NameBox_Enter()
    Note "Enter"
End Sub
Private Sub NameBox_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    Note "BeforeUpdate"
    If NameBox.Text = "bad" Then Cancel = True
End Sub
Private Sub NameBox_AfterUpdate()
    Note "AfterUpdate"
End Sub
Private Sub NameBox_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Note "Exit"
End Sub
Private Sub RushCheck_Enter()
    Note "RushEnter"
End Sub
Private Sub RushCheck_Click()
    Note "RushClick"
End Sub
Private Sub RushCheck_AfterUpdate()
    Note "RushAfter"
End Sub
Private Sub ColourList_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Note "Dbl" & ColourList.Value
    Me.Hide
End Sub
Private Sub UserForm_Initialize()
    ColourList.AddItem "Red"
    ColourList.AddItem "Green"
End Sub
"#;

const DEAD_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub UserForm_Initialize()
    Note "Initialize(" & NameBox.Text & ")"
End Sub
Private Sub UserForm_Terminate()
    Note "Terminate"
End Sub
Private Sub OkButton_Click()
    Unload Me
    Note "after(" & NameBox.Text & ")"
    NameBox.Text = "written after"
    Note "again(" & NameBox.Text & ")"
    On Error Resume Next
    Dim shown As Boolean
    shown = Me.Visible
    Note "visible=" & Err.Number
End Sub
"#;

const SOURCE_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub NameBox_Change()
    Note "Change(" & NameBox.Text & ":" & ThisWorkbook.Worksheets(1).Range("D10").Value2 & ")"
End Sub
Private Sub NameBox_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    Note "BeforeUpdate(" & ThisWorkbook.Worksheets(1).Range("D10").Value2 & ")"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Note "QueryClose(" & ThisWorkbook.Worksheets(1).Range("D10").Value2 & ")"
End Sub
Private Sub RushCheck_Click()
    ThisWorkbook.Worksheets(1).Range("D10").Value2 = "cell"
End Sub
Private Sub CancelButton_Click()
    Note "Cancel(" & ThisWorkbook.Worksheets(1).Range("D10").Value2 & ")"
End Sub
"#;

const LOAD_CODE: &str = r#"Attribute VB_PredeclaredId = True
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub UserForm_Initialize()
    Note "Initialize"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Note "QueryClose" & CloseMode
    If NameBox.Text = "keep" Then Cancel = True
End Sub
Private Sub UserForm_Terminate()
    Note "Terminate"
End Sub
"#;

const SHOW_ORDER: &str = "Public Sub ShowOrder()\n    OrderForm.Show\n    ThisWorkbook.Worksheets(1).Range(\"A5\").Value2 = \"after\"\nEnd Sub\n";

#[test]
fn typing_and_clicking_runs_the_form_handlers_and_the_macro_goes_on() {
    let form = order_form(FORM_CODE, SHOW_ORDER);
    let cells = run(
        &form,
        "ShowOrder",
        &[
            Type("NameBox", "Ada"),
            Click("RushCheck"),
            Row("ColourList", 1),
            Click("OkButton"),
        ],
    );
    assert_eq!(cells[..5], ["Ada", "TRUE", "Green", "Hello Ada", "after"]);
    let cells = run(
        &form,
        "ShowOrder",
        &[
            Type("NameBox", "Cy"),
            Row("ColourList", 2),
            Click("OkButton"),
        ],
    );
    assert_eq!(cells[..5], ["Cy", "FALSE", "Blue", "Hello Cy", "after"]);
}

#[test]
fn enter_and_escape_press_the_default_and_cancel_buttons() {
    let form = order_form(FORM_CODE, SHOW_ORDER);
    assert_eq!(run(&form, "ShowOrder", &[Key(27, 0)])[0], "cancelled");
    let cells = run(&form, "ShowOrder", &[Type("NameBox", "Bo"), Key(13, 0)]);
    assert_eq!(cells[0], "Bo");
    let cells = run(&form, "ShowOrder", &[Key(79, 4)]);
    assert_eq!(cells[3..5], ["Your name", "after"]);
}

#[test]
fn values_set_from_code_raise_change_and_click() {
    use ControlKind::*;
    let mut form = WorkbookForm::new("UserForm1", 228.0, 150.75);
    form.controls = vec![
        control("CheckBox1", CheckBox, 0.0, "CheckBox1"),
        control("OptionButton1", OptionButton, 18.0, "OptionButton1"),
        control("OptionButton2", OptionButton, 36.0, "OptionButton2"),
        control("TextBox1", TextBox, 54.0, ""),
        control("ListBox1", ListBox, 72.0, ""),
        control("ComboBox1", ComboBox, 90.0, ""),
        control("CommandButton1", CommandButton, 108.0, "OK"),
    ];
    let form = with_code(
        form,
        EVENTS_CODE,
        "Public Sub Go()\n    UserForm1.Show\nEnd Sub\n",
    );
    let expected = [
        "| a: CheckBox1_Change CheckBox1_Click",
        "| b: OptionButton2_Change OptionButton2_Click",
        "| b2: OptionButton2_Change OptionButton1_Change OptionButton1_Click",
        "| c: TextBox1_Change TextBox1_Change",
        "| d: ListBox1_Change ListBox1_Click",
        "| e: ComboBox1_Change ComboBox1_Click",
        "| e2: ComboBox1_Change",
        "| e3: ComboBox1_Change ComboBox1_Click",
        "| f: ListBox1_Change ListBox1_Click",
        "| f2: ListBox1_Change",
        "| g: ListBox1_Change ListBox1_Click ListBox1_Change",
        "| g2: ComboBox1_Change",
        "| h: CheckBox1_Change",
        "| h2: CheckBox1_Change CheckBox1_Click",
        "| i: OptionButton1_Change",
        "| j: CommandButton1_Click ",
    ]
    .join(" ");
    let cells = run(&form, "Go", &[Close]);
    assert_eq!(cells[0], expected);
    assert_eq!(cells[1], "[] -1");
}

#[test]
fn the_close_box_and_unload_me_end_the_form_and_hide_keeps_it() {
    let form = order_form(LIFE_CODE, "Public Sub Twice()\n    OrderForm.Show\n    OrderForm.Show\n    OrderForm.Show\n    OrderForm.Show\nEnd Sub\n");
    let acts = [
        Click("RushCheck"),
        Close,
        Click("OkButton"),
        Close,
        Click("CancelButton"),
    ];
    assert_eq!(
        run(&form, "Twice", &acts)[0],
        "Initialize() Activate Terminate \
         Initialize() Activate Resize171 \
         Activate Terminate \
         Initialize() Activate Terminate after-unload(set) "
    );
}

#[test]
fn row_source_and_control_source_bind_controls_to_cells() {
    let mut form = order_form(BOUND_CODE, "Public Sub Go()\n    With ThisWorkbook.Worksheets(1)\n        .Range(\"C10\").Value2 = \"Red\"\n        .Range(\"C11\").Value2 = \"Green\"\n        .Range(\"C12\").Value2 = \"Blue\"\n        .Range(\"D10\").Value2 = \"Ann\"\n    End With\n    OrderForm.Show\nEnd Sub\n");
    form.controls[3].row_source = "Sheet1!C10:C12".into();
    form.controls[1].control_source = "Sheet1!D10".into();
    assert_eq!(
        run(&form, "Go", &[Type("NameBox", "Bea"), Click("OkButton")])[0],
        "rows=3:Green add=70 clear=-2147467259 bad=380:Sheet1!C10:C12 follow=Teal \
         name=Ann cell=Ann typed=Bea "
    );
}

#[test]
fn a_member_of_an_unloaded_form_loads_it_first() {
    let form = order_form(LIFE_CODE, "Public Sub Go()\n    OrderForm.Tag = \"t\"\n    With ThisWorkbook.Worksheets(1).Range(\"A1\")\n        .Value2 = .Value2 & \"tag(\" & OrderForm.NameBox.Text & \") \"\n    End With\n    OrderForm.Show\nEnd Sub\n");
    assert_eq!(
        run(&form, "Go", &[Close])[0],
        "Initialize() tag(set) Activate Terminate "
    );
}

#[test]
fn a_control_takes_a_value_by_its_default_property() {
    let form = order_form(
        r#"Attribute VB_PredeclaredId = True
Option Explicit
Public Function Own() As String
    NameBox = "abc"
    NameBox = UCase(NameBox)
    Own = NameBox.Text
    Let NameBox = 5
    Own = Own & NameBox
    Me.NameBox = "d"
    Own = Own & NameBox
    RushCheck = True
    Own = Own & RushCheck
End Function
"#,
        r#"Public Function Go() As String
    Go = OrderForm.Own()
    OrderForm.NameBox = "e"
    With OrderForm
        Go = Go & .NameBox
        .NameBox = "f"
    End With
    Go = Go & OrderForm.NameBox.Text
End Function
"#,
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    assert_eq!(
        returned(session.start("Module1", "Go").unwrap()),
        "ABC5dTrueef"
    );
}

fn returned(step: Step) -> String {
    match step {
        Step::Returned(value) => value.as_bstr().unwrap().to_string(),
        other => panic!("{other:?}"),
    }
}

#[test]
fn a_form_is_passed_to_a_byref_parameter() {
    let form = order_form(
        r#"Attribute VB_PredeclaredId = True
Private Function Boxes(OrderForm As UserForm) As Long
    Boxes = OrderForm.Controls.Count
End Function
Public Function Own() As Long
    Own = Boxes(OrderForm)
End Function
"#,
        r#"Private Function Boxes(any As UserForm) As Long
    Boxes = any.Controls.Count
End Function
Public Function Go() As String
    Go = Boxes(OrderForm) & "|" & OrderForm.Own()
End Function
"#,
    );
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    assert_eq!(returned(session.start("Module1", "Go").unwrap()), "6|6");
}

#[test]
fn a_class_hears_a_forms_own_event_and_a_controls() {
    let mut form = order_form(
        r#"Attribute VB_PredeclaredId = True
Public Event Saved(ByVal Number As Long)
Public Sub Save(ByVal Number As Long)
    RaiseEvent Saved(Number)
End Sub
"#,
        r#"Public Function Go() As String
    Dim held As Watcher
    Set held = New Watcher
    Set held.Source = OrderForm
    Set held.Box = OrderForm.NameBox
    OrderForm.Save 3
    OrderForm.NameBox.Text = "Ada"
    Set held.Source = Nothing
    OrderForm.Save 4
    Go = held.Heard
End Function
Public Function Names() As String
    Dim item As Object
    For Each item In OrderForm.Controls
        Names = Names & item.Name & ","
    Next
    For Each item In OrderForm.Sheets.Pages
        Names = Names & item.Caption & ","
    Next
End Function
"#,
    );
    let mut sheets = control("Sheets", ControlKind::MultiPage, 90.0, "");
    sheets.pages = ["One", "Two"]
        .map(|name| PersistedPage {
            name: name.into(),
            caption: name.into(),
            ..Default::default()
        })
        .into();
    form.controls.push(sheets);
    form.project_modules.push(unit(
        "Watcher",
        ModuleKind::Class,
        r#"Public WithEvents Source As OrderForm
Public WithEvents Box As MSForms.TextBox
Public Heard As String
Private Sub Source_Saved(ByVal Number As Long)
    Heard = Heard & "saved " & Number & ";"
End Sub
Private Sub Box_Change()
    Heard = Heard & "typed " & Box.Text & ";"
End Sub
"#,
    ));
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    assert_eq!(
        returned(session.start("Module1", "Go").unwrap()),
        "saved 3;typed Ada;"
    );
    assert_eq!(
        returned(session.start("Module1", "Names").unwrap()),
        "NameLabel,NameBox,RushCheck,ColourList,OkButton,CancelButton,Sheets,One,Two,"
    );
}

#[test]
fn a_failed_macro_ends_its_modeless_form() {
    let form = order_form(LIFE_CODE, "Public Sub Fail()\n    OrderForm.Show vbModeless\n    Err.Raise 1234\nEnd Sub\nPublic Sub Other()\n    ThisWorkbook.Worksheets(1).Range(\"B1\").Value2 = \"other\"\nEnd Sub\n");
    let session = FormSession::new(&form, Arc::new(StubShaper)).unwrap();
    let error = session.start("Module1", "Fail").unwrap_err();
    assert!(error.contains("1234"), "{error}");
    session.start("Module1", "Other").unwrap();
    assert_eq!(cells(&session)[0], "Initialize() ");
}

#[test]
fn query_close_can_keep_the_form_up() {
    let form = order_form(QUERY_CODE, "Public Sub Go()\n    OrderForm.Show\n    ThisWorkbook.Worksheets(1).Range(\"A2\").Value2 = \"after\"\nEnd Sub\n");
    let cells = run(&form, "Go", &[Close, Close]);
    assert_eq!(
        cells[..2],
        ["Activate QueryClose0 QueryClose0 Terminate ", "after"]
    );
}

#[test]
fn focus_runs_enter_exit_and_the_update_events() {
    let form = order_form(FOCUS_CODE, "Public Sub Go()\n    OrderForm.Show\n    ThisWorkbook.Worksheets(1).Range(\"A2\").Value2 = OrderForm.RushCheck.Value\nEnd Sub\n");
    let acts = [
        Type("NameBox", "bad"),
        Click("RushCheck"),
        Click("RushCheck"),
        Click("RushCheck"),
        Type("NameBox", "Ann"),
        Click("RushCheck"),
        DoubleClickRow("ColourList", 1),
    ];
    let cells = run(&form, "Go", &acts);
    assert_eq!(
        cells[..2],
        [
            "Enter Activate BeforeUpdate BeforeUpdate BeforeUpdate BeforeUpdate AfterUpdate Exit \
             RushEnter RushClick RushAfter DblGreen ",
            "TRUE"
        ]
    );
}

#[test]
fn a_handler_goes_on_with_the_form_it_unloaded() {
    let form = order_form(DEAD_CODE, "Public Sub Go()\n    OrderForm.NameBox.Text = \"set before Show\"\n    OrderForm.Show\n    Dim text As String\n    text = OrderForm.NameBox.Text\n    With ThisWorkbook.Worksheets(1).Range(\"A1\")\n        .Value2 = .Value2 & \"macro(\" & text & \")\"\n    End With\nEnd Sub\n");
    assert_eq!(
        run(&form, "Go", &[Click("OkButton")])[0],
        "Initialize() Terminate after(set before Show) again(written after) \
         visible=-2147418105 Initialize() macro()"
    );
}

/// Escape takes the typed text back and raises Change, as Excel answered in oxforms-jbjp.123. DNA
/// Calc's test has no such Change.
#[test]
fn a_control_source_takes_the_text_when_the_focus_leaves() {
    let mut form = order_form(SOURCE_CODE, "Public Sub Go()\n    ThisWorkbook.Worksheets(1).Range(\"D10\").Value2 = \"5\"\n    OrderForm.Show\n    OrderForm.Show\nEnd Sub\n");
    form.controls[1].control_source = "Sheet1!D10".into();
    let acts = [
        Type("NameBox", "57"),
        Key(27, 0),
        Click("RushCheck"),
        Type("NameBox", "77"),
        Close,
        Type("NameBox", "88"),
        Click("OkButton"),
        Close,
    ];
    assert_eq!(
        run(&form, "Go", &acts)[0],
        "Change(57:5) Change(5:5) Cancel(5) Change(cell:cell) Change(77:cell) QueryClose(cell) BeforeUpdate(77) \
         Change(88:77) BeforeUpdate(88) QueryClose(88) "
    );
}

#[test]
fn a_macro_loads_and_unloads_a_form_it_never_shows() {
    let form = order_form(LOAD_CODE, "Public Sub Go()\n    Load OrderForm\n    OrderForm.NameBox.Text = \"keep\"\n    Unload OrderForm\n    With ThisWorkbook.Worksheets(1).Range(\"A1\")\n        .Value2 = .Value2 & OrderForm.NameBox.Text & \" \"\n    End With\n    OrderForm.NameBox.Text = \"go\"\n    Unload OrderForm\n    Dim text As String\n    text = OrderForm.NameBox.Text\n    With ThisWorkbook.Worksheets(1).Range(\"A1\")\n        .Value2 = .Value2 & \"[\" & text & \"]\"\n    End With\nEnd Sub\n");
    assert_eq!(
        run(&form, "Go", &[])[0],
        "Initialize QueryClose1 keep QueryClose1 Terminate Initialize []"
    );
}

#[test]
fn two_live_copies_have_their_own_controls_and_events() {
    let form = order_form(
        FORM_CODE,
        r#"Public Sub Orders()
    Dim first As OrderForm, second As OrderForm
    Set first = New OrderForm
    Set second = New OrderForm
    first.Show vbModeless
    second.Show vbModeless
    first.NameBox.Text = "Ada"
    second.NameBox.Text = "Bo"
    With ThisWorkbook.Worksheets(1)
        .Range("A1").Value2 = first.NameLabel.Caption
        .Range("A2").Value2 = second.NameLabel.Caption
        .Range("A3").Value2 = first.Visible And second.Visible
        .Range("A6").Value2 = UserForms.Count
        Unload first
        .Range("A4").Value2 = second.Visible
        .Range("A7").Value2 = UserForms.Count
        second.NameBox.Text = "Cal"
        .Range("A5").Value2 = second.NameLabel.Caption
    End With
End Sub
"#,
    );
    assert_eq!(
        run(&form, "Orders", &[]),
        [
            "Hello Ada",
            "Hello Bo",
            "TRUE",
            "TRUE",
            "Hello Cal",
            "2",
            "1"
        ]
    );
}

#[test]
fn start_up_position_is_read_and_set() {
    let mut form = order_form(
        r#"Attribute VB_PredeclaredId = True
Private Sub UserForm_Initialize()
    Me.Left = 30
    Me.Top = 40
End Sub
Public Sub Place(ByVal where As Integer)
    StartUpPosition = where
End Sub
"#,
        r#"Private Function Put(ByVal value As Variant) As String
    On Error Resume Next
    OrderForm.StartUpPosition = value
    Put = Err.Number & ":" & OrderForm.StartUpPosition & " "
End Function
Public Sub Go()
    Dim said As String, places As String, where As Integer
    said = OrderForm.StartUpPosition & " " & TypeName(OrderForm.StartUpPosition) & " "
    said = said & Put(-1) & Put(0) & Put(1) & Put(2) & Put(3) & Put(4) & Put("3") & Put(70000)
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = said
    For where = 0 To 3
        Unload OrderForm
        OrderForm.Place where
        OrderForm.Show 0
        places = places & OrderForm.Left & "," & OrderForm.Top & " "
        OrderForm.Hide
        OrderForm.Left = 77
        OrderForm.Show 0
        places = places & OrderForm.Left & "," & OrderForm.Top & " "
        OrderForm.Hide
    Next
    ThisWorkbook.Worksheets(1).Range("A3").Value2 = "at " & places
    Unload OrderForm
    ThisWorkbook.Worksheets(1).Range("A2").Value2 = "" & OrderForm.StartUpPosition
End Sub
"#,
    );
    form.start_up_position = 2;
    let cells = run(&form, "Go", &[]);
    assert_eq!(cells[0], "2 Integer 380:2 0:0 0:1 0:2 0:3 380:3 0:3 6:3 ");
    assert_eq!(cells[1], "2");
}

/// What a file says goes into the form's class as it is, also where it looks like a place to fill in.
#[test]
fn a_caption_and_names_from_a_file_stay_what_they_are() {
    let mut form = WorkbookForm::new("OrderForm", 270.0, 180.0);
    form.caption = "%FORM_NAME% %BUILD%".into();
    let (unit, _) = form.module_and_generated_lines().unwrap();
    assert!(
        unit.source.contains("\"%FORM_NAME% %BUILD%\""),
        "{}",
        unit.source
    );
    for name in ["A B", "A()\nEnd Sub", "", "1st"] {
        form.controls = vec![control(name, ControlKind::Label, 6.0, "")];
        assert!(form.module_and_generated_lines().is_err(), "{name:?}");
    }
}

/// Excel 16.0.20729's form-code.tsv and form-first.tsv: what code changes on a shown form counts as a change by the
/// person, and what it sets before that only for the control that has the focus first.
#[test]
fn a_change_by_code_raises_the_update_events_too() {
    let mut code = r#"Attribute VB_PredeclaredId = True
Public Stopping As Boolean
Private Sub Note(ByVal what As String)
    Dim cell As Object
    Set cell = ThisWorkbook.Worksheets(1).Range("A1")
    cell.Value2 = cell.Value2 & what & " "
End Sub
Private Sub UserForm_Initialize()
    ColourList.AddItem "Red"
    ColourList.AddItem "Green"
    NameBox.Text = "one"
    RushCheck.Value = True
    ColourList.ListIndex = 1
End Sub
"#
    .to_owned();
    for (name, letter) in [("NameBox", "N"), ("RushCheck", "R"), ("ColourList", "C")] {
        code += &format!(
            "Private Sub {name}_Enter()\n    Note \"{letter}.Enter\"\nEnd Sub\n\
             Private Sub {name}_Exit(ByVal Cancel As MSForms.ReturnBoolean)\n    Note \"{letter}.Exit\"\nEnd Sub\n\
             Private Sub {name}_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)\n    Note \"{letter}.Before\"\n    Cancel = Stopping\nEnd Sub\n\
             Private Sub {name}_AfterUpdate()\n    Note \"{letter}.After\"\nEnd Sub\n"
        );
    }
    let module = r#"Private Sub Part()
    With ThisWorkbook.Worksheets(1)
        .Range("A2").Value2 = .Range("A2").Value2 & .Range("A1").Value2 & "| "
        .Range("A1").Value2 = ""
    End With
End Sub
Public Sub Go()
    Dim fault As Long
    With OrderForm
        .Show 0
        Part
        .RushCheck.SetFocus
        .ColourList.SetFocus
        .NameBox.SetFocus
        Part
        .NameBox.Text = "two"
        .RushCheck.SetFocus
        Part
        .RushCheck.Value = False
        .RushCheck.Value = True
        .ColourList.ListIndex = 0
        .ColourList.SetFocus
        Part
        .Hide
        .NameBox.Text = "hidden"
        .Show 0
        .NameBox.SetFocus
        .ColourList.SetFocus
        Part
        .NameBox.Text = "new"
        .Stopping = True
        .NameBox.SetFocus
        On Error Resume Next
        .ColourList.SetFocus
        fault = Err.Number
        On Error GoTo 0
        ThisWorkbook.Worksheets(1).Range("A3").Value2 = fault & " " & .ActiveControl.Name
        .Stopping = False
        .ColourList.SetFocus
        Part
    End With
    Unload OrderForm
End Sub
"#;
    let cells = run(&order_form(&code, module), "Go", &[]);
    let parts: Vec<_> = cells[1].split("| ").map(str::trim).collect();
    assert_eq!(
        parts,
        [
            "N.Enter N.Before N.After",
            "N.Exit R.Enter R.Exit C.Enter C.Exit N.Enter",
            "N.Before N.After N.Exit R.Enter",
            "R.Before R.After R.Exit C.Enter C.Before C.After",
            "C.Exit N.Enter N.Exit C.Enter",
            "C.Exit N.Enter N.Before N.Before N.Before N.After N.Exit C.Enter",
            "",
        ]
    );
    assert_eq!(cells[2], "-2147467259 NameBox");
}
