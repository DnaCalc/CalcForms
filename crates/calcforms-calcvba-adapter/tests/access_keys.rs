//! Access keys on every control that has a documented Accelerator, and the captions a screen reader needs.
mod common;
use common::run_class;

const FORM: &str = r#"Option Explicit
Private F As UserForm
Private R As OxReducer
Private WithEvents Pick As CommandButton
Private WithEvents Bold As CheckBox
Private WithEvents Rows As OptionButtonControl
Private WithEvents Cols As OptionButtonControl
Private WithEvents Pin As ToggleButton
Private Caption1 As Label
Private WithEvents Amount As TextBox
Private Log As String

Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 200
    F.Height = 200
    Set Pick = F.Controls.Add("Forms.CommandButton.1", "Pick")
    Set Bold = F.Controls.Add("Forms.CheckBox.1", "Bold")
    Bold.Caption = "Bold text"
    Bold.Accelerator = "b"
    Set Rows = F.Controls.Add("Forms.OptionButton.1", "Rows")
    Rows.Accelerator = "R"
    Set Cols = F.Controls.Add("Forms.OptionButton.1", "Cols")
    Cols.Accelerator = "C"
    Set Pin = F.Controls.Add("Forms.ToggleButton.1", "Pin")
    Pin.Accelerator = "P"
    Set Caption1 = F.Controls.Add("Forms.Label.1", "Caption1")
    Caption1.Caption = "Amount:"
    Caption1.Accelerator = "A"
    Set Amount = F.Controls.Add("Forms.TextBox.1", "Amount")
    Set R = New OxReducer
    R.Init F
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub

Private Sub Bold_Change()
    Log = Log & "Bold.Change "
End Sub
Private Sub Bold_Click()
    Log = Log & "Bold.Click "
End Sub
Private Sub Rows_Click()
    Log = Log & "Rows.Click "
End Sub
Private Sub Cols_Click()
    Log = Log & "Cols.Click "
End Sub
Private Sub Pin_Click()
    Log = Log & "Pin.Click "
End Sub
Private Sub Amount_Enter()
    Log = Log & "Amount.Enter "
End Sub

Private Function Press(ByVal Letter As String) As String
    Log = ""
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Asc(Letter), 4)
    Press = Letter & ": " & Log & "focus=" & R.FocusName & vbLf
End Function

Public Function Keys() As String
    Dim S As String
    S = R.Dispatch("show", 0, 0, 0, 0)
    S = Press("B") & Press("R") & Press("C") & Press("P") & Press("A")
    Caption1.TabIndex = 6
    S = S & "label last, " & Press("A")
    Bold.Enabled = False
    S = S & "disabled, " & Press("B")
    Keys = S & Bold.Value & " " & Rows.Value & " " & Cols.Value & " " & Pin.Value
End Function

Public Function Captions() As String
    Captions = R.AccessibilitySnapshot
End Function
"#;

#[test]
fn an_access_key_focuses_and_activates_its_control_and_a_label_passes_it_on() {
    assert_eq!(
        run_class(FORM.to_owned(), "AccessKeys", "Keys"),
        "B: Bold.Change Bold.Click focus=Bold\n\
         R: Rows.Click focus=Rows\n\
         C: Cols.Click focus=Cols\n\
         P: Pin.Click focus=Pin\n\
         A: Amount.Enter focus=Amount\n\
         label last, A: focus=Pick\n\
         disabled, B: focus=Pick\n\
         True False True True"
    );
}

#[test]
fn the_accessibility_list_gives_the_caption_a_person_sees() {
    let rows = run_class(FORM.to_owned(), "AccessKeys", "Captions");
    let list = calcforms_pal::accessibility::AccessibilitySnapshot::parse(&rows).unwrap();
    let bold = list.by_name("Bold").unwrap();
    assert_eq!(
        (bold.caption.as_str(), bold.value.as_str()),
        ("Bold text", "False")
    );
    let shown = list.uia_nodes();
    let bold = shown
        .iter()
        .find(|node| node.automation_id == "Bold")
        .unwrap();
    assert_eq!(bold.name, "Bold text");
    let amount = shown
        .iter()
        .find(|node| node.automation_id == "Amount")
        .unwrap();
    assert_eq!(amount.name, "Amount");
}
