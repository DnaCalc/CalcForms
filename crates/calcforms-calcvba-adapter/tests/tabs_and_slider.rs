//! `CalcFormsExtra.SheetTabs`, a workbook's sheets side by side, and `CalcFormsExtra.Slider`, a value on a line.
mod common;
use calcforms_calcvba_adapter::extra;
use common::{call_text, runtime_with};
use std::sync::Arc;

/// Both controls stand at the top left of the form, where a pixel is a point.
const FORM: &str = r#"Option Explicit
Private F As UserForm
Private R As OxReducer
Private WithEvents Sheets As SheetTabs
Private WithEvents Zoom As Slider
Private Log As String

Private Sub Sheets_Click(ByVal Index As Long, ByVal Shift As Integer)
    Log = Log & "click" & Index & "/" & Shift & " "
End Sub
Private Sub Sheets_DblClick(ByVal Index As Long)
    Log = Log & "double" & Index & " "
End Sub
Private Sub Sheets_RightClick(ByVal Index As Long, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Log = Log & "right" & Index & "@" & X & "," & Y & " "
End Sub
Private Sub Sheets_AddNew(ByVal Shift As Integer)
    Log = Log & "new "
End Sub
Private Sub Sheets_Move(ByVal Index As Long, ByVal Before As Long, ByVal Copies As Boolean)
    Log = Log & IIf(Copies, "copy", "move") & Index & ">" & Before & " "
End Sub
Private Sub Sheets_Scroll()
    Log = Log & "scroll" & Sheets.ScrollLeft & " "
End Sub
Private Sub Zoom_Change()
    Log = Log & "change" & Zoom.Value & " "
End Sub
Private Sub Zoom_Accepted()
    Log = Log & "accepted" & Zoom.Value & " "
End Sub

Private Sub CalcFormsHostRender()
    F.Render 96, 96
End Sub
Private Sub CalcFormsHostPerformInitialize()
End Sub
Private Sub CalcFormsHostBuild()
    Set F = New UserForm
    F.Width = 420
    F.Height = 100
    Set R = New OxReducer
    R.Init F
End Sub
Private Sub Show(ByVal Control As IOxControl, ByVal Name As String)
    Dim Ignored As String
    F.Controls.AddControl Control, Name
    Ignored = R.Dispatch("show", 0, 0, 0, 0)
    F.Render 96, 96
End Sub
Private Sub Fill(ByVal Count As Long)
    Dim I As Long
    Sheets.Clear
    For I = 1 To Count
        Sheets.AddTab "key" & I, "Sheet" & I
    Next I
End Sub
Private Sub MakeTabs(ByVal Count As Long, ByVal Wide As Single)
    Set Sheets = New SheetTabs
    Fill Count
    Sheets.Active = 0
    Show Sheets, "Sheets"
    Sheets.Width = Wide
    Sheets.Height = 18
    F.Render 96, 96
End Sub
Private Sub MakeZoom()
    Set Zoom = New Slider
    Zoom.SetRange 10, 400
    Zoom.Middle = 100
    Zoom.SmallChange = 10
    Zoom.Value = 100
    Show Zoom, "Zoom"
    ' The thumb's middle goes from 2.25 to 102.25.
    Zoom.Width = 104.5
    Zoom.Height = 12
    F.Render 96, 96
    Log = ""
End Sub
Private Function Took() As String
    Took = Log & "| "
    Log = ""
End Function
Private Function Key(ByVal Code As Integer, Optional ByVal Shift As Long) As String
    Dim Ignored As String
    Ignored = R.DispatchKey("keydown", Code, Shift)
    Ignored = R.DispatchKey("keyup", Code, Shift)
    F.Render 96, 96
    Key = Took
End Function
Private Function Mouse(ByVal Kind As String, ByVal X As Long, Optional ByVal Shift As Long, Optional ByVal Button As Long = 1) As String
    Dim Ignored As String
    Ignored = R.Dispatch(Kind, X, 6, Button, Shift)
    F.Render 96, 96
    Mouse = Took
End Function
Private Function Middle(ByVal Index As Long) As Long
    Middle = Sheets.TabLeft(Index) + Sheets.TabWidth(Index) / 2
End Function

Public Function Presses() As String
    MakeTabs 3, 300
    Sheets.TabEnabled(2) = False
    Presses = Mouse("mousedown", Middle(1)) & Mouse("mouseup", Middle(1)) & Mouse("mousedown", Middle(0), 2) & Mouse("mouseup", Middle(0), 2)
    Presses = Presses & Mouse("mousedown", Middle(2)) & Mouse("mouseup", Middle(2)) & Mouse("mousedown", Middle(2), 0, 2) & Mouse("mouseup", Middle(2), 0, 2)
    Presses = Presses & Mouse("dblclick", Middle(1)) & Mouse("mouseup", Middle(1))
    Presses = Presses & Mouse("mousedown", Sheets.TabLeft(2) + Sheets.TabWidth(2) + 8) & Mouse("mouseup", 0) & Mouse("mousedown", 290, 0, 2)
End Function
Public Function Widths() As String
    Dim Alone As Single
    MakeTabs 3, 300
    Alone = Sheets.TabWidth(1)
    Sheets.AddMark 1, "1", &HFF
    Sheets.AddMark 1, "2", &HFF00
    F.Render 96, 96
    Widths = (Sheets.TabWidth(1) > Alone) & " " & (Sheets.TabLeft(2) = Sheets.TabLeft(1) + Sheets.TabWidth(1)) & " "
    Sheets.ClearMarks 1
    F.Render 96, 96
    Widths = Widths & (Sheets.TabWidth(1) = Alone) & " "
    Sheets.TabCaption(1) = "A much longer name"
    F.Render 96, 96
    Widths = Widths & (Sheets.TabWidth(1) > Alone)
End Function
Public Function Drags() As String
    MakeTabs 4, 400
    ' One place on is where it is; past the next tab's middle it moves. The owner fills the tabs anew at the press.
    Drags = Mouse("mousedown", Middle(0))
    Fill 4
    F.Render 96, 96
    Drags = Drags & Mouse("mousemove", Middle(1) - 2) & Mouse("mouseup", Middle(1) - 2)
    Drags = Drags & Mouse("mousedown", Middle(0)) & Mouse("mousemove", Middle(2) + 2) & Mouse("mouseup", Middle(2) + 2)
    Drags = Drags & Mouse("mousedown", Middle(3)) & Mouse("mousemove", 2, 2) & Mouse("mouseup", 2, 2)
    Drags = Drags & Mouse("mousedown", Middle(3)) & Mouse("mousemove", 2) & Key(27) & Mouse("mouseup", 2)
    Sheets.CanMove = False
    Drags = Drags & Mouse("mousedown", Middle(3)) & Mouse("mousemove", 2) & Mouse("mouseup", 2)
End Function
Public Function Scrolls() As String
    Dim Wide As Single
    MakeTabs 10, 200
    Wide = Sheets.TabWidth(0)
    ' The right arrow brings the next tab to the left end; held, it goes on.
    Scrolls = Mouse("mousedown", 20) & R.RepeatDelay & " " & Mouse("repeat", 20) & Mouse("mouseup", 20) & R.RepeatDelay & " "
    Scrolls = Replace(Scrolls, CStr(Wide), "W") & (Sheets.ScrollLeft = Sheets.TabWidth(0) + Sheets.TabWidth(1)) & " "
    Took
    Sheets.InView = 9
    F.Render 96, 96
    Scrolls = Scrolls & (Abs(Sheets.TabLeft(9) + Sheets.TabWidth(9) - (200 - 19.5)) < 0.1) & Sheets.InView & " "
    Sheets.InView = 0
    F.Render 96, 96
    Scrolls = Scrolls & Sheets.ScrollLeft & " " & Sheets.TabLeft(0) & " "
    ' A tab that is dragged to the end brings the ones beyond it.
    Took
    Mouse "mousedown", Middle(0)
    Mouse "mousemove", 210
    Scrolls = Scrolls & Mouse("repeat", 210) & Mouse("repeat", 210) & Mouse("mousemove", 100)
    Mouse "mouseup", 2000
    ' With Ctrl to the end, and all the way back.
    Mouse "mousedown", 20, 2
    Mouse "mouseup", 20, 2
    Scrolls = Scrolls & (Abs(Sheets.TabLeft(9) + Sheets.TabWidth(9) - (200 - 19.5)) < 0.1) & " "
    Scrolls = Scrolls & Mouse("mousedown", 5, 2)
End Function
Public Function TabKeys() As String
    MakeTabs 4, 400
    Sheets.TabEnabled(1) = False
    TabKeys = Key(39) & Key(13) & Key(35) & Key(32) & Key(36) & Key(93)
End Function
Public Function ZoomMouse() As String
    MakeZoom
    ' Without a move nothing changes. The middle mark holds the thumb.
    ZoomMouse = Mouse("mousedown", 52) & Mouse("mouseup", 52) & Mouse("mousedown", 53) & Mouse("mousemove", 77)
    Zoom.Value = 50
    ZoomMouse = ZoomMouse & Mouse("mousemove", 103) & Mouse("mousemove", 54) & Mouse("mousemove", 20) & Mouse("mouseup", 20)
    ZoomMouse = ZoomMouse & Mouse("mousedown", 90) & Key(27) & Mouse("mouseup", 90)
End Function
Public Function ZoomKeys() As String
    MakeZoom
    ZoomKeys = Key(39) & Key(37) & Key(34) & Key(36) & Key(36) & Key(35)
    On Error Resume Next
    Zoom.Value = 500
    ZoomKeys = ZoomKeys & Err.Number & " " & Zoom.Middle
End Function

Public Function Look(ByVal Flat As Boolean) As String
    Dim Narrow As New SheetTabs, I As Long
    If Flat Then OxUseLook "15921906,16777215,2105376,6316128,12829635,1987894,16777215,16777215,14742015,30"
    MakeTabs 6, 400
    Sheets.TabColor(1) = RGB(192, 0, 0)
    Sheets.TabLightText(1) = True
    Sheets.TabColor(2) = RGB(255, 217, 102)
    Sheets.TabColor(0) = RGB(112, 173, 71)
    Sheets.TabSelected(3) = True
    Sheets.TabInSpan(4) = True
    Sheets.TabEnabled(5) = False
    Sheets.AddMark 3, "1", RGB(0, 112, 192)
    Sheets.AddMark 3, "2", RGB(192, 0, 192)
    For I = 1 To 9
        Narrow.AddTab CStr(I), "Region " & I
    Next I
    Narrow.Active = 4
    F.Controls.AddControl Narrow, "Narrow"
    Narrow.Top = 30
    Narrow.Width = 220
    Narrow.Height = 18
    Narrow.InView = 4
    Set Zoom = New Slider
    Zoom.SetRange 10, 400
    Zoom.Middle = 100
    Zoom.Value = 140
    F.Controls.AddControl Zoom, "Zoom"
    Zoom.Top = 33
    Zoom.Left = 260
    Zoom.Width = 90
    Zoom.Height = 12
    F.Render 96, 96
    Mouse "mousedown", Middle(0)
    Mouse "mousemove", Middle(3) + 3, 2
    F.Repaint
    F.Render 96, 96
    Look = "ok"
End Function
"#;

fn form(
    shaper: calcforms_calcvba_adapter::surface::SharedShaper,
) -> (
    calcforms_calcvba_adapter::runtime::OxRuntime,
    Arc<calcforms_calcvba_adapter::surface::SurfaceFactory>,
) {
    let mut modules = extra::project().modules;
    for module in &mut modules {
        module.attributes.vb_exposed = false;
        module.attributes.vb_creatable = false;
    }
    runtime_with(modules, FORM.into(), "Bars", shaper)
}

fn answer(member: &str) -> String {
    let (mut form, _) = form(Arc::new(calcforms_pal::scene::StubShaper));
    call_text(&mut form, member, vec![])
}

#[test]
fn a_press_on_a_tab_is_told_with_its_number() {
    assert_eq!(
        answer("Presses"),
        "click1/0 | | click0/2 | | | | right2@105,6 | | double1 | | new | | right-1@290,6 | "
    );
}

#[test]
fn a_tab_is_as_wide_as_its_texts() {
    assert_eq!(answer("Widths"), "True True True True");
}

#[test]
fn a_dragged_tab_goes_where_it_is_dropped() {
    assert_eq!(answer("Drags"), "click0/0 | | | click0/0 | | move0>3 | click3/0 | | copy3>0 | click3/0 | | | | click3/0 | | | ");
}

#[test]
fn tabs_that_do_not_fit_scroll() {
    assert_eq!(
        answer("Scrolls"),
        "scrollW | 50 scroll84 | | 0 True True-1 0 27 scroll18 | scroll36 | | True scroll0 | "
    );
}

#[test]
fn the_keys_go_over_the_tabs() {
    assert_eq!(
        answer("TabKeys"),
        "| click2/0 | | click3/0 | | right0@0,0 | "
    );
}

#[test]
fn the_thumb_tells_each_step_and_the_release() {
    assert_eq!(answer("ZoomMouse"), "| | | change240 | change400 | change100 | change40 | accepted40 | change330 | change40 | | ");
}

#[test]
fn the_keys_change_the_value() {
    assert_eq!(answer("ZoomKeys"), "change110 accepted110 | change100 accepted100 | change90 accepted90 | change10 accepted10 | | change400 accepted400 | 380 100");
}

/// Pictures to look at: `CALCFORMS_PICTURES=<folder> cargo test --test tabs_and_slider`.
#[test]
fn pictures_of_the_tabs_and_the_slider() {
    let Some(folder) = std::env::var_os("CALCFORMS_PICTURES") else {
        return;
    };
    let Ok(font) = calcforms_pal_win::load_ui_font() else {
        return;
    };
    let id = calcforms_pal::scene::FontId(1);
    for (look, flat) in [("classic", false), ("flat", true)] {
        let shaper = calcforms_pal_win::AbGlyphShaper::new(id, font.clone());
        let (mut form, surface) = form(Arc::new(shaper));
        let mut fonts = calcforms_pal_win::FontTable::new();
        fonts.add(id, font.clone());
        let flat = calcvba_runtime::variant::Variant::from_bool(flat);
        assert_eq!(call_text(&mut form, "Look", vec![flat]), "ok");
        let scene = surface.snapshot().unwrap().scene.unwrap();
        let path = std::path::Path::new(&folder).join(format!("tabs-{look}.png"));
        calcforms_pal_win::render_scene_to_png(&scene, 1260, 240, &fonts, &path).unwrap();
    }
}
