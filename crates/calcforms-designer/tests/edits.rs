use calcforms_designer::*;
use calcforms_formfile::*;
use calcvba_office::{OfficeFile, ReadLimits};
use serde_json::json;

fn real() -> Designer {
    let bytes = include_bytes!("../../../fixtures/workbooks/designer/all-controls.xlsm");
    let office = OfficeFile::read(bytes, &ReadLimits::default()).unwrap();
    let (frm, frx) = office.project.form_files("Ev").unwrap();
    Designer::new(FormFile::open(frm.as_bytes(), &frx, true).unwrap())
}
fn reload(d: &Designer) -> Designer {
    let (frm, frx) = d.file.encode().unwrap();
    Designer::new(FormFile::open(&frm, &frx, true).unwrap())
}

#[test]
fn every_kind() {
    let mut d = Designer::new(blank("Example", 240., 180.).unwrap());
    for kind in TOOLS {
        d.command(&json!({"op":"add","kind":kind,"left":6,"top":12}))
            .unwrap();
        d.command(
            &json!({"op":"set","name":format!("{kind}1"),"property":"BackColor","value":255}),
        )
        .unwrap();
        let opened = reload(&d);
        assert_eq!(opened.show().unwrap(), d.show().unwrap());
    }
    assert_eq!(d.file.root.children.len(), 14);
}

#[test]
fn ev() {
    let mut d = real();
    let original = d.file.encode().unwrap();
    let edits = json!([
        {"op":"add","kind":"Frame","name":"Options","left":12,"top":24},
        {"op":"add","kind":"OptionButton","name":"YesChoice","parent":"Options","left":6,"top":12},
        {"op":"add","kind":"OptionButton","name":"NoChoice","parent":"Options","left":6,"top":36},
        {"op":"set","name":"YesChoice","property":"Caption","value":"Oui"},
        {"op":"set","name":"NoChoice","property":"BackColor","value":65535},
        {"op":"tab_order","parent":"Options","names":["NoChoice","YesChoice"]}
    ]);
    let cmds = edits.as_array().unwrap();
    for edit in cmds {
        d.command(edit).unwrap();
        assert_eq!(reload(&d).show().unwrap(), d.show().unwrap())
    }
    let result = d.show().unwrap();
    for _ in cmds {
        d.command(&json!({"op":"undo"})).unwrap()
    }
    assert!(original == d.file.encode().unwrap());
    for _ in cmds {
        d.command(&json!({"op":"redo"})).unwrap()
    }
    assert_eq!(reload(&d).show().unwrap(), result);
}
#[test]
fn move_one() {
    let mut d = real();
    let n = d
        .file
        .root
        .children
        .iter()
        .find(|n| n.kind() == Some(ControlKind::Label))
        .unwrap();
    let name = n.name();
    let (f, o) = d.file.root.records().unwrap();
    d.command(&json!({"op":"move","name":name,"top":31}))
        .unwrap();
    let (after, objects) = reload(&d).file.root.records().unwrap();
    assert_eq!(o, objects);
    assert_eq!(f.len(), after.len());
    let diff = f.iter().zip(&after).filter(|(a, b)| a != b).count();
    assert!((1..=4).contains(&diff));
}
#[test]
fn failed_edit_is_atomic() {
    let mut d = real();
    let file = d.file.clone();
    assert!(d.command(&json!([{"op":"add","kind":"Frame","name":"Example"},{"op":"reparent","name":"Example","parent":"Example"}])).is_err());
    assert!(file == d.file);
}
#[test]
fn pages_in_frame() {
    let mut d = Designer::new(blank("Example", 360., 260.).unwrap());
    for edit in [
        json!({"op":"add","kind":"Frame"}),
        json!({"op":"add","kind":"MultiPage","parent":"Frame1"}),
        json!({"op":"add","kind":"TextBox","parent":"Page2"}),
        json!({"op":"add_page","name":"MultiPage1","caption":"Third"}),
        json!({"op":"rename_page","name":"MultiPage1","index":1,"caption":"Deux"}),
        json!({"op":"move_page","name":"MultiPage1","index":1,"to":0}),
        json!({"op":"delete_page","name":"MultiPage1","index":1}),
    ] {
        d.command(&edit).unwrap();
        d = reload(&d);
    }
    let f = d.file.root.children[0].nested.as_ref().unwrap();
    assert_eq!(
        f.children[0].tab_items().unwrap()[0],
        ("Page2".into(), "Deux".into())
    );
    assert!(d.show().unwrap().to_string().contains("TextBox1"));
}
#[test]
fn format_commands() {
    let mut base = Designer::new(blank("Example", 240., 180.).unwrap());
    for (x, y, w, h) in [(3, 5, 12, 12), (43, 44, 18, 18), (93, 103, 24, 24)] {
        base.command(&json!({"op":"add","kind":"Label","left":x,"top":y,"width":w,"height":h}))
            .unwrap();
    }
    for (action, index, property, expected) in [
        ("lefts", 0, "Left", 93.),
        ("centers", 0, "Left", 99.),
        ("rights", 0, "Left", 105.),
        ("tops", 0, "Top", 103.),
        ("middles", 0, "Top", 109.),
        ("bottoms", 0, "Top", 115.),
        ("width", 0, "Width", 24.),
        ("height", 0, "Height", 24.),
        ("both", 1, "Height", 24.),
        ("align_grid", 1, "Left", 42.),
        ("size_grid", 1, "Width", 18.),
        ("horizontal_equal", 1, "Left", 45.),
        ("vertical_equal", 1, "Top", 51.),
        ("horizontal_remove", 1, "Left", 15.),
        ("vertical_remove", 1, "Top", 17.),
        ("horizontal_increase", 1, "Left", 49.),
        ("vertical_increase", 1, "Top", 50.),
        ("horizontal_decrease", 1, "Left", 37.),
        ("vertical_decrease", 1, "Top", 38.),
        ("center_x", 0, "Left", 57.),
        ("center_y", 0, "Top", 14.375),
        ("arrange_bottom", 2, "Top", 120.75),
        ("arrange_right", 2, "Left", 198.),
    ] {
        let mut d = base.clone();
        d.command(&json!({"op":"format","action":action,"names":["Label1","Label2","Label3"]}))
            .unwrap();
        let actual = d.show().unwrap()["controls"][index][property]
            .as_f64()
            .unwrap();
        assert!(
            (actual - expected).abs() < 0.08,
            "{action} gave {actual}, expected {expected}"
        );
    }
}
#[test]
fn clipboard_is_data_only() {
    let source = real();
    let clip = source.copy(&["Frame1".into()]).unwrap();
    let mut edited = Designer::new(blank("Example", 360., 260.).unwrap());
    for _ in 0..2 {
        edited
            .command(&json!({"op":"paste","source":clip}))
            .unwrap();
    }
    let d = reload(&edited);
    assert_eq!(d.file.root.children[1].name(), "Frame2");
    assert_eq!(
        d.file.root.children[1]
            .nested
            .as_ref()
            .unwrap()
            .children
            .len(),
        2
    );
    assert!(d.file.header.code.trim().is_empty())
}
#[test]
fn event_once() {
    let mut d = Designer::new(blank("Demo", 240., 180.).unwrap());
    d.command(&json!({"op":"add","kind":"TextBox"})).unwrap();
    for _ in 0..2 {
        d.command(&json!({"op":"event","name":"TextBox1"})).unwrap();
    }
    assert_eq!(
        d.file
            .header
            .code
            .matches("Private Sub TextBox1_Change()")
            .count(),
        1
    );
}
#[test]
fn folder_project() {
    let bytes = include_bytes!("../../../fixtures/workbooks/designer/all-controls.xlsm");
    let office = OfficeFile::read(bytes, &ReadLimits::default()).unwrap();
    let dir = std::path::Path::new("../../target").join(format!(
        "w012-project-{}",
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos()
    ));
    let project = office.project.export_folder(&dir).unwrap();
    let mut edited = real();
    edited
        .command(&json!({"op":"add","kind":"Label","name":"Added"}))
        .unwrap();
    for file in [edited.file, blank("NewForm", 240., 180.).unwrap()] {
        let (frm, frx) = file.encode().unwrap();
        std::fs::write(dir.join(format!("{}.frm", file.header.name)), frm).unwrap();
        std::fs::write(dir.join(format!("{}.frx", file.header.name)), frx).unwrap();
    }
    let xml = std::fs::read_to_string(&project).unwrap();
    std::fs::write(&project,xml.replacen("</ItemGroup>","<FormModule Include=\"NewForm.frm\"><StreamName>NewForm</StreamName></FormModule></ItemGroup>",1)).unwrap();
    let result = calcvba_office::Project::from_folder(project).unwrap();
    for name in ["Ev", "NewForm"] {
        let (frm, frx) = result.form_files(name).unwrap();
        let form = FormFile::open(frm.as_bytes(), &frx, true).unwrap();
        assert_eq!(form.header.name, name);
        if name == "Ev" {
            assert!(form.root.children.iter().any(|n| n.name() == "Added"))
        }
    }
}
