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
