use calcforms_formfile::*;
use calcvba_office::{OfficeFile, ReadLimits};
use std::{fs, path::Path};

fn check(frm: &[u8], frx: &[u8], project: bool) {
    let file = FormFile::open(frm, frx, project).unwrap();
    let (a, b) = file.encode().unwrap();
    assert_eq!(frm, a);
    assert!(frx == b);
}

fn fixtures(dir: &Path) -> usize {
    let mut count = 0;
    for item in fs::read_dir(dir).unwrap() {
        let path = item.unwrap().path();
        if path.is_dir() {
            count += fixtures(&path);
            continue;
        }
        match path.extension().and_then(|s| s.to_str()) {
            Some("frx") => {
                eprintln!("{}", path.display());
                check(
                    &fs::read(path.with_extension("frm")).unwrap(),
                    &fs::read(path).unwrap(),
                    false,
                );
                count += 1;
            }
            Some("xlsm") => {
                let file =
                    OfficeFile::read(&fs::read(&path).unwrap(), &ReadLimits::default()).unwrap();
                for module in &file.project.modules {
                    if module.kind == calcvba_office::ModuleKind::Form {
                        let (frm, frx) = file.project.form_files(&module.name).unwrap();
                        eprintln!("{} {}", path.display(), module.name);
                        check(frm.as_bytes(), &frx, true);
                        count += 1;
                    }
                }
            }
            _ => {}
        }
    }
    count
}
#[test]
fn exports() {
    assert_eq!(fixtures(Path::new("../../fixtures/workbooks")), 12);
    assert_eq!(fixtures(Path::new("../../fixtures/forms-persistence")), 3);
    assert_eq!(fixtures(Path::new("templates")), 2);
}

const SMALL: &[u8] = include_bytes!("../templates/Blank.frx");
const FORM: &[u8] = include_bytes!("../templates/Blank.frm");
#[test]
fn encodings() {
    let mut header = Header::parse(FORM, false).unwrap();
    header.set("Caption", "\"Café\"").unwrap();
    let cp = header.encode().unwrap();
    assert!(cp.contains(&233));
    check(&cp, SMALL, false);
    header.set("Caption", "\"東\"").unwrap();
    assert!(header.encode().is_err());
    let mut header = Header::parse(FORM, true).unwrap();
    header.set("Caption", "\"東\"").unwrap();
    check(&header.encode().unwrap(), SMALL, false);
}
#[test]
fn damage() {
    for n in 0..SMALL.len() {
        assert!(FormFile::open(FORM, &SMALL[..n], false).is_err())
    }
    let mut seed = 0x1200_u32;
    for _ in 0..10000 {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        let mut data = SMALL.to_vec();
        data[seed as usize % SMALL.len()] ^= 1 << (seed >> 29);
        if let Ok(file) = FormFile::open(FORM, &data, false) {
            assert!(file.encode().unwrap().1 == data)
        }
    }
}

#[test]
fn templates() {
    let file = FormFile::open(
        include_bytes!("../templates/Samples.frm"),
        include_bytes!("../templates/Samples.frx"),
        false,
    )
    .unwrap();
    assert_eq!(file.root.children.len(), 14);
    let pages = file.root.children[1].nested.as_ref().unwrap();
    assert_eq!(page_ids(&pages.streams["x"]).unwrap(), [4, 5]);
}
