//! Runtime projections and binary codecs live together in calcforms-formfile.
pub use calcforms_formfile::*;

#[cfg(test)]
mod tests {
    use super::*;
    use calcvba_office::{OfficeFile, ReadLimits};
    use std::{io::Cursor, path::Path};

    /// The records of the controls that Excel saved in a form, with their kinds.
    fn saved_records() -> Vec<(ControlKind, Vec<u8>)> {
        let file = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../fixtures/workbooks/designer/all-controls.xlsm");
        let file = std::fs::read(file).unwrap();
        let office = OfficeFile::read(&file, &ReadLimits::default()).unwrap();
        // The designer file has a header before its compound file.
        let designer = office.project.form_files("Ev").unwrap().1;
        let start = designer
            .windows(4)
            .position(|bytes| bytes == [0xd0, 0xcf, 0x11, 0xe0])
            .unwrap();
        let mut storage = cfb::CompoundFile::open(Cursor::new(&designer[start..])).unwrap();
        let mut records = Vec::new();
        let mut storages = vec![Path::new("/").to_path_buf()];
        while let Some(path) = storages.pop() {
            let sites = form_control(&stream(&mut storage, &path.join("f")).unwrap())
                .unwrap()
                .1;
            let objects = stream(&mut storage, &path.join("o")).unwrap_or_default();
            let mut objects = Bytes::new(&objects);
            for site in sites {
                if site.flags & 1 << 4 == 0 {
                    storages.push(child(&storage, &path, &site).unwrap());
                    continue;
                }
                let data = objects.take(site.size).unwrap().to_vec();
                let kind = ControlKind::cached(site.class).unwrap_or(ControlKind::TextBox);
                let mut control = PersistedControl::new(site.name, kind);
                embedded(&data, &mut control).unwrap();
                records.push((control.kind, data));
            }
        }
        records
    }

    fn read(kind: ControlKind, data: &[u8]) -> PersistedControl {
        let mut control = PersistedControl::new("C".into(), kind);
        embedded(data, &mut control).unwrap();
        control
    }

    fn set(properties: &[(&str, &str)]) -> Vec<(String, String)> {
        let own = |(name, value): &(&str, &str)| (name.to_string(), value.to_string());
        properties.iter().map(own).collect()
    }

    #[test]
    fn excels_records_are_written_as_they_were_and_with_changes() {
        let records = saved_records();
        assert!(records.len() > 10, "{}", records.len());
        for (kind, data) in records {
            let (wide, layout) = layout(kind).unwrap();
            let mut bytes = Bytes::new(&data);
            let record = bytes.record(0x0200, wide, layout).unwrap();
            assert_eq!(
                record.write(0x0200, wide, layout).unwrap(),
                data[..bytes.at],
                "{kind:?}"
            );
            let before = read(kind, &data);
            let mut same = vec![("Caption", before.caption.as_str())];
            if !before.value.is_empty() {
                same.push(("Value", &before.value));
            }
            assert_eq!(
                rewritten(&data, kind, &set(&same)).unwrap(),
                None,
                "{kind:?}"
            );

            for value in ["1", "A longer Größe", "日本\r\nline", ""] {
                let text = matches!(kind, ControlKind::TextBox | ControlKind::ComboBox);
                if !text && value != "1" {
                    continue;
                }
                let changes = set(&[
                    ("Enabled", "0"),
                    ("BackColor", "255"),
                    ("Caption", "New €"),
                    ("Value", value),
                ]);
                let after = rewritten(&data, kind, &changes).unwrap().unwrap();
                let mut expected = before.clone();
                expected.enabled = false;
                expected.back_color = Some(255);
                if kind.is_check()
                    || matches!(kind, ControlKind::Label | ControlKind::CommandButton)
                {
                    expected.caption = "New €".into();
                }
                if !matches!(
                    kind,
                    ControlKind::Label | ControlKind::CommandButton | ControlKind::Image
                ) {
                    expected.value = value.into();
                }
                let mut now = read(kind, &after);
                if kind.is_morph() && !kind.is_check() {
                    // The record has room for a caption that these do not show.
                    now.caption.clone_from(&expected.caption);
                }
                assert_eq!(now, expected, "{kind:?}");
            }
        }
    }

    #[test]
    fn a_font_and_a_size_are_written_between_what_stays() {
        for (kind, data) in saved_records() {
            let before = read(kind, &data);
            let changes = set(&[("Font", "12.5 7 700 Segoe UI"), ("Place", "5 6.25 144 36")]);
            let after = rewritten(&data, kind, &changes).unwrap().unwrap();
            assert_eq!(rewritten(&after, kind, &changes).unwrap(), None);
            let mut expected = before.clone();
            (expected.width, expected.height) = (144.0, 36.0);
            if kind.has_font() {
                expected.font_name = "Segoe UI".into();
                expected.font_size = 12.5;
                expected.bold = true;
                expected.italic = true;
                expected.underline = true;
            }
            assert_eq!(read(kind, &after), expected, "{kind:?}");
            let (width, height) = (before.width, before.height);
            let size = format!("0 0 {width} {height}");
            assert_eq!(
                rewritten(&data, kind, &set(&[("Place", &size)])).unwrap(),
                None
            );
        }
    }

    #[test]
    fn a_control_without_a_record_gets_one() {
        use ControlKind as K;
        for kind in [
            K::Label,
            K::TextBox,
            K::ListBox,
            K::ComboBox,
            K::CheckBox,
            K::OptionButton,
        ]
        .into_iter()
        .chain([
            K::ToggleButton,
            K::CommandButton,
            K::SpinButton,
            K::ScrollBar,
            K::Image,
            K::TabStrip,
        ]) {
            let data = new_record(kind, (72.0, 18.0)).unwrap();
            let changes = set(&[("ForeColor", "7"), ("Value", "1")]);
            let data = rewritten(&data, kind, &changes).unwrap().unwrap_or(data);
            let control = read(kind, &data);
            assert_eq!(
                (control.kind, control.width, control.height),
                (kind, 72.0, 18.0)
            );
            let has_value = !matches!(kind, K::Label | K::CommandButton | K::Image);
            assert_eq!(control.value, if has_value { "1" } else { "" }, "{kind:?}");
        }
    }
}
