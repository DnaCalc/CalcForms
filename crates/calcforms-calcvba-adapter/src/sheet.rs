//! The ActiveX controls of a worksheet. The sheet's own class module holds each one as a
//! `Public WithEvents` variable, so `Sheet1.CheckBox1`, `Me.CheckBox1` and `CheckBox1_Click` are
//! ordinary VBA. One `MSForms.UserForm` for each sheet, which no window shows, is their container.

use crate::designer::{embedded, stream, ControlKind, PersistedControl};
use crate::office::{literal, valid_name, WorkbookForm};
use calcvba_symbol::manifest::{ModuleAttributes, ModuleKind, ModuleUnit};
use std::{io::Cursor, path::Path};

type Result<T> = std::result::Result<T, String>;

/// The module with the procedures that the host calls.
pub const SHEET_CONTROLS_MODULE: &str = "CalcFormsSheetControls";
/// Makes every sheet's controls that are not there yet, and brings the others up to date with their
/// cells: the host calls it before each macro.
pub const BUILD_SHEET_CONTROLS: &str = "CalcFormsHostBuildSheets";
/// The control `Name` on the sheet whose module is `Sheet`, or Nothing.
pub const FIND_SHEET_CONTROL: &str = "CalcFormsHostSheetControl";

/// The classes that a sheet can hold, by the start of their class ID.
const CLASSES: [(&str, ControlKind); 12] = [
    ("978C9E23-D4B0-11CE-BF2D-00AA003F40D0", ControlKind::Label),
    ("8BD21D10-EC42-11CE-9E0D-00AA006002F3", ControlKind::TextBox),
    ("8BD21D20-EC42-11CE-9E0D-00AA006002F3", ControlKind::ListBox),
    (
        "8BD21D30-EC42-11CE-9E0D-00AA006002F3",
        ControlKind::ComboBox,
    ),
    (
        "8BD21D40-EC42-11CE-9E0D-00AA006002F3",
        ControlKind::CheckBox,
    ),
    (
        "8BD21D50-EC42-11CE-9E0D-00AA006002F3",
        ControlKind::OptionButton,
    ),
    (
        "8BD21D60-EC42-11CE-9E0D-00AA006002F3",
        ControlKind::ToggleButton,
    ),
    (
        "D7053240-CE69-11CD-A777-00DD01143C57",
        ControlKind::CommandButton,
    ),
    (
        "79176FB0-B7F2-11CE-97EF-00AA006D2776",
        ControlKind::SpinButton,
    ),
    (
        "DFD181E0-5E2F-11CE-A449-00AA004A803D",
        ControlKind::ScrollBar,
    ),
    ("4C599241-6926-101B-9992-00000B65C6F9", ControlKind::Image),
    (
        "EAE50EB0-4A62-11CE-BED6-00AA00611080",
        ControlKind::TabStrip,
    ),
];

/// The control that the file saved with the class ID `class` and the state `data`, or `None` where
/// CalcForms has no such class or a sheet can't hold it. `data` is the part that Excel keeps for the
/// control (`xl/activeX/activeX1.bin`): the class ID and the control's record (MS-OFORMS 2.2.1 to
/// 2.2.9), or a compound file with the record in `contents`. A control without it has the defaults.
pub fn read_control(
    name: &str,
    class: &str,
    data: Option<&[u8]>,
) -> Option<Result<PersistedControl>> {
    let class = class.trim_matches(['{', '}']);
    let (id, kind) = CLASSES
        .into_iter()
        .find(|(id, _)| id.eq_ignore_ascii_case(class))?;
    let mut control = PersistedControl::new(name.into(), kind);
    let Some(data) = data.filter(|data| !data.is_empty()) else {
        return Some(Ok(control));
    };
    let read = || {
        let stored;
        let data = if data.starts_with(&[0xd0, 0xcf, 0x11, 0xe0]) {
            let mut storage =
                cfb::CompoundFile::open(Cursor::new(data)).map_err(|error| error.to_string())?;
            stored = stream(&mut storage, Path::new("/contents"))?;
            &stored
        } else {
            data
        };
        let record = data.strip_prefix(&class_bytes(id)[..]).unwrap_or(data);
        if !record.is_empty() {
            embedded(record, &mut control)?;
        }
        if control.kind != kind {
            return Err("its record is of another class".into());
        }
        Ok(control)
    };
    Some(read().map_err(|error: String| format!("{name}: {error}")))
}

/// A class ID as a file has it: three little-endian numbers, then eight bytes.
fn class_bytes(id: &str) -> [u8; 16] {
    let digits: Vec<_> = id.bytes().filter(|byte| *byte != b'-').collect();
    let mut bytes = [0; 16];
    for (byte, pair) in bytes.iter_mut().zip(digits.chunks(2)) {
        let pair = std::str::from_utf8(pair).expect("a class ID is ASCII");
        *byte = u8::from_str_radix(pair, 16).expect("a class ID is hexadecimal");
    }
    bytes[..4].reverse();
    bytes[4..6].reverse();
    bytes[6..8].reverse();
    bytes
}

/// The controls of one sheet.
pub struct SheetControls {
    /// The name of the sheet's class module.
    pub module: String,
    /// With each control's place on the sheet, its LinkedCell as `control_source` and its
    /// ListFillRange as `row_source`.
    pub controls: Vec<PersistedControl>,
}

impl SheetControls {
    /// The declarations that the sheet's module gets, and the procedures.
    pub fn members(&self) -> Result<(String, String)> {
        let mut form = WorkbookForm::new(&self.module, 0.0, 0.0);
        form.controls = self.controls.clone();
        form.cells = true;
        if let Some(bad) = form
            .controls
            .iter()
            .find(|control| !valid_name(&control.name))
        {
            return Err(format!("invalid control name {:?}", bad.name));
        }
        let (mut declarations, mut build) = (String::new(), String::new());
        form.build_controls(&mut declarations, &mut build)?;
        // A linked cell takes a value that code sets at once; a form's takes only the person's.
        for control in form
            .controls
            .iter()
            .filter(|control| !control.control_source.is_empty())
        {
            build.push_str(&format!("    {}.Core.CellAtOnce = True\n", control.name));
        }
        declarations.push_str("Private WithEvents CalcFormsHostForm As MSForms.UserForm\n");
        let procedures = include_str!("../../../vba/calcforms/runtime/SheetControls.vba")
            .replace("%NAME%", &literal(&self.module))
            .replace("%BUILD%\n", &build);
        Ok((declarations, procedures))
    }
}

/// The module that finds the controls of all sheets for the host.
pub fn sheet_controls_module(sheets: &[SheetControls]) -> ModuleUnit {
    let mut build = String::new();
    let mut find = String::new();
    for sheet in sheets {
        let module = &sheet.module;
        build.push_str(&format!("    {module}.CalcFormsHostBuildControls\n"));
        find.push_str(&format!(
            "    Case LCase$({name}): Set {FIND_SHEET_CONTROL} = {module}.CalcFormsHostControl(Name)\n",
            name = literal(module)
        ));
    }
    ModuleUnit {
        module_name: SHEET_CONTROLS_MODULE.into(),
        module_kind: ModuleKind::Procedural,
        attributes: ModuleAttributes::named(SHEET_CONTROLS_MODULE),
        source: format!(
            "Option Explicit\nPublic Sub {BUILD_SHEET_CONTROLS}()\n{build}End Sub\n\
             Public Function {FIND_SHEET_CONTROL}(ByVal Sheet As String, ByVal Name As String) As Object\n    \
             Select Case LCase$(Sheet)\n{find}    End Select\nEnd Function\n"
        ),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_control_is_read_with_its_class_id_before_its_record() {
        // A CheckBox with the caption "On": MS-OFORMS 2.2.5, then its TextProps.
        let id = "{8BD21D40-EC42-11CE-9E0D-00AA006002F3}";
        assert_eq!(
            class_bytes(id.trim_matches(['{', '}'])),
            [
                0x40, 0x1d, 0xd2, 0x8b, 0x42, 0xec, 0xce, 0x11, 0x9e, 0x0d, 0x00, 0xaa, 0x00, 0x60,
                0x02, 0xf3
            ]
        );
        let bare = read_control("Flag", id, Some(&class_bytes(&id[1..37])))
            .unwrap()
            .unwrap();
        assert_eq!(
            (bare.name.as_str(), bare.kind),
            ("Flag", ControlKind::CheckBox)
        );
        assert!(read_control("Flag", id, Some(&[1, 2, 3])).unwrap().is_err());
        // Another library's class is not CalcForms' to make.
        assert!(read_control("Picker", "{20DD1B9E-87C4-11D1-8BE3-0000F8754DA1}", None).is_none());
    }
}
