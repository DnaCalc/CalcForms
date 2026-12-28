//! The ActiveX controls of a worksheet. The sheet's own class module holds each one as a
//! `Public WithEvents` variable, so `Sheet1.CheckBox1`, `Me.CheckBox1` and `CheckBox1_Click` are
//! ordinary VBA. One `MSForms.UserForm` for each sheet, which no window shows, is their container.

use crate::designer::{embedded, new_record, rewritten, stream, ControlKind, PersistedControl};
use crate::office::{literal, valid_name, WorkbookForm};
use calcforms_pal::scene::ImageHandle;
use calcvba_symbol::manifest::{ModuleAttributes, ModuleKind, ModuleUnit};
use std::{
    io::{Cursor, Write},
    path::Path,
};

type Result<T> = std::result::Result<T, String>;

/// The module with the procedures that the host calls.
pub const SHEET_CONTROLS_MODULE: &str = "CalcFormsSheetControls";
/// Makes every sheet's controls that are not there yet, and brings the others up to date with their
/// cells: the host calls it before each macro.
pub const BUILD_SHEET_CONTROLS: &str = "CalcFormsHostBuildSheets";
/// The control `Name` on the sheet whose module is `Sheet`, or Nothing.
pub const FIND_SHEET_CONTROL: &str = "CalcFormsHostSheetControl";
/// Puts a new control on the sheet whose module is `Sheet` while the program runs: the class as `Forms.CheckBox.1`, its
/// name, and its left, top, width and height in points, separated by spaces.
pub const ADD_SHEET_CONTROL: &str = "CalcFormsHostAddSheetControl";
/// Tells the controls of the sheet whose module is `Sheet` where their cells are now. `Moved` has a line for each control:
/// its name, its linked cell and the cells of its list, separated by tabs.
pub const MOVE_SHEET_CELLS: &str = "CalcFormsHostMoveSheetCells";
/// Gives the controls of the sheet whose module is `Sheet` the input `Turn`. With an empty one they
/// draw themselves, with `repaint` all of them again, and the answer is a [`SheetTurn`].
pub const TURN_SHEET_CONTROLS: &str = "CalcFormsHostSheetTurn";
/// Where the controls of the sheet whose module is `Sheet` are: [`SheetPlace::read`].
pub const PLACE_SHEET_CONTROLS: &str = "CalcFormsHostSheetPlaces";
/// What the controls of the sheet whose module is `Sheet` have for the file: [`SheetState::read`].
pub const SHEET_CONTROL_STATES: &str = "CalcFormsHostSheetStates";

/// What a sheet's controls are besides their drawing.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct SheetTurn {
    /// The `frame_hash` of the scene that the controls made last. The surface holds that scene until
    /// another form draws; the turn `repaint` makes it again.
    pub scene: u64,
    /// The control with the focus, or nothing.
    pub focus: String,
    /// The scene node of the list that a control holds open.
    pub list: Option<u64>,
    /// The mouse pointer, as MousePointer numbers them.
    pub pointer: i32,
    /// The picture that is the pointer where that is 99, if it has one.
    pub pointer_picture: Option<ImageHandle>,
    /// After how many ms the arrow that the mouse holds goes a step further.
    pub repeat: Option<u32>,
    /// The text that Ctrl+C or Ctrl+X took.
    pub copied: Option<String>,
}

impl SheetTurn {
    /// The answer of [`TURN_SHEET_CONTROLS`].
    pub fn read(answer: &str) -> Option<Self> {
        let mut parts = answer.splitn(6, '\t');
        let scene = parts.next()?.parse().ok()?;
        let focus = parts.next()?.to_owned();
        let list = parts.next()?.parse().ok().filter(|node| *node != 0);
        let (pointer, picture) = parts.next()?.split_once(';')?;
        let pointer = pointer.parse().ok()?;
        let pointer_picture = picture.parse().ok().map(ImageHandle);
        let repeat = parts.next()?.parse().ok().filter(|delay| *delay != 0);
        let copied = parts
            .next()
            .filter(|text| !text.is_empty())
            .map(str::to_owned);
        Some(Self {
            scene,
            focus,
            list,
            pointer,
            pointer_picture,
            repeat,
            copied,
        })
    }
}

/// A control on a sheet: where it is, in points from the sheet's corner, and its scene node.
#[derive(Clone, Debug, PartialEq)]
pub struct SheetPlace {
    pub name: String,
    pub node: u64,
    pub left: f32,
    pub top: f32,
    pub width: f32,
    pub height: f32,
    pub visible: bool,
}

impl SheetPlace {
    /// The controls in the answer of [`PLACE_SHEET_CONTROLS`].
    pub fn read(answer: &str) -> Option<Vec<Self>> {
        let line = |line: &str| {
            let parts: Vec<_> = line.split('\t').collect();
            let [name, node, left, top, width, height, visible] = parts[..] else {
                return None;
            };
            let number = |text: &str| text.trim().parse().ok();
            Some(Self {
                name: name.to_owned(),
                node: node.parse().ok()?,
                left: number(left)?,
                top: number(top)?,
                width: number(width)?,
                height: number(height)?,
                visible: visible == "1",
            })
        };
        answer.lines().map(line).collect()
    }
}

/// What a control on a sheet has for the file ([`write_control`]).
#[derive(Clone, Debug, PartialEq)]
pub struct SheetState {
    pub name: String,
    /// Its value, and the other properties that changed since it was made. [`write_control`] takes them all;
    /// where the control is ([`Self::place`]) and whether it is shown stands outside its own state.
    pub properties: Vec<(String, String)>,
}

impl SheetState {
    /// The controls in the answer of [`SHEET_CONTROL_STATES`]: how they were at first, and how they are.
    pub fn read(answer: &str) -> Option<Vec<Self>> {
        let (first, now) = answer.split_once('\u{c}')?;
        let control = |(first, now): (&str, &str)| {
            let first: Vec<_> = first.split('\t').collect();
            let mut now = now.split('\t');
            let name = now.next()?.to_owned();
            let properties = now
                .filter(|property| property.starts_with("Value=") || !first.contains(property))
                .filter_map(|property| property.split_once('='))
                .map(|(property, value)| (property.to_owned(), unescape(value)))
                .collect();
            Some(Self { name, properties })
        };
        first.lines().zip(now.lines()).map(control).collect()
    }
}

impl SheetState {
    fn property(&self, name: &str) -> Option<&str> {
        let own = self.properties.iter().find(|(own, _)| own == name);
        own.map(|(_, value)| value.as_str())
    }
    /// Where it is now, if it moved: left, top, width and height, in points from the sheet's corner.
    pub fn place(&self) -> Option<[f64; 4]> {
        calcforms_formfile::position_of(self.property("Place")?)
    }
    /// Whether it is shown, if that changed.
    pub fn visible(&self) -> Option<bool> {
        self.property("Visible").map(|visible| visible == "1")
    }
}

/// A text as it was before `CalcFormsHostMember`.
fn unescape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut letters = text.chars();
    while let Some(letter) = letters.next() {
        out.push(match letter {
            '\\' => match letters.next() {
                Some('t') => '\t',
                Some('r') => '\r',
                Some('n') => '\n',
                Some('f') => '\u{c}',
                _ => '\\',
            },
            _ => letter,
        });
    }
    out
}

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

/// The state `data` of the control that the file saved with the class ID `class`, as [`read_control`]
/// takes it, with the `properties` that the running control has now. All that they don't name stays byte
/// for byte. A control without a saved record gets one of this `size` in points. `None` where nothing
/// changes, or where [`read_control`] has no control.
pub fn write_control(
    class: &str,
    data: &[u8],
    size: (f64, f64),
    properties: &[(String, String)],
) -> Result<Option<Vec<u8>>> {
    let class = class.trim_matches(['{', '}']);
    let Some((id, kind)) = CLASSES
        .into_iter()
        .find(|(id, _)| id.eq_ignore_ascii_case(class))
    else {
        return Ok(None);
    };
    let write = |data: &[u8]| {
        let class = class_bytes(id);
        let (start, record) = match data.strip_prefix(&class[..]) {
            Some(record) => (&class[..], record),
            None => (&[][..], data),
        };
        let new;
        let record = if record.is_empty() {
            new = new_record(kind, size)?;
            &new
        } else {
            record
        };
        let changed = rewritten(record, kind, properties)?;
        Ok::<_, String>(changed.map(|record| [start, &record].concat()))
    };
    if !data.starts_with(&[0xd0, 0xcf, 0x11, 0xe0]) {
        return write(data);
    }
    let path = Path::new("/contents");
    let mut storage =
        cfb::CompoundFile::open(Cursor::new(data.to_vec())).map_err(|error| error.to_string())?;
    let Some(record) = write(&stream(&mut storage, path)?)? else {
        return Ok(None);
    };
    let mut put = || {
        storage.create_stream(path)?.write_all(&record)?;
        storage.flush()
    };
    put().map_err(|error: std::io::Error| error.to_string())?;
    Ok(Some(storage.into_inner().into_inner()))
}

/// The state of a new control of the class ID `class`, as Excel keeps it in a file: `size` is its width and height in
/// points. `None` where CalcForms has no such class or a sheet can't hold it.
pub fn new_control(class: &str, size: (f64, f64)) -> Option<Result<Vec<u8>>> {
    let class = class.trim_matches(['{', '}']);
    let (id, kind) = CLASSES
        .into_iter()
        .find(|(id, _)| id.eq_ignore_ascii_case(class))?;
    Some(new_record(kind, size).map(|record| [&class_bytes(id)[..], &record].concat()))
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
        if !valid_name(&self.module) {
            return Err(format!("invalid module name {:?}", self.module));
        }
        let (mut declarations, mut build) = (String::new(), String::new());
        form.build_controls(&mut declarations, &mut build)?;
        // A linked cell takes a value that code sets at once; a form's takes only the person's. Code can link one later.
        for control in &form.controls {
            build.push_str(&format!("    {}.Core.CellAtOnce = True\n", control.name));
        }
        declarations.push_str("Private WithEvents CalcFormsHostForm As MSForms.UserForm\n");
        declarations.push_str("Private CalcFormsHostKeys As MSForms.OxReducer\n");
        declarations.push_str("Private CalcFormsHostFirstStates As String\n");
        declarations.push_str("Private CalcFormsHostMoved As String\n");
        let procedures = include_str!("../../../vba/calcforms/runtime/SheetControls.vba")
            .replace("%NAME%", &literal(&self.module))
            .replace("%BUILD%\n", &build);
        Ok((declarations, procedures))
    }
}

/// The module that finds the controls of all sheets for the host.
pub fn sheet_controls_module(sheets: &[SheetControls]) -> ModuleUnit {
    let mut build = String::new();
    let (mut find, mut turn, mut place) = (String::new(), String::new(), String::new());
    let (mut states, mut moves, mut adds) = (String::new(), String::new(), String::new());
    // `members` refuses a module of another name, so it has none of these procedures.
    for sheet in sheets.iter().filter(|sheet| valid_name(&sheet.module)) {
        let module = &sheet.module;
        let name = literal(module);
        build.push_str(&format!("    {module}.CalcFormsHostBuildControls\n"));
        find.push_str(&format!(
            "    Case LCase$({name}): Set {FIND_SHEET_CONTROL} = {module}.CalcFormsHostControl(Name)\n"
        ));
        adds.push_str(&format!(
            "    Case LCase$({name}): {module}.CalcFormsHostAddControl ProgId, Name, Place\n"
        ));
        moves.push_str(&format!(
            "    Case LCase$({name}): {module}.CalcFormsHostMoveCells Moved\n"
        ));
        turn.push_str(&format!(
            "    Case LCase$({name}): {TURN_SHEET_CONTROLS} = {module}.CalcFormsHostTurn(Turn)\n"
        ));
        place.push_str(&format!(
            "    Case LCase$({name}): {PLACE_SHEET_CONTROLS} = {module}.CalcFormsHostPlaces()\n"
        ));
        states.push_str(&format!(
            "    Case LCase$({name}): {SHEET_CONTROL_STATES} = {module}.CalcFormsHostStates()\n"
        ));
    }
    ModuleUnit {
        module_name: SHEET_CONTROLS_MODULE.into(),
        module_kind: ModuleKind::Procedural,
        attributes: ModuleAttributes::named(SHEET_CONTROLS_MODULE),
        source: format!(
            "Option Explicit\nPublic Sub {BUILD_SHEET_CONTROLS}()\n{build}End Sub\n\
             Public Function {FIND_SHEET_CONTROL}(ByVal Sheet As String, ByVal Name As String) As Object\n    \
             Select Case LCase$(Sheet)\n{find}    End Select\nEnd Function\n\
             Public Sub {ADD_SHEET_CONTROL}(ByVal Sheet As String, ByVal ProgId As String, ByVal Name As String, ByVal Place As String)\n    \
             Select Case LCase$(Sheet)\n{adds}    End Select\nEnd Sub\n\
             Public Sub {MOVE_SHEET_CELLS}(ByVal Sheet As String, ByVal Moved As String)\n    \
             Select Case LCase$(Sheet)\n{moves}    End Select\nEnd Sub\n\
             Public Function {TURN_SHEET_CONTROLS}(ByVal Sheet As String, ByVal Turn As String) As String\n    \
             Select Case LCase$(Sheet)\n{turn}    End Select\nEnd Function\n\
             Public Function {PLACE_SHEET_CONTROLS}(ByVal Sheet As String) As String\n    \
             Select Case LCase$(Sheet)\n{place}    End Select\nEnd Function\n\
             Public Function {SHEET_CONTROL_STATES}(ByVal Sheet As String) As String\n    \
             Select Case LCase$(Sheet)\n{states}    End Select\nEnd Function\n"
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

    #[test]
    fn a_changed_control_is_written_where_its_record_is() {
        let id = "{8BD21D40-EC42-11CE-9E0D-00AA006002F3}";
        let class = class_bytes(&id[1..37]);
        let states = SheetState::read(
            "Flag\tCaption=Off\tLocked=0\tValue=0\u{c}Flag\tCaption=On\\\\t\\r\\n\tLocked=0\tValue=1",
        )
        .unwrap();
        assert_eq!(states[0].name, "Flag");
        let properties = &states[0].properties;
        let expected = [("Caption", "On\\t\r\n"), ("Value", "1")];
        assert_eq!(
            *properties,
            expected.map(|(name, value)| (name.to_owned(), value.to_owned()))
        );
        // Without a record, and in a compound file beside another stream.
        let bare = write_control(id, &class, (108.0, 24.0), properties)
            .unwrap()
            .unwrap();
        assert!(bare.starts_with(&class));
        let mut storage = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        for (name, data) in [("/contents", &[][..]), ("/other", b"kept")] {
            storage
                .create_stream(name)
                .unwrap()
                .write_all(data)
                .unwrap();
        }
        let compound = storage.into_inner().into_inner();
        let compound = write_control(id, &compound, (108.0, 24.0), properties)
            .unwrap()
            .unwrap();
        for data in [&bare, &compound] {
            let control = read_control("Flag", id, Some(data)).unwrap().unwrap();
            let debug = format!("{control:?}");
            assert!(debug.contains("On\\\\t\\r\\n"), "{debug}");
            let again = write_control(id, data, (108.0, 24.0), properties).unwrap();
            assert_eq!(again, None, "nothing changes twice");
        }
        let mut storage = cfb::CompoundFile::open(Cursor::new(compound)).unwrap();
        assert_eq!(stream(&mut storage, Path::new("/other")).unwrap(), b"kept");
    }
}
