//! What a UserForm's designer saved: the MS-OFORMS storage of a form with its nested storages, for
//! all 14 MSForms control types. Moved here from DNA Calc's reader, which knew the nested types.
//!
//! Data that does not follow the format is an error. A saved property that the VBA library cannot
//! show yet, a picture for one, is listed in [`PersistedControl::omitted`].
//! Record layouts: MS-OFORMS 2.2 and `ms_oforms_persistence_facts.v1.json` (oxforms-jbjp.3).

use std::collections::BTreeMap;
use std::io::{Cursor, Read, Seek};
use std::path::{Path, PathBuf};

type Result<T> = std::result::Result<T, String>;
type Storage<'a> = cfb::CompoundFile<Cursor<&'a [u8]>>;

const MAX_STREAM: u64 = 4 * 1024 * 1024;
const MAX_CONTROLS: usize = 2048;
const MAX_DEPTH: usize = 8;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ControlKind {
    Label,
    CommandButton,
    TextBox,
    CheckBox,
    OptionButton,
    ToggleButton,
    ListBox,
    ComboBox,
    Frame,
    MultiPage,
    TabStrip,
    ScrollBar,
    SpinButton,
    Image,
}

impl ControlKind {
    pub fn class_name(self) -> &'static str {
        match self {
            Self::Label => "Label",
            Self::CommandButton => "CommandButton",
            Self::TextBox => "TextBox",
            Self::CheckBox => "CheckBox",
            Self::OptionButton => "OptionButton",
            Self::ToggleButton => "ToggleButton",
            Self::ListBox => "ListBox",
            Self::ComboBox => "ComboBox",
            Self::Frame => "Frame",
            Self::MultiPage => "MultiPage",
            Self::TabStrip => "TabStrip",
            Self::ScrollBar => "ScrollBar",
            Self::SpinButton => "SpinButton",
            Self::Image => "Image",
        }
    }

    /// The type that a site's `ClsidCacheIndex` names (MS-OFORMS 2.4.5).
    fn cached(index: u32) -> Option<Self> {
        Some(match index {
            12 => Self::Image,
            14 => Self::Frame,
            16 => Self::SpinButton,
            17 => Self::CommandButton,
            18 => Self::TabStrip,
            21 => Self::Label,
            23 => Self::TextBox,
            24 => Self::ListBox,
            25 => Self::ComboBox,
            26 => Self::CheckBox,
            27 => Self::OptionButton,
            28 => Self::ToggleButton,
            47 => Self::ScrollBar,
            57 => Self::MultiPage,
            _ => return None,
        })
    }

    /// The MorphData control that a `DisplayStyle` makes (MS-OFORMS 2.5.20.1).
    fn styled(style: u32) -> Option<Self> {
        Some(match style {
            1 => Self::TextBox,
            2 => Self::ListBox,
            3 | 7 => Self::ComboBox,
            4 => Self::CheckBox,
            5 => Self::OptionButton,
            6 => Self::ToggleButton,
            _ => return None,
        })
    }

    pub(crate) fn has_caption(self) -> bool {
        self.is_check() || matches!(self, Self::Label | Self::CommandButton | Self::Frame)
    }

    /// Whether the control is a `MorphData` control (MS-OFORMS 2.2.5).
    fn is_morph(self) -> bool {
        self.is_check() || matches!(self, Self::TextBox | Self::ListBox | Self::ComboBox)
    }

    pub fn is_check(self) -> bool {
        matches!(
            self,
            Self::CheckBox | Self::OptionButton | Self::ToggleButton
        )
    }

    pub(crate) fn has_font(self) -> bool {
        !matches!(self, Self::Image | Self::ScrollBar | Self::SpinButton)
    }
}

/// A control as the designer saved it. An `Option` is `None` when the file leaves the property at
/// its default.
#[derive(Clone, Debug, PartialEq)]
pub struct PersistedControl {
    pub name: String,
    pub kind: ControlKind,
    /// The Frame or MultiPage that holds it, as an index into the form's controls.
    pub parent: Option<usize>,
    /// The page that holds it, where the parent is a MultiPage.
    pub page: Option<usize>,
    pub left: f64,
    pub top: f64,
    pub width: f64,
    pub height: f64,
    pub caption: String,
    /// Text, "0" or "1" for a check, a position, or the selected page or tab.
    pub value: String,
    pub visible: bool,
    pub enabled: bool,
    pub tab_stop: bool,
    pub tab_index: i16,
    pub default_button: bool,
    pub cancel_button: bool,
    pub word_wrap: bool,
    pub multi_line: bool,
    pub integral_height: bool,
    pub font_name: String,
    pub font_size: f64,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strikethrough: bool,
    pub accelerator: Option<char>,
    pub tag: String,
    pub tip: String,
    pub group_name: String,
    pub control_source: String,
    pub row_source: String,
    /// `fmOrientation` of a ScrollBar or SpinButton: by its shape when absent.
    pub orientation: Option<i32>,
    pub back_color: Option<u32>,
    pub fore_color: Option<u32>,
    pub border_color: Option<u32>,
    pub border_style: Option<u8>,
    pub special_effect: Option<u8>,
    pub column_count: Option<i16>,
    pub bound_column: Option<u16>,
    pub text_column: Option<i16>,
    pub multi_select: Option<u8>,
    pub min: Option<i32>,
    pub max: Option<i32>,
    pub small_change: Option<i32>,
    pub large_change: Option<i32>,
    /// A MultiPage's pages or a TabStrip's tabs.
    pub pages: Vec<PersistedPage>,
    /// Other properties that differ from their default, each with its value as a VBA expression.
    /// They are set last, in this order.
    pub properties: Vec<(&'static str, String)>,
    /// The picture file that the control shows.
    pub picture: Option<Vec<u8>>,
    /// Saved properties that are read, but that the VBA library does not have yet.
    pub omitted: Vec<&'static str>,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct PersistedPage {
    pub name: String,
    pub caption: String,
    pub picture: Option<Vec<u8>>,
    /// As [`PersistedControl::properties`].
    pub properties: Vec<(&'static str, String)>,
}

impl PersistedControl {
    /// A control with the format's defaults, for a form that no file holds.
    pub fn new(name: String, kind: ControlKind) -> Self {
        Self {
            name,
            kind,
            parent: None,
            page: None,
            left: 0.0,
            top: 0.0,
            width: 0.0,
            height: 0.0,
            caption: String::new(),
            value: String::new(),
            visible: true,
            enabled: true,
            tab_stop: true,
            tab_index: 0,
            default_button: false,
            cancel_button: false,
            word_wrap: true,
            multi_line: false,
            integral_height: true,
            // A Frame or MultiPage without a saved font has the face of a new form.
            font_name: "Tahoma".into(),
            font_size: 8.25,
            bold: false,
            italic: false,
            underline: false,
            strikethrough: false,
            accelerator: None,
            tag: String::new(),
            tip: String::new(),
            group_name: String::new(),
            control_source: String::new(),
            row_source: String::new(),
            orientation: None,
            back_color: None,
            fore_color: None,
            border_color: None,
            border_style: None,
            special_effect: None,
            column_count: None,
            bound_column: None,
            text_column: None,
            multi_select: None,
            min: None,
            max: None,
            small_change: None,
            large_change: None,
            pages: Vec::new(),
            properties: Vec::new(),
            picture: None,
            omitted: Vec::new(),
        }
    }

    fn set_font(&mut self, font: Font) {
        self.font_name = font.name;
        self.font_size = font.size;
        self.bold = font.bold;
        self.italic = font.italic;
        self.underline = font.underline;
        self.strikethrough = font.strikethrough;
        // The file has 1 left, 2 right and 3 centre, `fmTextAlign` 1 left, 2 centre and 3 right.
        match font.align {
            Some(2) => self.set_text_align(3),
            Some(3) => self.set_text_align(2),
            _ => {}
        }
    }

    /// `fmTextAlign`: 1 left, 2 centre, 3 right.
    pub fn set_text_align(&mut self, align: u8) {
        // A button's caption is always centred.
        if self.kind.is_morph() && self.kind != ControlKind::ToggleButton
            || self.kind == ControlKind::Label
        {
            self.properties.push(("TextAlign", align.to_string()));
        }
    }

    /// The properties in a `VariousPropertyBits` that have no field of their own (MS-OFORMS
    /// 2.5.96.1).
    pub fn set_various(&mut self, bits: u32) {
        use ControlKind as K;
        let kind = self.kind;
        let is_list = matches!(kind, K::ListBox | K::ComboBox);
        let is_edit = matches!(kind, K::TextBox | K::ComboBox);
        let is_captioned = matches!(kind, K::Label | K::CommandButton) || kind.is_check();
        let is_button = kind == K::CommandButton;
        // Each bit, the value that is not the default, and the controls that have the property.
        for (bit, value, property, text, has) in [
            (2, true, "Locked", "True", kind.is_morph() || is_button),
            (
                3,
                false,
                "BackStyle",
                "0",
                is_captioned || is_edit || kind == K::Image,
            ),
            (10, true, "ColumnHeads", "True", is_list),
            (12, true, "MatchRequired", "True", kind == K::ComboBox),
            (20, true, "EnterKeyBehavior", "True", kind == K::TextBox),
            (21, true, "EnterFieldBehavior", "1", is_edit),
            (22, true, "TabKeyBehavior", "True", kind == K::TextBox),
            (23, false, "WordWrap", "False", kind == K::TextBox),
            (
                28,
                true,
                "AutoSize",
                "True",
                is_captioned || is_edit || kind == K::Image,
            ),
            (29, false, "HideSelection", "False", is_edit),
            (30, true, "AutoTab", "True", is_edit),
        ] {
            if has && (bits & 1 << bit != 0) == value {
                self.properties.push((property, text.into()));
            }
        }
    }

    /// The width of each column in points, `None` for one that the list sizes itself.
    pub fn set_column_widths(&mut self, widths: &[Option<f64>]) {
        if widths.iter().any(Option::is_some) {
            let widths: Vec<_> = widths
                .iter()
                .map(|width| width.map_or(String::new(), |width| format!("{width:.2} pt")))
                .collect();
            self.properties
                .push(("ColumnWidths", format!("\"{}\"", widths.join(";"))));
        }
    }

    /// Where the picture beside the caption stands, as the file has it.
    pub fn set_picture_position(&mut self, saved: u32) {
        if let Some(position) = picture_position(saved) {
            self.properties
                .push(("PicturePosition", position.to_string()));
        }
    }

    /// A letter as the value of a property such as `PasswordChar`.
    pub fn set_letter(&mut self, property: &'static str, letter: char) {
        self.properties
            .push((property, super::office::literal(&letter.to_string())));
    }
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct SavedForm {
    /// The designer's own caption, which is mostly empty: the module's `VBFrame` has the window's.
    pub caption: String,
    /// The size of the client area in points.
    pub size: Option<(f64, f64)>,
    pub controls: Vec<PersistedControl>,
    pub back_color: Option<u32>,
    pub picture: Option<Vec<u8>>,
    /// The form's other properties, as [`PersistedControl::properties`].
    pub properties: Vec<(&'static str, String)>,
    /// The form's own properties that the VBA library does not have yet.
    pub omitted: Vec<&'static str>,
    /// The names of the controls that are not MSForms' own: this library cannot make them.
    pub missing: Vec<String>,
}

/// The form that the storage `at` of the compound file `file` holds: the root of a form's `.frx`,
/// or the module's own storage in a VBA project. A container comes before its controls.
pub fn read(file: &[u8], at: &Path) -> Result<SavedForm> {
    let mut storage = cfb::CompoundFile::open(Cursor::new(file))
        .map_err(|error| format!("form compound storage: {error}"))?;
    let mut controls = Vec::new();
    let mut missing = Vec::new();
    let form = container(&mut storage, at, None, None, &mut controls, &mut missing, 0)?;
    for (at, control) in controls.iter().enumerate() {
        let page_names = control.pages.iter().map(|page| page.name.as_str());
        let own = (control.kind == ControlKind::MultiPage)
            .then_some(page_names)
            .into_iter()
            .flatten();
        for name in own.chain([control.name.as_str()]) {
            let again = controls[at + 1..].iter().any(|other| {
                other.name.eq_ignore_ascii_case(name)
                    || other.kind == ControlKind::MultiPage
                        && other
                            .pages
                            .iter()
                            .any(|page| page.name.eq_ignore_ascii_case(name))
            });
            if !super::office::valid_name(name) || again {
                return Err(format!("invalid or duplicate control name {name:?}"));
            }
        }
    }
    let mut properties = form.properties;
    if !form.enabled {
        properties.push(("Enabled", "False".into()));
    }
    for (property, value) in [
        ("ForeColor", form.fore_color.map(|color| color as i32)),
        ("BorderColor", form.border_color.map(|color| color as i32)),
        ("BorderStyle", form.border_style.map(i32::from)),
        ("SpecialEffect", form.special_effect.map(i32::from)),
        ("Zoom", form.zoom.map(|zoom| zoom as i32)),
    ] {
        if let Some(value) = value {
            properties.push((property, value.to_string()));
        }
    }
    if let Some(font) = form.font {
        properties.extend([
            ("Font.Name", super::office::literal(&font.name)),
            ("Font.Size", font.size.to_string()),
        ]);
        for (property, set) in [
            ("Font.Bold", font.bold),
            ("Font.Italic", font.italic),
            ("Font.Underline", font.underline),
            ("Font.Strikethrough", font.strikethrough),
        ] {
            if set {
                properties.push((property, "True".into()));
            }
        }
    }
    Ok(SavedForm {
        caption: form.caption,
        size: form.size,
        controls,
        back_color: form.back_color,
        picture: form.picture,
        properties,
        omitted: form.omitted,
        missing,
    })
}

/// The names of the controls and pages in a form's storage that [`read`] refuses, as far as they can be
/// read, so that the form's code still compiles.
pub fn names(file: &[u8], at: &Path) -> Vec<String> {
    let mut names = Vec::new();
    let Ok(mut storage) = cfb::CompoundFile::open(Cursor::new(file)) else {
        return names;
    };
    let mut storages = vec![(at.to_path_buf(), 0)];
    while let Some((path, depth)) = storages.pop() {
        let Ok((_, sites)) =
            stream(&mut storage, &path.join("f")).and_then(|bytes| form_control(&bytes))
        else {
            continue;
        };
        for site in sites {
            if depth < MAX_DEPTH {
                if let Ok(nested) = child(&storage, &path, &site) {
                    storages.push((nested, depth + 1));
                }
            }
            names.push(site.name);
        }
    }
    names
}

#[derive(Clone, Copy, PartialEq)]
enum Field {
    /// A value that the mask's bit gives, with nothing in the data.
    Flag,
    U8,
    U16,
    U32,
    /// A byte count in the data block, the text in the extra data block.
    Text,
    /// A byte count in the data block, an array of strings in the extra data block.
    Texts,
    /// Two integers in the extra data block.
    Pair,
}
use Field::*;

const FORM: &[(u8, Field)] = &[
    (1, U32),
    (2, U32),
    (3, U32),
    (6, U32),
    (7, U8),
    (8, U8),
    (9, U8),
    (10, Pair),
    (11, Pair),
    (12, Pair),
    (13, U32),
    (14, Flag),
    (15, U16),
    (16, U8),
    (17, U8),
    (18, U32),
    (19, Text),
    (20, U16),
    (21, U16),
    (22, U32),
    (23, U8),
    (24, Flag),
    (25, U8),
    (26, U32),
    (27, U32),
];
const SITE: &[(u8, Field)] = &[
    (0, Text),
    (1, Text),
    (2, U32),
    (3, U32),
    (4, U32),
    (5, U32),
    (6, U16),
    (7, U16),
    (8, Pair),
    (9, U16),
    (11, Text),
    (12, Text),
    (13, Text),
    (14, Text),
];
const MORPH: &[(u8, Field)] = &[
    (0, U32),
    (1, U32),
    (2, U32),
    (3, U32),
    (4, U8),
    (5, U8),
    (6, U8),
    (7, U8),
    (8, Pair),
    (9, U16),
    (10, U32),
    (11, U16),
    (12, U16),
    (13, U16),
    (14, U16),
    (15, U16),
    (16, U8),
    (17, U8),
    (18, U8),
    (20, U8),
    (21, U8),
    (22, Text),
    (23, Text),
    (24, U32),
    (25, U32),
    (26, U32),
    (27, U16),
    (28, U16),
    (29, U16),
    (31, Flag),
    (32, Text),
];
const LABEL: &[(u8, Field)] = &[
    (0, U32),
    (1, U32),
    (2, U32),
    (3, Text),
    (4, U32),
    (5, Pair),
    (6, U8),
    (7, U32),
    (8, U16),
    (9, U16),
    (10, U16),
    (11, U16),
    (12, U16),
];
const COMMAND_BUTTON: &[(u8, Field)] = &[
    (0, U32),
    (1, U32),
    (2, U32),
    (3, Text),
    (4, U32),
    (5, Pair),
    (6, U8),
    (7, U16),
    (8, U16),
    (9, Flag),
    (10, U16),
];
const SPIN_BUTTON: &[(u8, Field)] = &[
    (0, U32),
    (1, U32),
    (2, U32),
    (3, Pair),
    (5, U32),
    (6, U32),
    (7, U32),
    (8, U32),
    (9, U32),
    (10, U32),
    (11, U32),
    (12, U32),
    (13, U16),
    (14, U8),
];
const SCROLL_BAR: &[(u8, Field)] = &[
    (0, U32),
    (1, U32),
    (2, U32),
    (3, Pair),
    (4, U8),
    (5, U32),
    (6, U32),
    (7, U32),
    (9, U32),
    (10, U32),
    (11, U32),
    (12, U32),
    (13, U32),
    (14, U16),
    (15, U32),
    (16, U16),
];
const TAB_STRIP: &[(u8, Field)] = &[
    (0, U32),
    (1, U32),
    (2, U32),
    (4, Pair),
    (5, Texts),
    (6, U8),
    (8, U32),
    (9, U32),
    (10, Flag),
    (11, U32),
    (12, U32),
    (13, Flag),
    (15, Texts),
    (17, Texts),
    (18, U32),
    (19, Flag),
    (20, U32),
    (21, Texts),
    (22, U32),
    (23, Texts),
    (24, U16),
];
const IMAGE: &[(u8, Field)] = &[
    (2, Flag),
    (3, U32),
    (4, U32),
    (5, U8),
    (6, U8),
    (7, U8),
    (8, U8),
    (9, Pair),
    (10, U16),
    (11, U8),
    (12, Flag),
    (13, U32),
    (14, U16),
];
const TEXT_PROPS: &[(u8, Field)] = &[
    (0, Text),
    (1, U32),
    (2, U32),
    (4, U8),
    (5, U8),
    (6, U8),
    (7, U16),
];

struct Bytes<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl<'a> Bytes<'a> {
    fn new(bytes: &'a [u8]) -> Self {
        Self { bytes, at: 0 }
    }
    fn take(&mut self, length: usize) -> Result<&'a [u8]> {
        let value = self
            .at
            .checked_add(length)
            .and_then(|end| self.bytes.get(self.at..end))
            .ok_or_else(|| format!("truncated MS-OFORMS data at {}", self.at))?;
        self.at += length;
        Ok(value)
    }
    fn left(&self) -> usize {
        self.bytes.len() - self.at
    }
    fn align(&mut self, width: usize) -> Result<()> {
        self.take((width - self.at % width) % width).map(|_| ())
    }
    /// The number at this place, whatever its alignment.
    fn packed(&mut self, width: usize) -> Result<u32> {
        let mut value = [0; 4];
        value[..width].copy_from_slice(self.take(width)?);
        Ok(u32::from_le_bytes(value))
    }
    fn number(&mut self, width: usize) -> Result<u32> {
        self.align(width)?;
        self.packed(width)
    }
    /// The bytes of a count's text, low bytes only when the count's high bit is set.
    fn text(&mut self, count: u32, characters: bool) -> Result<String> {
        let compressed = count & 0x8000_0000 != 0;
        let mut length = (count & 0x7fff_ffff) as usize;
        if characters && !compressed {
            length = length.checked_mul(2).ok_or("string length overflow")?;
        }
        let data = self.take(length)?;
        let units: Vec<u16> = if compressed {
            data.iter().map(|value| u16::from(*value)).collect()
        } else if !length.is_multiple_of(2) {
            return Err("odd UTF-16 string length".into());
        } else {
            data.chunks_exact(2)
                .map(|unit| u16::from_le_bytes([unit[0], unit[1]]))
                .collect()
        };
        self.align(4)?;
        String::from_utf16(&units)
            .map_err(|_| "unpaired UTF-16 in persisted property is not supported".into())
    }
    /// A record: version, byte count, property mask and properties (MS-OFORMS 2.1.1.2).
    fn record(&mut self, version: u32, wide: bool, layout: &[(u8, Field)]) -> Result<Record> {
        if self.packed(2)? != version {
            return Err("unsupported MS-OFORMS record version".into());
        }
        let size = self.packed(2)? as usize;
        let mut data = Bytes::new(self.take(size)?);
        let mut record = Record {
            mask: u64::from(data.number(4)?),
            ..Record::default()
        };
        if wide {
            record.mask |= u64::from(data.number(4)?) << 32;
        }
        let known = layout.iter().fold(0u64, |known, (bit, _)| known | 1 << bit);
        if record.mask & !known != 0 {
            return Err(format!(
                "unsupported MS-OFORMS property mask {:#x}",
                record.mask & !known
            ));
        }
        let mask = record.mask;
        let present = || {
            layout
                .iter()
                .copied()
                .filter(move |(bit, _)| mask & 1 << bit != 0)
        };
        for (bit, field) in present() {
            let width = match field {
                U8 => 1,
                U16 => 2,
                U32 | Text | Texts => 4,
                Flag | Pair => continue,
            };
            record.numbers.insert(bit, data.number(width)?);
        }
        data.align(4)?;
        for (bit, field) in present() {
            let count = record.numbers.get(&bit).copied().unwrap_or(0);
            let start = data.at;
            match field {
                Pair => {
                    let pair = (data.number(4)? as i32, data.number(4)? as i32);
                    record.pairs.insert(bit, pair);
                }
                Text => {
                    let text = data.text(count, false)?;
                    record.texts.insert(bit, vec![text]);
                }
                Texts => {
                    let mut items = Bytes::new(data.take(count as usize)?);
                    let mut texts = Vec::new();
                    while items.left() > 0 {
                        let count = items.number(4)?;
                        texts.push(items.text(count, true)?);
                    }
                    record.texts.insert(bit, texts);
                }
                _ => {}
            }
            record
                .extra
                .insert(bit, data.bytes[start..data.at].to_vec());
        }
        if data.left() != 0 {
            return Err("unaccounted data in an MS-OFORMS record".into());
        }
        Ok(record)
    }
    /// The picture file in a `GuidAndPicture` (MS-OFORMS 2.4.8).
    fn picture(&mut self) -> Result<&'a [u8]> {
        self.take(16)?;
        if self.packed(4)? != 0x746c {
            return Err("picture without its preamble".into());
        }
        let size = self.packed(4)? as usize;
        self.take(size)
    }
}

#[derive(Default)]
struct Record {
    mask: u64,
    numbers: BTreeMap<u8, u32>,
    pairs: BTreeMap<u8, (i32, i32)>,
    texts: BTreeMap<u8, Vec<String>>,
    /// What the extra data block has for each property that is there.
    extra: BTreeMap<u8, Vec<u8>>,
}

impl Record {
    fn set_number(&mut self, bit: u8, value: u32) {
        self.mask |= 1 << bit;
        self.numbers.insert(bit, value);
    }
    fn set_pair(&mut self, bit: u8, pair: (i32, i32)) {
        self.mask |= 1 << bit;
        let bytes = [pair.0.to_le_bytes(), pair.1.to_le_bytes()].concat();
        self.extra.insert(bit, bytes);
    }
    fn set_text(&mut self, bit: u8, text: &str) -> Result<()> {
        let narrow = text.chars().all(|letter| u32::from(letter) <= 0xff);
        let mut bytes: Vec<u8> = if narrow {
            text.chars().map(|letter| letter as u8).collect()
        } else {
            text.encode_utf16().flat_map(u16::to_le_bytes).collect()
        };
        let count = u32::try_from(bytes.len()).map_err(|error| error.to_string())?;
        self.set_number(bit, count | if narrow { 0x8000_0000 } else { 0 });
        bytes.resize(bytes.len().next_multiple_of(4), 0);
        self.extra.insert(bit, bytes);
        Ok(())
    }
    /// The bytes that [`Bytes::record`] reads.
    fn write(&self, version: u16, wide: bool, layout: &[(u8, Field)]) -> Result<Vec<u8>> {
        let mut data = self.mask.to_le_bytes()[..if wide { 8 } else { 4 }].to_vec();
        for (bit, field) in layout {
            let width = match field {
                U8 => 1,
                U16 => 2,
                U32 | Text | Texts => 4,
                Flag | Pair => continue,
            };
            if let Some(value) = self.numbers.get(bit) {
                data.resize(data.len().next_multiple_of(width), 0);
                data.extend(&value.to_le_bytes()[..width]);
            }
        }
        data.resize(data.len().next_multiple_of(4), 0);
        for (bit, _) in layout {
            data.extend(self.extra.get(bit).into_iter().flatten());
        }
        let size = u16::try_from(data.len())
            .map_err(|_| "a control's record holds no more than 64 KB".to_string())?;
        let mut bytes = [version.to_le_bytes(), size.to_le_bytes()].concat();
        bytes.append(&mut data);
        Ok(bytes)
    }
    fn has(&self, bit: u8) -> bool {
        self.mask & 1 << bit != 0
    }
    fn number(&self, bit: u8) -> Option<u32> {
        self.numbers.get(&bit).copied()
    }
    fn signed(&self, bit: u8) -> Option<i32> {
        self.number(bit).map(|value| value as i32)
    }
    fn small(&self, bit: u8) -> Option<u8> {
        self.number(bit).map(|value| value as u8)
    }
    fn texts(&self, bit: u8) -> &[String] {
        self.texts.get(&bit).map_or(&[], Vec::as_slice)
    }
    fn text(&self, bit: u8) -> String {
        self.texts(bit).first().cloned().unwrap_or_default()
    }
    /// The size in points. Every control stores one.
    fn size(&self, bit: u8) -> Result<(f64, f64)> {
        match self.pairs.get(&bit) {
            Some(&(width, height)) if width >= 0 && height >= 0 => {
                Ok((points(width), points(height)))
            }
            _ => Err("control has no valid size".into()),
        }
    }
}

fn points(himetric: i32) -> f64 {
    f64::from(himetric) * 72.0 / 2540.0
}

struct Font {
    name: String,
    size: f64,
    bold: bool,
    italic: bool,
    underline: bool,
    strikethrough: bool,
    align: Option<u32>,
}

/// A `TextProps` (MS-OFORMS 2.3.1).
fn text_props(bytes: &mut Bytes<'_>) -> Result<Font> {
    let record = bytes.record(0x0200, false, TEXT_PROPS)?;
    let effects = record.number(1).unwrap_or(0);
    let twips = record.number(2).unwrap_or(160);
    if twips == 0 || twips > 4_294_967 {
        return Err("invalid persisted font height".into());
    }
    Ok(Font {
        name: if record.has(0) {
            record.text(0)
        } else {
            "MS Sans Serif".into()
        },
        size: f64::from(twips) / 20.0,
        bold: effects & 1 != 0 || record.number(7).is_some_and(|weight| weight >= 600),
        italic: effects & 2 != 0,
        underline: effects & 4 != 0,
        strikethrough: effects & 8 != 0,
        align: record.number(6),
    })
}

/// A `StdFont` (MS-OFORMS 2.4.12).
fn std_font(bytes: &mut Bytes<'_>) -> Result<Font> {
    bytes.take(3)?; // version, character set
    let flags = bytes.packed(1)?;
    let weight = bytes.packed(2)?;
    let height = bytes.packed(4)?;
    let length = bytes.packed(1)? as usize;
    let name = bytes.take(length)?;
    Ok(Font {
        name: name.iter().map(|byte| char::from(*byte)).collect(),
        size: f64::from(height) / 10_000.0,
        bold: weight >= 600,
        italic: flags & 2 != 0,
        underline: flags & 4 != 0,
        strikethrough: flags & 8 != 0,
        align: None,
    })
}

/// `{AFC20920-DA4E-11CE-B943-00AA006887B4}`: the form's font is a `TextProps`.
const TEXT_PROPS_GUID: [u8; 16] = [
    0x20, 0x09, 0xC2, 0xAF, 0x4E, 0xDA, 0xCE, 0x11, 0xB9, 0x43, 0x00, 0xAA, 0x00, 0x68, 0x87, 0xB4,
];

/// The properties of a form, a Frame, a MultiPage or a Page itself (MS-OFORMS 2.2.10).
struct Container {
    caption: String,
    size: Option<(f64, f64)>,
    enabled: bool,
    back_color: Option<u32>,
    fore_color: Option<u32>,
    border_color: Option<u32>,
    border_style: Option<u8>,
    special_effect: Option<u8>,
    font: Option<Font>,
    picture: Option<Vec<u8>>,
    /// Of its picture, its scroll bars and the mouse, where they differ from the default.
    properties: Vec<(&'static str, String)>,
    zoom: Option<u32>,
    omitted: Vec<&'static str>,
}

/// `PictureSizeMode`, `PictureAlignment` and `PictureTiling`, where they differ from the default.
pub fn fit(mode: Option<u8>, alignment: Option<u8>, tiled: bool) -> Vec<(&'static str, String)> {
    [
        ("PictureSizeMode", mode.map(|mode| mode.to_string())),
        (
            "PictureAlignment",
            alignment.map(|alignment| alignment.to_string()),
        ),
        ("PictureTiling", tiled.then(|| "True".into())),
    ]
    .into_iter()
    .filter_map(|(property, value)| Some((property, value?)))
    .collect()
}

/// The properties of the scroll bars that the file holds. The position comes last, for it stays within
/// the size.
fn scrolling(form: &Record) -> Vec<(&'static str, String)> {
    let mut properties = Vec::new();
    if let Some(flags) = form.number(9) {
        properties.push(("ScrollBars", (flags & 3).to_string()));
        properties.push(("KeepScrollBarsVisible", (flags >> 2 & 3).to_string()));
        properties.push(("VerticalScrollBarSide", (flags >> 4 & 1).to_string()));
    }
    for (bit, across, down) in [
        (11, "ScrollWidth", "ScrollHeight"),
        (12, "ScrollLeft", "ScrollTop"),
    ] {
        if let Some(&(x, y)) = form.pairs.get(&bit) {
            properties.push((across, points(x.max(0)).to_string()));
            properties.push((down, points(y.max(0)).to_string()));
        }
    }
    properties
}

/// `fmPicturePosition` for the saved number, which holds two places in a grid of three by three:
/// the caption's in the high half and the picture's in the low half (MS-OFORMS 2.4.6).
fn picture_position(saved: u32) -> Option<u8> {
    [
        0x0002_0000,
        0x0005_0003,
        0x0008_0006,
        0x0000_0002,
        0x0003_0005,
        0x0006_0008,
        0x0006_0000,
        0x0007_0001,
        0x0008_0002,
        0x0000_0006,
        0x0001_0007,
        0x0002_0008,
        0x0004_0004,
    ]
    .iter()
    .position(|place| *place == saved)
    .map(|at| at as u8)
}

struct Site {
    name: String,
    id: Option<u32>,
    flags: u32,
    tab_index: i16,
    class: u32,
    size: usize,
    position: (i32, i32),
    tag: String,
    tip: String,
    control_source: String,
    row_source: String,
}

fn form_control(stream: &[u8]) -> Result<(Container, Vec<Site>)> {
    let mut bytes = Bytes::new(stream);
    let form = bytes.record(0x0400, false, FORM)?;
    let flags = form.number(6).unwrap_or(4);
    let mut omitted = Vec::new();
    if form.has(15) {
        bytes.picture()?;
        omitted.push("MouseIcon");
    }
    let font = if form.has(20) {
        Some(if bytes.take(16)? == TEXT_PROPS_GUID {
            text_props(&mut bytes)?
        } else {
            std_font(&mut bytes)?
        })
    } else {
        None
    };
    let picture = form
        .has(21)
        .then(|| bytes.picture().map(<[u8]>::to_vec))
        .transpose()?;
    let mut properties = fit(form.small(25), form.small(23), form.has(24));
    properties.extend(scrolling(&form));
    for (bit, property) in [(8, "MousePointer"), (16, "Cycle")] {
        if let Some(value) = form.small(bit) {
            properties.push((property, value.to_string()));
        }
    }
    // Class table entries describe controls from outside MSForms, which the form opens without.
    if flags & 1 << 15 == 0 {
        for _ in 0..bytes.packed(2)? {
            bytes.take(2)?;
            let size = bytes.packed(2)? as usize;
            bytes.take(size)?;
        }
    }
    let count = bytes.packed(4)? as usize;
    let size = bytes.packed(4)? as usize;
    if count > MAX_CONTROLS {
        return Err("form has too many control sites".into());
    }
    let mut array = Bytes::new(bytes.take(size)?);
    let mut depths = 0;
    while depths < count {
        let depth = array.packed(1)?;
        let kind = array.packed(1)?;
        let (kind, run) = if kind & 0x80 != 0 {
            (array.packed(1)?, (kind & 0x7f) as usize)
        } else {
            (kind, 1)
        };
        if kind != 1 || depth != 0 || run == 0 {
            return Err("unsupported control site type".into());
        }
        depths += run;
    }
    if depths != count {
        return Err("site depth count differs from control count".into());
    }
    array.align(4)?;
    let mut sites = Vec::with_capacity(count);
    for _ in 0..count {
        let site = array.record(0, false, SITE)?;
        sites.push(Site {
            name: site.text(0),
            id: site.number(2),
            flags: site.number(4).unwrap_or(0x33),
            tab_index: site.number(6).unwrap_or(0) as i16,
            class: site.number(7).unwrap_or(0x7fff),
            size: site.number(5).unwrap_or(0) as usize,
            position: site.pairs.get(&8).copied().unwrap_or((0, 0)),
            tag: site.text(1),
            tip: site.text(11),
            control_source: site.text(13),
            row_source: site.text(14),
        });
    }
    if array.left() != 0 {
        return Err("unaccounted control site data".into());
    }
    let size = form.has(10).then(|| form.size(10)).transpose()?;
    Ok((
        Container {
            caption: form.text(19),
            size,
            enabled: flags & 4 != 0,
            back_color: form.number(1),
            fore_color: form.number(2),
            border_color: form.number(18),
            border_style: form.small(7),
            special_effect: form.small(17),
            font,
            picture,
            properties,
            zoom: form.number(22),
            omitted,
        },
        sites,
    ))
}

pub(crate) fn stream<F: Read + Seek>(
    storage: &mut cfb::CompoundFile<F>,
    path: &Path,
) -> Result<Vec<u8>> {
    let mut bytes = Vec::new();
    storage
        .open_stream(path)
        .map_err(|error| format!("form stream {}: {error}", path.display()))?
        .take(MAX_STREAM + 1)
        .read_to_end(&mut bytes)
        .map_err(|error| error.to_string())?;
    if bytes.len() as u64 > MAX_STREAM {
        return Err(format!("form stream {} exceeds size limit", path.display()));
    }
    Ok(bytes)
}

/// The storage `i<ID>` of a nested container, whose number can have leading zeros.
fn child(storage: &Storage<'_>, parent: &Path, site: &Site) -> Result<PathBuf> {
    storage
        .read_storage(parent)
        .map_err(|error| error.to_string())?
        .find(|entry| {
            entry.is_storage()
                && site.id.is_some()
                && entry
                    .name()
                    .strip_prefix(['i', 'I'])
                    .and_then(|digits| digits.parse().ok())
                    == site.id
        })
        .map(|entry| entry.path().to_path_buf())
        .ok_or_else(|| format!("{} has no nested storage", site.name))
}

/// Adds the controls saved in the storage `path`, which belongs to `parent`, or to its `page`.
fn container(
    storage: &mut Storage<'_>,
    path: &Path,
    parent: Option<usize>,
    page: Option<usize>,
    controls: &mut Vec<PersistedControl>,
    missing: &mut Vec<String>,
    depth: usize,
) -> Result<Container> {
    if depth > MAX_DEPTH {
        return Err("controls are nested too deeply".into());
    }
    let (own, sites) = form_control(&stream(storage, &path.join("f"))?)?;
    // A form without controls of its own data may have no `o` stream.
    let objects = stream(storage, &path.join("o")).unwrap_or_default();
    let mut objects = Bytes::new(&objects);
    // A MultiPage holds its Pages, in the order of its `x` stream, and the strip with their tabs.
    let book = parent
        .filter(|&parent| page.is_none() && controls[parent].kind == ControlKind::MultiPage)
        .map(|parent| Ok::<_, String>((parent, page_ids(&stream(storage, &path.join("x"))?)?)))
        .transpose()?;
    for site in sites {
        let own_data = if site.flags & 1 << 4 != 0 {
            Some(objects.take(site.size)?)
        } else {
            None
        };
        if let Some((parent, ids)) = &book {
            match (site.class, own_data) {
                (7, None) => {
                    let page = ids
                        .iter()
                        .position(|id| Some(*id) == site.id)
                        .ok_or("page is not in its MultiPage")?;
                    let nested = child(storage, path, &site)?;
                    controls[*parent].pages[page].name = site.name;
                    let own = container(
                        storage,
                        &nested,
                        Some(*parent),
                        Some(page),
                        controls,
                        missing,
                        depth + 1,
                    )?;
                    let page = &mut controls[*parent].pages[page];
                    page.picture = own.picture;
                    page.properties.extend(own.properties);
                }
                (18, Some(data)) => {
                    let mut tabs = PersistedControl::new(site.name, ControlKind::TabStrip);
                    embedded(data, &mut tabs)?;
                    let book = &mut controls[*parent];
                    book.value = tabs.value;
                    book.properties.extend(tabs.properties);
                    book.omitted.extend(tabs.omitted);
                    for (page, tab) in book.pages.iter_mut().zip(tabs.pages) {
                        page.caption = tab.caption;
                        page.properties.extend(tab.properties);
                    }
                }
                _ => return Err("MultiPage holds something other than its pages".into()),
            }
            continue;
        }
        let Some(kind) = (match site.class {
            15 => Some(ControlKind::TextBox),
            class => ControlKind::cached(class),
        }) else {
            missing.push(site.name);
            continue;
        };
        if controls.len() >= MAX_CONTROLS {
            return Err("form has too many controls".into());
        }
        let nests = matches!(kind, ControlKind::Frame | ControlKind::MultiPage);
        if nests == own_data.is_some() {
            return Err(format!("{} is stored in an unknown way", site.name));
        }
        let nested = nests.then(|| child(storage, path, &site)).transpose()?;
        let mut control = PersistedControl::new(site.name, kind);
        control.parent = parent;
        control.page = page;
        control.left = points(site.position.0);
        control.top = points(site.position.1);
        control.tab_index = site.tab_index;
        control.tab_stop = site.flags & 1 != 0;
        control.visible = site.flags & 1 << 1 != 0;
        control.default_button = site.flags & 1 << 2 != 0;
        control.cancel_button = site.flags & 1 << 3 != 0;
        control.tag = site.tag;
        control.tip = site.tip;
        for (source, property) in [
            (&site.control_source, "ControlSource"),
            (&site.row_source, "RowSource"),
        ] {
            if !source.is_empty() {
                control.omitted.push(property);
            }
        }
        control.control_source = site.control_source;
        control.row_source = site.row_source;
        if let Some(data) = own_data {
            embedded(data, &mut control).map_err(|error| format!("{}: {error}", control.name))?;
            if site.class != 15 && control.kind != kind {
                return Err(format!("{} differs from its control class", control.name));
            }
        }
        let index = controls.len();
        controls.push(control);
        let Some(nested) = nested else { continue };
        if kind == ControlKind::MultiPage {
            let count = page_ids(&stream(storage, &nested.join("x"))?)?.len();
            controls[index].pages = vec![PersistedPage::default(); count];
        }
        let own = container(
            storage,
            &nested,
            Some(index),
            None,
            controls,
            missing,
            depth + 1,
        )?;
        let control = &mut controls[index];
        control.caption = own.caption;
        (control.width, control.height) = own
            .size
            .ok_or_else(|| format!("{} has no size", control.name))?;
        control.enabled = own.enabled;
        control.back_color = own.back_color;
        control.fore_color = own.fore_color;
        control.border_color = own.border_color;
        control.border_style = own.border_style;
        control.special_effect = own.special_effect;
        control.omitted.extend(own.omitted);
        if kind == ControlKind::Frame {
            control.picture = own.picture;
            control.properties.extend(own.properties);
        } else if own.picture.is_some() {
            control.omitted.push("Picture");
        }
        if let Some(font) = own.font {
            control.set_font(font);
        }
    }
    if objects.left() != 0 {
        return Err("unaccounted control stream data".into());
    }
    Ok(own)
}

/// The page IDs of a MultiPage in page order: a `PageProperties` for each page and one more, then
/// the `MultiPageProperties` (MS-OFORMS 2.1.2.3, 2.2.6).
fn page_ids(stream: &[u8]) -> Result<Vec<u32>> {
    let mut bytes = Bytes::new(stream);
    let mut records = 0;
    while bytes.left() > 0 {
        bytes.take(2)?;
        let size = bytes.packed(2)? as usize;
        let mut record = Bytes::new(bytes.take(size)?);
        if record.packed(4)? & 2 != 0 {
            let count = record.packed(4)? as usize;
            if count + 1 == records {
                return (0..count).map(|_| bytes.packed(4)).collect();
            }
        }
        records += 1;
    }
    Err("MultiPage has no page list".into())
}

/// Reads the properties in a control's own part of the `o` stream (MS-OFORMS 2.2.1 to 2.2.9).
pub(crate) fn embedded(data: &[u8], control: &mut PersistedControl) -> Result<()> {
    use ControlKind as K;
    let mut bytes = Bytes::new(data);
    // The mask bits of: size, VariousPropertyBits, ForeColor, BackColor, BorderColor,
    // BorderStyle, SpecialEffect, accelerator, Picture, MouseIcon.
    let (record, bits): (Record, [Option<u8>; 10]) = match control.kind {
        K::Label => (
            bytes.record(0x0200, false, LABEL)?,
            [
                Some(5),
                Some(2),
                Some(0),
                Some(1),
                Some(7),
                Some(8),
                Some(9),
                Some(11),
                Some(10),
                Some(12),
            ],
        ),
        K::CommandButton => (
            bytes.record(0x0200, false, COMMAND_BUTTON)?,
            [
                Some(5),
                Some(2),
                Some(0),
                Some(1),
                None,
                None,
                None,
                Some(8),
                Some(7),
                Some(10),
            ],
        ),
        K::SpinButton => (
            bytes.record(0x0200, false, SPIN_BUTTON)?,
            [
                Some(3),
                Some(2),
                Some(0),
                Some(1),
                None,
                None,
                None,
                None,
                None,
                Some(13),
            ],
        ),
        K::ScrollBar => (
            bytes.record(0x0200, false, SCROLL_BAR)?,
            [
                Some(3),
                Some(2),
                Some(0),
                Some(1),
                None,
                None,
                None,
                None,
                None,
                Some(16),
            ],
        ),
        K::TabStrip => (
            bytes.record(0x0200, false, TAB_STRIP)?,
            [
                Some(4),
                Some(18),
                Some(2),
                Some(1),
                None,
                None,
                None,
                None,
                None,
                Some(24),
            ],
        ),
        K::Image => (
            bytes.record(0x0200, false, IMAGE)?,
            [
                Some(9),
                Some(13),
                None,
                Some(4),
                Some(3),
                Some(5),
                Some(8),
                None,
                Some(10),
                Some(14),
            ],
        ),
        K::Frame | K::MultiPage => return Err("container has no data of its own".into()),
        _ => (
            bytes.record(0x0200, true, MORPH)?,
            [
                Some(8),
                Some(0),
                Some(2),
                Some(1),
                Some(25),
                Some(4),
                Some(26),
                Some(29),
                Some(28),
                Some(27),
            ],
        ),
    };
    let number = |at: usize| bits[at].and_then(|bit| record.number(bit));
    (control.width, control.height) = record.size(bits[0].unwrap_or_default())?;
    control.fore_color = number(2);
    // The record's default is the window color, also for the types whose own default is not.
    control.back_color = number(3).or(control.kind.is_check().then_some(0x8000_0005));
    control.border_color = number(4);
    control.border_style = number(5).map(|value| value as u8);
    control.special_effect = number(6).map(|value| value as u8);
    control.accelerator = number(7)
        .and_then(char::from_u32)
        .filter(|letter| *letter != '\0');
    match control.kind {
        K::Label | K::CommandButton => {
            control.caption = record.text(3);
            if control.kind == K::CommandButton && record.has(9) {
                control
                    .properties
                    .push(("TakeFocusOnClick", "False".into()));
            }
        }
        K::SpinButton | K::ScrollBar => {
            control.min = record.signed(5);
            control.max = record.signed(6);
            control.value = record.signed(7).unwrap_or(0).to_string();
            let changes = if control.kind == K::ScrollBar {
                [11, 12, 13]
            } else {
                [10, u8::MAX, 11]
            };
            control.small_change = record.signed(changes[0]);
            control.large_change = record.signed(changes[1]);
            control.orientation = record.signed(changes[2]);
        }
        K::TabStrip => {
            let (captions, names) = (record.texts(5), record.texts(17));
            control.pages = (0..captions.len().max(names.len()))
                .map(|tab| PersistedPage {
                    name: names.get(tab).cloned().unwrap_or_default(),
                    caption: captions.get(tab).cloned().unwrap_or_default(),
                    ..Default::default()
                })
                .collect();
            control.value = record.signed(0).unwrap_or(0).to_string();
            if let Some(style) = record.number(9) {
                control.properties.push(("Style", style.to_string()));
            }
            for (bit, property) in [(8, "TabOrientation"), (10, "MultiRow")] {
                if record.has(bit) {
                    control.omitted.push(property);
                }
            }
        }
        K::Image => {
            let style = fit(record.small(7), record.small(11), record.has(12));
            control.properties.extend(style);
        }
        _ => morph(&record, control)?,
    }
    let various = number(1).unwrap_or(match control.kind {
        K::Label | K::CommandButton | K::Image | K::ScrollBar | K::SpinButton | K::TabStrip => {
            0x0080_001b
        }
        _ => 0x2c80_081b,
    });
    control.enabled = various & 1 << 1 != 0;
    control.integral_height = various & 1 << 11 != 0;
    control.word_wrap = various & 1 << 23 != 0;
    control.multi_line = various & 1 << 31 != 0;
    control.set_various(various);
    // In the order of their bits.
    let mut pictures = [(8, "Picture"), (9, "MouseIcon")];
    pictures.sort_by_key(|(at, _)| bits[*at]);
    for (at, property) in pictures {
        if !bits[at].is_some_and(|bit| record.has(bit)) {
            continue;
        }
        let picture = bytes.picture()?;
        if property == "Picture" && !matches!(control.kind, K::CheckBox | K::OptionButton) {
            control.picture = Some(picture.to_vec());
        } else {
            control.omitted.push(property);
        }
    }
    let position = match control.kind {
        K::Label | K::CommandButton => record.number(4),
        K::ToggleButton => record.number(24),
        _ => None,
    };
    if let Some(position) = position {
        control.set_picture_position(position);
    }
    if control.kind.has_font() {
        control.set_font(text_props(&mut bytes)?);
    }
    if matches!(control.kind, K::ListBox | K::ComboBox) {
        // A `MorphDataColumnInfo` for each column up to the last one with a width of its own.
        let mut widths = Vec::new();
        for _ in 0..record.number(15).unwrap_or(0) {
            bytes.take(2)?;
            let size = bytes.packed(2)? as usize;
            let mut column = Bytes::new(bytes.take(size)?);
            let has_width = column.packed(4)? & 1 != 0;
            let width = has_width.then(|| column.packed(4)).transpose()?;
            widths.push(
                width
                    .map(|width| points(width as i32))
                    .filter(|width| *width >= 0.0),
            );
        }
        control.set_column_widths(&widths);
    }
    if control.kind == K::TabStrip {
        // Visible and Enabled for each tab.
        let tabs = record.number(22).unwrap_or(0) as usize;
        for tab in 0..tabs {
            let flags = bytes.packed(4)?;
            let Some(page) = control.pages.get_mut(tab) else {
                continue;
            };
            for (bit, property) in [(0, "Visible"), (1, "Enabled")] {
                if flags & 1 << bit == 0 {
                    page.properties.push((property, "False".into()));
                }
            }
        }
    }
    if bytes.left() != 0 {
        return Err("unaccounted control data".into());
    }
    Ok(())
}

/// `data`, the record of a control of `kind` and what follows it, with these `properties` as running
/// controls give them ([`crate::sheet::SheetState`]). Everything else stays as it is. `None` where the
/// record has them already.
pub(crate) fn rewritten(
    data: &[u8],
    kind: ControlKind,
    properties: &[(String, String)],
) -> Result<Option<Vec<u8>>> {
    use ControlKind as K;
    let (wide, layout) = layout(kind)?;
    let mut bytes = Bytes::new(data);
    let mut record = bytes.record(0x0200, wide, layout)?;
    let morph = kind.is_morph();
    // The mask bits of VariousPropertyBits, ForeColor and BackColor, and the bits that are set in a
    // record without the first.
    let (various, fore, back) = match kind {
        K::TabStrip => (18, Some(2), 1),
        K::Image => (13, None, 4),
        _ if morph => (0, Some(2), 1),
        _ => (2, Some(0), 1),
    };
    let default_bits = if morph { 0x2c80_081b } else { 0x0080_001b };
    let is_bar = matches!(kind, K::ScrollBar | K::SpinButton);
    let mut changed = false;
    let mut font = None;
    for (property, value) in properties {
        let number = || {
            let number = value.parse::<i32>();
            number.map_err(|_| format!("{property} is {value:?}"))
        };
        let bit = match property.as_str() {
            "Enabled" | "Locked" => {
                let flag = 1 << if property == "Enabled" { 1 } else { 2 };
                let bits = record.number(various).unwrap_or(default_bits);
                let now = if value == "1" {
                    bits | flag
                } else {
                    bits & !flag
                };
                if now != bits {
                    record.set_number(various, now);
                    changed = true;
                }
                continue;
            }
            "Place" => {
                let place: Vec<f64> = value.split(' ').flat_map(str::parse).collect();
                let [.., width, height] = place[..] else {
                    return Err(format!("{property} is {value:?}"));
                };
                let size = (himetric(width), himetric(height));
                if record.pairs.get(&size_bit(kind)) != Some(&size) {
                    record.set_pair(size_bit(kind), size);
                    changed = true;
                }
                continue;
            }
            "Font" if kind.has_font() => {
                font = Some(value);
                continue;
            }
            "Caption" | "Value" if morph || property == "Caption" => {
                let bit = match property.as_str() {
                    "Value" => 22,
                    _ if morph => 23,
                    _ if matches!(kind, K::Label | K::CommandButton) => 3,
                    _ => continue,
                };
                let saved = record.text(bit);
                let same = saved == *value || kind.is_check() && saved.is_empty() && value == "0";
                if !same {
                    record.set_text(bit, value)?;
                    changed = true;
                }
                continue;
            }
            "Value" if is_bar => 7,
            "Value" if kind == K::TabStrip => 0,
            "ForeColor" => match fore {
                Some(bit) => bit,
                None => continue,
            },
            "BackColor" => back,
            "Min" if is_bar => 5,
            "Max" if is_bar => 6,
            "SmallChange" if kind == K::ScrollBar => 11,
            "SmallChange" if is_bar => 10,
            "LargeChange" if kind == K::ScrollBar => 12,
            _ => continue,
        };
        let value = number()? as u32;
        let saved = record.number(bit);
        if saved != Some(value) && !(property == "Value" && saved.is_none() && value == 0) {
            record.set_number(bit, value);
            changed = true;
        }
    }
    // The font follows the pictures.
    let start = bytes.at;
    let mut own_font = None;
    if let Some(font) = font {
        let pictures = match kind {
            K::Label => 1 << 10 | 1 << 12,
            K::CommandButton => 1 << 7 | 1 << 10,
            K::TabStrip => 1 << 24,
            _ => 1 << 27 | 1 << 28,
        };
        for _ in 0..(record.mask & pictures).count_ones() {
            bytes.picture()?;
        }
        let pictures = bytes.at;
        let mut saved = bytes.record(0x0200, false, TEXT_PROPS)?;
        if set_font(&mut saved, font)? {
            let font = saved.write(0x0200, false, TEXT_PROPS)?;
            own_font = Some([&data[start..pictures], &font].concat());
        }
    }
    if !changed && own_font.is_none() {
        return Ok(None);
    }
    let mut own = record.write(0x0200, wide, layout)?;
    match own_font {
        Some(font) => own.extend(font),
        None => bytes.at = start,
    }
    own.extend(&data[bytes.at..]);
    Ok(Some(own))
}

/// Give a `TextProps` the font `font`: its size, its effects (1 bold, 2 italic, 4 underline, 8
/// strikethrough), its weight and its name. Whether that changes the record.
fn set_font(record: &mut Record, font: &str) -> Result<bool> {
    let bad = || format!("Font is {font:?}");
    let mut parts = font.splitn(4, ' ');
    let mut part = || parts.next().ok_or_else(bad);
    let size: f64 = part()?.parse().map_err(|_| bad())?;
    let effects: u32 = part()?.parse().map_err(|_| bad())?;
    let weight: u32 = part()?.parse().map_err(|_| bad())?;
    let name = part()?;
    let mut changed = false;
    let mut number = |record: &mut Record, bit, value, default| {
        if record.number(bit).unwrap_or(default) != value {
            record.set_number(bit, value);
            changed = true;
        }
    };
    let saved = record.number(1).unwrap_or(0);
    number(record, 1, saved & !15 | effects, 0);
    number(record, 2, (size * 20.0).round() as u32, 160);
    let regular = if saved & 1 != 0 { 700 } else { 400 };
    number(record, 7, weight, regular);
    if !(record.has(0) && record.text(0) == name) {
        record.set_text(0, name)?;
        changed = true;
    }
    Ok(changed)
}

fn himetric(points: f64) -> i32 {
    (points * 2540.0 / 72.0).round() as i32
}

/// The mask bit of a control's size.
fn size_bit(kind: ControlKind) -> u8 {
    use ControlKind as K;
    match kind {
        K::Label | K::CommandButton => 5,
        K::SpinButton | K::ScrollBar => 3,
        K::TabStrip => 4,
        K::Image => 9,
        _ => 8,
    }
}

/// The record of a control of `kind` with the format's defaults, `size` in points, and the font of a
/// new control.
pub(crate) fn new_record(kind: ControlKind, size: (f64, f64)) -> Result<Vec<u8>> {
    use ControlKind as K;
    let (wide, layout) = layout(kind)?;
    let mut record = Record::default();
    record.set_pair(size_bit(kind), (himetric(size.0), himetric(size.1)));
    let style = match kind {
        K::ListBox => 2,
        K::ComboBox => 3,
        K::CheckBox => 4,
        K::OptionButton => 5,
        K::ToggleButton => 6,
        _ => 0,
    };
    if style != 0 {
        record.set_number(6, style);
    }
    let mut bytes = record.write(0x0200, wide, layout)?;
    if kind.has_font() {
        let mut font = Record::default();
        font.set_text(0, "Tahoma")?;
        font.set_number(2, 165);
        bytes.extend(font.write(0x0200, false, TEXT_PROPS)?);
    }
    Ok(bytes)
}

/// Whether the mask of the record of a control of `kind` has 64 bits, and its properties.
fn layout(kind: ControlKind) -> Result<(bool, &'static [(u8, Field)])> {
    use ControlKind as K;
    Ok(match kind {
        K::Label => (false, LABEL),
        K::CommandButton => (false, COMMAND_BUTTON),
        K::SpinButton => (false, SPIN_BUTTON),
        K::ScrollBar => (false, SCROLL_BAR),
        K::TabStrip => (false, TAB_STRIP),
        K::Image => (false, IMAGE),
        K::Frame | K::MultiPage => return Err("container has no data of its own".into()),
        _ => (true, MORPH),
    })
}

/// The properties of a `MorphDataControl` (MS-OFORMS 2.2.5).
fn morph(record: &Record, control: &mut PersistedControl) -> Result<()> {
    let style = record.number(6).unwrap_or(1);
    control.kind = ControlKind::styled(style).ok_or("unknown display style")?;
    control.caption = record.text(23);
    control.value = record.text(22);
    control.group_name = record.text(32);
    control.bound_column = record.number(11).map(|column| column as u16);
    control.text_column = record.number(12).map(|column| column as u16 as i16);
    control.column_count = record.number(13).map(|count| count as i16);
    control.multi_select = record.small(21);
    let kind = control.kind;
    let is_combo = kind == ControlKind::ComboBox;
    let is_text = kind == ControlKind::TextBox;
    let number = |bit| record.number(bit).unwrap_or(0);
    if (is_text || is_combo) && number(3) != 0 {
        control
            .properties
            .push(("MaxLength", number(3).to_string()));
    }
    if let Some(letter) = char::from_u32(number(9)).filter(|letter| is_text && *letter != '\0') {
        control.set_letter("PasswordChar", letter);
    }
    if is_combo {
        if number(10) != 0 {
            let width = points(number(10) as i32);
            control
                .properties
                .push(("ListWidth", format!("{width:.2}")));
        }
        if let Some(rows) = record.number(14) {
            control.properties.push(("ListRows", rows.to_string()));
        }
        if style == 7 {
            control.properties.push(("Style", "2".into()));
        }
    }
    if is_text && number(5) != 0 {
        control
            .properties
            .push(("ScrollBars", number(5).to_string()));
    }
    if number(17) != 0 {
        control
            .properties
            .push(("ListStyle", number(17).to_string()));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use calcvba_office::{OfficeFile, ReadLimits};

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
