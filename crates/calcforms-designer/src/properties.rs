use super::*;
use ControlKind as K;

#[derive(Clone, Copy)]
enum Field {
    Text(u8),
    Color(u8, u32),
    Number(u8, i32, i32, i32),
    Flag(u8, u32, u32),
    /// A number of so many bits at a place in a number whose default is the last.
    Bits(u8, u32, u32, u32),
    /// The property is the other way round of `Bits` with one bit.
    Not(u8, u32, u32),
    /// The record names the bit where the property is not the default, given here.
    Named(u8, bool),
    /// A letter or nothing.
    Letter(u8),
    /// `fmPicturePosition`, which the file has as two places.
    Beside(u8),
    /// Points. The file has 0.01 mm.
    Length(u8),
    /// The horizontal or vertical half of a pair, in points.
    Half(u8, bool),
    /// `fmStyle` of a ComboBox: 0 takes text, 2 only what is in the list.
    Style,
}
use self::Field::*;

fn properties(kind: Option<K>, container: bool) -> Vec<(&'static str, Field)> {
    let mut rows = vec![];
    if container {
        rows.extend([
            ("BackColor", Color(1, 0x8000000f)),
            ("ForeColor", Color(2, 0x80000012)),
            ("Enabled", Flag(6, 4, 4)),
            ("BorderColor", Color(18, 0x80000012)),
            ("BorderStyle", Number(7, 0, 0, 1)),
            ("SpecialEffect", Number(17, 0, 0, 6)),
            ("Zoom", Number(22, 100, 10, 400)),
            ("Cycle", Number(16, 0, 0, 2)),
            ("MousePointer", Number(8, 0, 0, 99)),
            ("ScrollBars", Bits(9, 0, 2, 0xc)),
            ("KeepScrollBarsVisible", Bits(9, 2, 2, 0xc)),
            ("VerticalScrollBarSide", Bits(9, 4, 1, 0xc)),
            ("ScrollWidth", Half(11, true)),
            ("ScrollHeight", Half(11, false)),
            ("ScrollLeft", Half(12, true)),
            ("ScrollTop", Half(12, false)),
            ("PictureSizeMode", Number(25, 0, 0, 3)),
            ("PictureAlignment", Number(23, 2, 0, 4)),
            ("PictureTiling", Named(24, false)),
        ]);
        if kind == Some(K::Frame) {
            rows.push(("Caption", Text(19)))
        }
        if kind == Some(K::MultiPage) {
            // It is drawn by its tab strip.
            rows.retain(|(name, _)| matches!(*name, "BackColor" | "ForeColor" | "Enabled"));
        }
        return rows;
    }
    let Some(k) = kind else { return rows };
    let morph = k.is_morph();
    let various = match k {
        K::TabStrip => 18,
        K::Image => 13,
        _ if morph => 0,
        _ => 2,
    };
    let default = match k {
        _ if morph => 0x2c80081b,
        K::Label => 0x0080001b,
        _ => 0x1b,
    };
    rows.extend([
        ("Enabled", Flag(various, 2, default)),
        (
            "BackColor",
            Color(
                if k == K::Image { 4 } else { 1 },
                if morph { 0x80000005 } else { 0x8000000f },
            ),
        ),
    ]);
    if k != K::Image {
        rows.push((
            "ForeColor",
            Color(
                if morph || k == K::TabStrip { 2 } else { 0 },
                if morph { 0x80000008 } else { 0x80000012 },
            ),
        ))
    }
    if k.has_caption() {
        rows.push(("Caption", Text(if morph { 23 } else { 3 })))
    }
    if k.is_check() || matches!(k, K::TextBox | K::Label | K::CommandButton) {
        rows.push(("WordWrap", Flag(various, 1 << 23, default)));
    }
    let is_edit = matches!(k, K::TextBox | K::ComboBox);
    let is_list = matches!(k, K::ListBox | K::ComboBox);
    if k.has_caption() || is_edit || k == K::Image {
        rows.push(("BackStyle", Bits(various, 3, 1, default)));
        rows.push(if k == K::Image {
            ("AutoSize", Named(2, false))
        } else {
            ("AutoSize", Flag(various, 1 << 28, default))
        });
    }
    if k == K::CommandButton {
        rows.push(("Locked", Flag(2, 4, default)));
        rows.push(("TakeFocusOnClick", Named(9, true)));
    }
    if k.has_caption() {
        let (letter, position) = match k {
            _ if morph => (29, 24),
            K::Label => (11, 4),
            _ => (8, 4),
        };
        rows.push(("Accelerator", Letter(letter)));
        rows.push(("PicturePosition", Beside(position)));
    }
    let pointer = match k {
        _ if morph => 7,
        K::SpinButton => 14,
        K::ScrollBar => 4,
        _ => 6,
    };
    rows.push(("MousePointer", Number(pointer, 0, 0, 99)));
    if matches!(k, K::CheckBox | K::OptionButton) {
        rows.push(("Alignment", Not(0, 13, default)));
    }
    if is_edit {
        rows.extend([
            ("AutoTab", Flag(0, 1 << 30, default)),
            ("AutoWordSelect", Flag(0, 1 << 27, default)),
            ("DragBehavior", Bits(0, 19, 1, default)),
            ("DropButtonStyle", Number(20, 1, 0, 3)),
            ("EnterFieldBehavior", Bits(0, 21, 1, default)),
            ("HideSelection", Flag(0, 1 << 29, default)),
            ("SelectionMargin", Flag(0, 1 << 26, default)),
            ("ShowDropButtonWhen", Number(18, 0, 0, 2)),
        ]);
    }
    if is_edit || is_list {
        rows.push(("IMEMode", Bits(0, 15, 4, default)));
    }
    if is_list {
        rows.extend([
            ("ColumnHeads", Flag(0, 1 << 10, default)),
            ("MatchEntry", Number(16, 2, 0, 2)),
            ("TextColumn", Number(12, -1, -1, 255)),
        ]);
    }
    if morph {
        rows.extend([
            ("Value", Text(22)),
            ("Locked", Flag(0, 4, default)),
            ("BorderColor", Color(25, 0x80000006)),
            ("BorderStyle", Number(4, 0, 0, 1)),
            ("SpecialEffect", Number(26, 2, 0, 6)),
        ]);
    }
    if k.is_check() {
        rows.push(("GroupName", Text(32)));
        rows.push(("TripleState", Flag(21, 1, 0)))
    }
    if matches!(k, K::TextBox | K::ComboBox) {
        rows.push(("MaxLength", Number(3, 0, 0, i32::MAX)))
    }
    if k == K::TextBox {
        rows.extend([
            ("MultiLine", Flag(0, 1 << 31, default)),
            ("ScrollBars", Number(5, 0, 0, 3)),
            ("IntegralHeight", Flag(0, 1 << 11, default)),
            ("EnterKeyBehavior", Flag(0, 1 << 20, default)),
            ("TabKeyBehavior", Flag(0, 1 << 22, default)),
            ("PasswordChar", Letter(9)),
        ]);
    }
    if matches!(k, K::ListBox | K::ComboBox) {
        rows.extend([
            ("ColumnCount", Number(13, 1, -1, 255)),
            ("BoundColumn", Number(11, 1, 0, 255)),
            ("ListStyle", Number(17, 0, 0, 1)),
        ]);
        if k == K::ListBox {
            rows.push(("MultiSelect", Number(21, 0, 0, 2)));
            rows.push(("IntegralHeight", Flag(0, 1 << 11, default)))
        } else {
            rows.extend([
                ("ListRows", Number(14, 8, 1, 32767)),
                ("ListWidth", Length(10)),
                ("MatchRequired", Flag(0, 1 << 12, default)),
                ("Style", Style),
            ])
        }
    }
    if matches!(k, K::Image | K::Label) {
        let (border, style, effect) = if k == K::Image { (3, 5, 8) } else { (7, 8, 9) };
        rows.extend([
            ("BorderColor", Color(border, 0x80000006)),
            ("BorderStyle", Number(style, i32::from(k == K::Image), 0, 1)),
            ("SpecialEffect", Number(effect, 0, 0, 6)),
        ]);
    }
    if k == K::Image {
        rows.extend([
            ("PictureSizeMode", Number(7, 0, 0, 3)),
            ("PictureAlignment", Number(11, 2, 0, 4)),
            ("PictureTiling", Named(12, false)),
        ]);
    }
    if matches!(k, K::ScrollBar | K::SpinButton) {
        let scroll = k == K::ScrollBar;
        let num = |bit, d| Number(bit, d, i32::MIN, i32::MAX);
        rows.extend([
            ("Min", num(5, 0)),
            ("Max", num(6, if scroll { 32767 } else { 100 })),
            ("Value", num(7, 0)),
            (
                "SmallChange",
                Number(if scroll { 11 } else { 10 }, 1, 0, i32::MAX),
            ),
            (
                "Orientation",
                Number(if scroll { 13 } else { 11 }, -1, -1, 1),
            ),
            (
                "Delay",
                Number(if scroll { 15 } else { 12 }, 50, 0, i32::MAX),
            ),
        ]);
        if scroll {
            rows.push(("LargeChange", Number(12, 1, 0, i32::MAX)));
            rows.push(("ProportionalThumb", Flag(14, 0xffff, 0xffff)))
        }
    }
    if k == K::TabStrip {
        rows.extend([
            ("Value", Number(0, -1, -1, 32767)),
            ("Style", Number(9, 0, 0, 2)),
            ("TabOrientation", Number(8, 0, 0, 3)),
            ("MultiRow", Named(10, false)),
            ("TabFixedWidth", Length(11)),
            ("TabFixedHeight", Length(12)),
        ])
    }
    rows
}
fn site_rows(kind: Option<K>) -> Vec<(&'static str, Field)> {
    let mut rows = vec![
        ("Tag", Text(1)),
        ("ControlTipText", Text(11)),
        ("TabIndex", Number(6, 0, 0, 32767)),
        ("TabStop", Flag(4, 1, 0x33)),
        ("Visible", Flag(4, 2, 0x33)),
        ("HelpContextID", Number(3, 0, i32::MIN, i32::MAX)),
    ];
    if kind == Some(K::CommandButton) {
        rows.extend([("Default", Flag(4, 4, 0x33)), ("Cancel", Flag(4, 8, 0x33))])
    }
    if matches!(kind, Some(K::ComboBox | K::ListBox)) {
        rows.push(("RowSource", Text(14)))
    }
    if kind.is_some_and(|k| k.is_morph()) {
        rows.push(("ControlSource", Text(13)))
    }
    rows
}
pub(super) fn color(v: &Value) -> Result<u32> {
    v.as_i64()
        .filter(|v| (-2147483648..=4294967295).contains(v))
        .map(|v| v as u32)
        .ok_or("expected an OLE color number".into())
}
impl Field {
    fn get(self, r: &Record) -> Value {
        match self {
            Text(b) => r.text(b).into(),
            Color(b, d) => r.number(b).unwrap_or(d).into(),
            // -1 in a place of 16 bits.
            Number(b, _, -1, max) if max < 0xffff && r.number(b) == Some(0xffff) => (-1).into(),
            Number(b, d, ..) => r.signed(b).unwrap_or(d).into(),
            Flag(b, m, d) => (r.number(b).unwrap_or(d) & m != 0).into(),
            Bits(b, at, width, d) => (r.number(b).unwrap_or(d) >> at & ((1 << width) - 1)).into(),
            Not(b, at, d) => (1 - (r.number(b).unwrap_or(d) >> at & 1)).into(),
            Named(b, d) => (r.has(b) != d).into(),
            Letter(b) => r
                .number(b)
                .and_then(char::from_u32)
                .filter(|letter| *letter != '\0')
                .map(String::from)
                .unwrap_or_default()
                .into(),
            Beside(b) => {
                let saved = r.number(b).unwrap_or(PICTURE_PLACES[7]);
                let at = PICTURE_PLACES.iter().position(|place| *place == saved);
                at.unwrap_or(7).into()
            }
            Length(b) => points(r.signed(b).unwrap_or(0)).into(),
            Half(b, across) => {
                let (x, y) = r.pair(b).unwrap_or_default();
                points(if across { x } else { y }).into()
            }
            // 7 is a list without a text to type in.
            Style => (if r.number(6) == Some(7) { 2 } else { 0 }).into(),
        }
    }
    fn write(self, r: &mut Record, v: &Value) -> Result<()> {
        match self {
            Text(b) => r.set_text(b, v.as_str().ok_or("expected text")?)?,
            Color(b, _) => r.set_number(b, color(v)?),
            Number(b, _, min, max) => {
                let number = v
                    .as_i64()
                    .and_then(|i| i32::try_from(i).ok())
                    .filter(|i| (min..=max).contains(i))
                    .ok_or_else(|| format!("expected an integer from {min} to {max}"))?;
                r.set_number(b, number as u32)
            }
            Flag(b, m, d) => {
                let old = r.number(b).unwrap_or(d);
                r.set_number(
                    b,
                    if v.as_bool().ok_or("expected true or false")? {
                        old | m
                    } else {
                        old & !m
                    },
                );
            }
            Bits(b, at, width, d) => {
                let most = (1u32 << width) - 1;
                let number = v
                    .as_u64()
                    .filter(|number| *number <= u64::from(most))
                    .ok_or_else(|| format!("expected an integer from 0 to {most}"))?;
                let old = r.number(b).unwrap_or(d);
                r.set_number(b, old & !(most << at) | (number as u32) << at)
            }
            Not(b, at, d) => {
                let number = v
                    .as_u64()
                    .filter(|number| *number < 2)
                    .ok_or("expected 0 or 1")?;
                Bits(b, at, 1, d).write(r, &json!(1 - number))?
            }
            Named(b, d) => {
                if v.as_bool().ok_or("expected true or false")? == d {
                    r.clear(b)
                } else {
                    r.set_flag(b)
                }
            }
            Letter(b) => {
                let text = v.as_str().ok_or("expected text")?;
                // One UTF-16 unit is what the file holds.
                r.set_number(b, text.encode_utf16().next().unwrap_or(0).into())
            }
            Beside(b) => {
                let at = v
                    .as_u64()
                    .filter(|at| *at < PICTURE_PLACES.len() as u64)
                    .ok_or("expected an integer from 0 to 12")?;
                r.set_number(b, PICTURE_PLACES[at as usize])
            }
            Length(b) => {
                let length = v
                    .as_f64()
                    .filter(|length| (0.0..=32767.0).contains(length))
                    .ok_or("expected a length from 0 to 32767")?;
                r.set_number(b, himetric(length) as u32)
            }
            Half(b, across) => {
                let length = v
                    .as_f64()
                    .filter(|length| (0.0..=32767.0).contains(length))
                    .ok_or("expected a length from 0 to 32767")?;
                let (x, y) = r.pair(b).unwrap_or_default();
                let own = himetric(length);
                r.set_pair(b, if across { (own, y) } else { (x, own) })
            }
            Style => {
                let style = v
                    .as_u64()
                    .filter(|style| matches!(style, 0 | 2))
                    .ok_or("expected 0 or 2")?;
                r.set_number(6, if style == 2 { 7 } else { 3 })
            }
        }
        Ok(())
    }
}

pub(super) fn place(n: &mut Node, c: &Value) -> Result<()> {
    if c.get("left").is_some() || c.get("top").is_some() {
        let (x, y) = n.position();
        n.site.set_pair(
            8,
            (
                coord(numeric(c, "left", x)?)?,
                coord(numeric(c, "top", y)?)?,
            ),
        );
    }
    if c.get("width").is_some() || c.get("height").is_some() {
        let (w, h) = n.size()?;
        let w = dim(numeric(c, "width", w)?)?;
        let h = dim(numeric(c, "height", h)?)?;
        if let Some(folder) = &mut n.nested {
            folder.form.record.set_pair(10, (himetric(w), himetric(h)));
        } else {
            n.change_record(|r, kind| {
                r.set_pair(size_bit(kind), (himetric(w), himetric(h)));
                Ok(())
            })?
        }
    }
    Ok(())
}
pub(super) fn set(n: &mut Node, key: &str, value: &Value) -> Result<()> {
    if matches!(key, "Left" | "Top" | "Width" | "Height") {
        return place(n, &json!({(key.to_lowercase()):value}));
    }
    if key == "Picture" {
        return n.set_picture(&picture_data(value)?);
    }
    let kind = n.kind();
    if kind.is_none() && n.class() != 7 {
        return Err("external control properties are read-only".into());
    }
    if let Some((_, field)) = site_rows(kind).into_iter().find(|(k, _)| *k == key) {
        return field.write(&mut n.site, value);
    }
    if key == "Font" && kind.is_some_and(K::has_font) && n.nested.is_none() {
        let prop = (
            "Font".into(),
            value.as_str().ok_or("expected font description")?.into(),
        );
        if let Some(bytes) = rewritten(&n.object, kind.unwrap(), &[prop])? {
            n.object = bytes
        }
        return Ok(());
    }
    if key == "TextAlign" && kind.is_some_and(aligns_text) {
        let align = value.as_u64().ok_or("expected an integer from 1 to 3")?;
        return n.set_text_align(align as u32);
    }
    if key == "ColumnWidths" && matches!(kind, Some(K::ListBox | K::ComboBox)) {
        return n.set_column_widths(&widths(value.as_str().ok_or("expected text")?)?);
    }
    if kind == Some(K::MultiPage) && OF_THE_STRIP.contains(&key) {
        let strip = n
            .nested
            .as_mut()
            .and_then(|f| f.children.iter_mut().find(|s| s.class() == 18))
            .ok_or("missing tab strip")?;
        return set(strip, key, value);
    }
    if key == "Font" {
        if let Some(folder) = &mut n.nested {
            return folder
                .form
                .set_font(value.as_str().ok_or("expected font description")?);
        }
    }
    let (_, field) = properties(kind, n.nested.is_some())
        .into_iter()
        .find(|(k, _)| *k == key)
        .ok_or_else(|| format!("{key} is not editable on {}", n.name()))?;
    if let Some(folder) = &mut n.nested {
        return field.write(&mut folder.form.record, value);
    }
    n.change_record(|r, _| field.write(r, value))
}

/// What a MultiPage shows of the tab strip that it consists of.
const OF_THE_STRIP: [&str; 7] = [
    "Value",
    "Style",
    "TabOrientation",
    "MultiRow",
    "TabFixedWidth",
    "TabFixedHeight",
    "Font",
];
/// The font of a form or Frame whose file names none.
const NO_FONT: &str = "8.25 0 400 Tahoma";

/// A button's caption is always centred.
fn aligns_text(kind: K) -> bool {
    kind.is_morph() && kind != K::ToggleButton || kind == K::Label
}
/// `ColumnWidths` in words: points for each column, nothing for one that the list sizes itself.
fn widths_text(widths: &[Option<f64>]) -> String {
    let widths: Vec<_> = widths
        .iter()
        .map(|width| {
            width.map_or(String::new(), |width| {
                format!("{} pt", (width * 100.0).round() / 100.0)
            })
        })
        .collect();
    widths.join(";")
}
fn widths(text: &str) -> Result<Vec<Option<f64>>> {
    if text.trim().is_empty() {
        return Ok(vec![]);
    }
    text.split(';')
        .map(|part| {
            let part = part.trim();
            let digits = part.trim_end_matches(|letter: char| letter.is_alphabetic());
            if part.is_empty() {
                return Ok(None);
            }
            let unit = match part[digits.len()..].to_lowercase().as_str() {
                "" | "pt" => 1.0,
                "in" => 72.0,
                "cm" => 72.0 / 2.54,
                _ => return Err(format!("{part:?} is not a column width")),
            };
            let width: f64 = digits
                .trim()
                .parse()
                .map_err(|_| format!("{part:?} is not a column width"))?;
            if width == -1.0 {
                return Ok(None);
            }
            Some(width * unit)
                .filter(|width| (0.0..=32767.0).contains(width))
                .map(Some)
                .ok_or_else(|| format!("{part:?} is not a column width"))
        })
        .collect()
}

/// The properties that the text part of the form's file has, with what they are without a line
/// there. A number that is yes or no in the file is -1 and 0.
const HEADER: [(&str, HeaderValue); 8] = [
    ("Caption", HeaderValue::Text),
    ("Tag", HeaderValue::Text),
    ("StartUpPosition", HeaderValue::Number(1, 0, 3)),
    ("ShowModal", HeaderValue::Flag(true)),
    ("RightToLeft", HeaderValue::Flag(false)),
    ("WhatsThisButton", HeaderValue::Flag(false)),
    ("WhatsThisHelp", HeaderValue::Flag(false)),
    ("HelpContextID", HeaderValue::Number(0, i64::MIN, i64::MAX)),
];
#[derive(Clone, Copy)]
enum HeaderValue {
    Text,
    Flag(bool),
    Number(i64, i64, i64),
}
/// What a form itself has besides its place and picture.
pub(super) fn describe_form(file: &FormFile) -> Result<Value> {
    let mut item = json!({});
    for (name, field) in properties(None, true) {
        item[name] = field.get(&file.root.form.record);
    }
    item["DrawBuffer"] = file.root.form.record.number(27).unwrap_or(32000).into();
    item["Font"] = file
        .root
        .form
        .font()?
        .unwrap_or_else(|| NO_FONT.into())
        .into();
    for (name, kind) in HEADER {
        let line = file.header.get(name);
        // A comment may follow a number.
        let number = line.and_then(|line| {
            let line = line.split('\'').next().unwrap_or_default();
            line.trim().parse::<i64>().ok()
        });
        item[name] = match kind {
            HeaderValue::Text => line
                .map(|line| line.strip_prefix('"').unwrap_or(line))
                .map(|line| line.strip_suffix('"').unwrap_or(line))
                .unwrap_or_default()
                .replace("\"\"", "\"")
                .into(),
            HeaderValue::Flag(default) => number.map_or(default, |number| number != 0).into(),
            HeaderValue::Number(default, ..) => number.unwrap_or(default).into(),
        };
    }
    Ok(item)
}
pub(super) fn set_form(file: &mut FormFile, key: &str, value: &Value) -> Result<()> {
    if let Some((_, kind)) = HEADER.into_iter().find(|(name, _)| *name == key) {
        let line = match kind {
            HeaderValue::Text => {
                let text = value.as_str().ok_or("expected text")?;
                format!("\"{}\"", text.replace('"', "\"\""))
            }
            HeaderValue::Flag(_) => match value.as_bool().ok_or("expected true or false")? {
                true => "-1  'True".into(),
                false => "0   'False".into(),
            },
            HeaderValue::Number(_, least, most) => {
                let number = value
                    .as_i64()
                    .filter(|number| (least..=most).contains(number))
                    .ok_or("expected an integer in the range of the property")?;
                match (key, number) {
                    ("StartUpPosition", 0) => "0  'Manual".into(),
                    ("StartUpPosition", 1) => "1  'CenterOwner".into(),
                    ("StartUpPosition", 2) => "2  'CenterScreen".into(),
                    ("StartUpPosition", _) => "3  'Windows Default".into(),
                    _ => number.to_string(),
                }
            }
        };
        return file.header.set(key, &line);
    }
    let form = &mut file.root.form;
    match key {
        "Picture" => return form.set_picture(&picture_data(value)?),
        "Font" => return form.set_font(value.as_str().ok_or("expected font description")?),
        "DrawBuffer" => {
            let size = value
                .as_u64()
                .filter(|size| (16000..=1_048_576).contains(size))
                .ok_or("expected an integer from 16000 to 1048576")?;
            form.record.set_number(27, size as u32);
            return Ok(());
        }
        _ => {}
    }
    let (_, field) = properties(None, true)
        .into_iter()
        .find(|(name, _)| *name == key)
        .ok_or_else(|| format!("{key} is not a property of a form"))?;
    field.write(&mut form.record, value)
}

pub(super) fn describe(n: &Node) -> Result<Value> {
    let kind = n.kind();
    let (x, y) = n.position();
    let (w, h) = n.size().unwrap_or((72., 18.));
    let mut item = json!({"Name":n.name(),"kind":kind.map(K::class_name).unwrap_or(if n.class()==7{"Page"}else{"External"}),"Left":x,"Top":y,"Width":w,"Height":h});
    if n.accepts_picture() {
        item["Picture"] = picture_name(n.picture()?);
    }
    for (name, field) in site_rows(kind) {
        item[name] = field.get(&n.site)
    }
    let r = if let Some(sub) = &n.nested {
        if let Some(font) = sub.form.font()? {
            item["Font"] = font.into();
        } else if kind != Some(K::MultiPage) {
            item["Font"] = NO_FONT.into();
        }
        sub.form.record.clone()
    } else if let Some(k) = kind {
        let (wide, layout) = layout(k)?;
        let mut control = PersistedControl::new(n.name(), k);
        embedded(&n.object, &mut control)?;
        if k.has_font() {
            item["Font"] = described(
                control.font_size,
                [
                    control.bold,
                    control.italic,
                    control.underline,
                    control.strikethrough,
                ],
                &control.font_name,
            )
            .into();
        }
        if aligns_text(k) {
            item["TextAlign"] = n.text_align()?.into();
        }
        if matches!(k, K::ListBox | K::ComboBox) {
            item["ColumnWidths"] = widths_text(&n.column_widths()?).into();
        }
        if k == K::TabStrip {
            item["tabs"] = json!(control.pages.iter().map(|p| &p.caption).collect::<Vec<_>>())
        }
        Bytes::new(&n.object).record(0x0200, wide, layout)?
    } else {
        return Ok(item);
    };
    for (name, field) in properties(kind, n.nested.is_some()) {
        item[name] = field.get(&r)
    }
    if kind == Some(K::MultiPage) {
        item["tabs"] = json!(n.tab_items()?.into_iter().map(|i| i.1).collect::<Vec<_>>());
        let strip = n
            .nested
            .as_ref()
            .and_then(|f| f.children.iter().find(|s| s.class() == 18))
            .ok_or("missing tab strip")?;
        let strip = describe(strip)?;
        for name in OF_THE_STRIP {
            item[name] = strip[name].clone();
        }
    }
    Ok(item)
}

pub(super) fn picture_data(value: &Value) -> Result<Vec<u8>> {
    use calcforms_pal::picture::{pixels, Picture, PictureKind};
    if value == "" || value.is_null() {
        return Ok(vec![]);
    }
    let data: Vec<u8> =
        serde_json::from_value(value.clone()).map_err(|_| "expected picture bytes")?;
    if data.is_empty() {
        return Ok(data);
    }
    if data.len() > 16_000_000 || pixels(&data).is_none() {
        return Err("invalid or oversize picture".into());
    }
    let (_, pic) = Picture::keep(&data).ok_or("unsupported image")?;
    if !matches!(
        pic.kind,
        PictureKind::Bmp | PictureKind::Gif | PictureKind::Jpeg | PictureKind::Icon
    ) {
        return Err("choose BMP, JPG, GIF or ICO".into());
    }
    Ok(data)
}
pub(super) fn picture_name(bytes: Option<&[u8]>) -> Value {
    if let Some(data) = bytes {
        if let Some((handle, pic)) = calcforms_pal::picture::Picture::keep(data) {
            return format!("{:?} ({} bytes) #{:x}", pic.kind, data.len(), handle.0).into();
        }
        return "(unknown)".into();
    }
    "".into()
}
