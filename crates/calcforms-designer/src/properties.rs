use super::*;
use ControlKind as K;

#[derive(Clone, Copy)]
enum Field {
    Text(u8),
    Color(u8, u32),
    Number(u8, i32, i32, i32),
    Flag(u8, u32, u32),
}
use self::Field::*;

fn properties(kind: Option<K>, container: bool) -> Vec<(&'static str, Field)> {
    let mut rows = vec![];
    if container {
        rows.extend([
            ("BackColor", Color(1, 0x8000000f)),
            ("ForeColor", Color(2, 0x80000012)),
            ("Enabled", Flag(6, 4, 4)),
            ("BorderColor", Color(18, 0x80000006)),
            ("BorderStyle", Number(7, 0, 0, 1)),
            ("SpecialEffect", Number(17, 0, 0, 6)),
            ("Zoom", Number(22, 100, 10, 400)),
        ]);
        if kind == Some(K::Frame) {
            rows.push(("Caption", Text(19)))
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
    let default = if morph { 0x2c80081b } else { 0x0080001b };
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
    if morph {
        rows.extend([
            ("Value", Text(22)),
            ("Locked", Flag(0, 4, default)),
            ("BorderColor", Color(25, 0x80000006)),
            ("BorderStyle", Number(4, 0, 0, 1)),
            ("SpecialEffect", Number(26, 2, 0, 6)),
        ]);
    }
    if k == K::OptionButton {
        rows.push(("GroupName", Text(32)))
    }
    if matches!(k, K::TextBox | K::ComboBox) {
        rows.push(("MaxLength", Number(3, 0, 0, i32::MAX)))
    }
    if k == K::TextBox {
        rows.extend([
            ("MultiLine", Flag(0, 1 << 31, default)),
            ("ScrollBars", Number(5, 0, 0, 3)),
            ("IntegralHeight", Flag(0, 1 << 11, default)),
        ]);
    }
    if matches!(k, K::ListBox | K::ComboBox) {
        rows.extend([
            ("ColumnCount", Number(13, 1, 1, 255)),
            ("BoundColumn", Number(11, 1, 0, 255)),
            ("ListStyle", Number(17, 0, 0, 1)),
        ]);
        if k == K::ListBox {
            rows.push(("MultiSelect", Number(21, 0, 0, 2)))
        } else {
            rows.push(("ListRows", Number(14, 8, 1, 32767)))
        }
    }
    if matches!(k, K::Image | K::Label) {
        let (border, style, effect) = if k == K::Image { (3, 5, 8) } else { (7, 8, 9) };
        rows.extend([
            ("BorderColor", Color(border, 0x80000006)),
            ("BorderStyle", Number(style, 0, 0, 1)),
            ("SpecialEffect", Number(effect, 0, 0, 6)),
        ]);
    }
    if k == K::Image {
        rows.extend([
            ("PictureSizeMode", Number(7, 0, 0, 3)),
            ("PictureAlignment", Number(11, 2, 0, 4)),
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
        ]);
        if scroll {
            rows.push(("LargeChange", Number(12, 1, 0, i32::MAX)))
        }
    }
    if k == K::TabStrip {
        rows.extend([
            ("Value", Number(0, 0, -1, 32767)),
            ("Style", Number(9, 0, 0, 2)),
            ("TabOrientation", Number(8, 0, 0, 3)),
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
            Number(b, d, ..) => r.signed(b).unwrap_or(d).into(),
            Flag(b, m, d) => (r.number(b).unwrap_or(d) & m != 0).into(),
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
    if kind.is_none() {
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
    let (_, field) = properties(kind, n.nested.is_some())
        .into_iter()
        .find(|(k, _)| *k == key)
        .ok_or_else(|| format!("{key} is not editable on {}", n.name()))?;
    if let Some(folder) = &mut n.nested {
        return field.write(&mut folder.form.record, value);
    }
    n.change_record(|r, _| field.write(r, value))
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
        sub.form.record.clone()
    } else if let Some(k) = kind {
        let (wide, layout) = layout(k)?;
        let mut control = PersistedControl::new(n.name(), k);
        embedded(&n.object, &mut control)?;
        if k.has_font() {
            let effects = i32::from(control.bold)
                + 2 * i32::from(control.italic)
                + 4 * i32::from(control.underline)
                + 8 * i32::from(control.strikethrough);
            item["Font"] = format!(
                "{} {} {} {}",
                control.font_size,
                effects,
                if control.bold { 700 } else { 400 },
                control.font_name
            )
            .into();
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
        item["Value"] = describe(strip)?["Value"].clone();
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
