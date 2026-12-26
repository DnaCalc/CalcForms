use super::*;
use std::io::Write;
use std::sync::Arc;

#[derive(Clone, Debug, PartialEq)]
pub struct FormData {
    pub record: Record,
    pub(super) before: Vec<u8>,
    pub(super) runs: Vec<u8>,
    pub(super) count: usize,
    pub(super) after: Vec<u8>,
}
#[derive(Clone, Debug, PartialEq)]
pub struct Node {
    pub site: Record,
    pub object: Vec<u8>,
    pub nested: Option<Box<Folder>>,
}
impl Node {
    pub fn name(&self) -> String {
        self.site.text(0)
    }
    pub fn id(&self) -> u32 {
        self.site.number(2).unwrap_or_default()
    }
    pub fn class(&self) -> u32 {
        self.site.number(7).unwrap_or(0x7fff)
    }
    pub fn kind(&self) -> Option<ControlKind> {
        if self.class() == 15 {
            let record = Bytes::new(&self.object).record(0x0200, true, MORPH).ok()?;
            ControlKind::styled(record.number(6).unwrap_or(1))
        } else {
            ControlKind::cached(self.class())
        }
    }
    pub fn position(&self) -> (f64, f64) {
        let (x, y) = self.site.pairs.get(&8).copied().unwrap_or_default();
        (points(x), points(y))
    }
    pub fn size(&self) -> Result<(f64, f64)> {
        if let Some(folder) = &self.nested {
            return folder.form.record.size(10);
        }
        let kind = self.kind().ok_or("unknown control size")?;
        let (wide, fields) = layout(kind)?;
        Bytes::new(&self.object)
            .record(0x0200, wide, fields)?
            .size(size_bit(kind))
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Folder {
    pub form: FormData,
    pub children: Vec<Node>,
    pub streams: BTreeMap<String, Vec<u8>>,
    pub storage_name: String,
    clsid: uuid::Uuid,
}
type Compound = cfb::CompoundFile<Cursor<Vec<u8>>>;
fn err(e: std::io::Error) -> String {
    e.to_string()
}
impl Folder {
    fn parse(c: &mut Storage<'_>, path: &Path, depth: usize) -> Result<Self> {
        if depth > MAX_DEPTH {
            return Err("too many nested containers".into());
        }
        let (own, sites) = form_control(&stream(c, &path.join("f"))?)?;
        let mut streams = BTreeMap::new();
        let entries: Vec<_> = c.read_storage(path).map_err(err)?.collect();
        for e in entries {
            if e.is_stream() && e.name() != "f" {
                streams.insert(e.name().to_owned(), stream(c, e.path())?);
            }
        }
        let objects = streams.remove("o");
        let mut bytes = Bytes::new(objects.as_deref().unwrap_or_default());
        let mut children = vec![];
        for site in sites {
            let mut nested = None;
            let mut object = vec![];
            if site.flags & 16 != 0 {
                object = bytes.take(site.size)?.to_vec()
            } else if matches!(site.class, 7 | 14 | 57) {
                let p = child(c, path, &site)?;
                nested = Some(Box::new(Self::parse(c, &p, depth + 1)?));
            }
            children.push(Node {
                site: site.record,
                object,
                nested,
            });
        }
        if bytes.left() != 0 {
            return Err("unexpected trailing object data".into());
        }
        let entry = c.entry(path).map_err(err)?;
        let this = Self {
            form: own.raw,
            children,
            streams,
            storage_name: entry.name().to_string(),
            clsid: *entry.clsid(),
        };
        let (f, o) = this.records()?;
        if f != stream(c, &path.join("f"))? || o != objects.unwrap_or_default() {
            return Err("cannot preserve all control records".into());
        }
        Ok(this)
    }
    pub fn records(&self) -> Result<(Vec<u8>, Vec<u8>)> {
        let mut f = self.form.record.write(0x0400, false, FORM)?;
        f.extend(&self.form.before);
        let n = self.children.len();
        if n > MAX_CONTROLS {
            return Err("too many controls".into());
        }
        let mut sites = if n == self.form.count {
            self.form.runs.clone()
        } else {
            [0, 1].repeat(n)
        };
        sites.resize(sites.len().next_multiple_of(4), 0);
        let mut o = vec![];
        for item in &self.children {
            let mut site = item.site.clone();
            if site.number(5).unwrap_or_default() as usize != item.object.len() {
                site.set_number(5, item.object.len() as u32)
            }
            sites.extend(site.write(0, false, SITE)?);
            o.extend(&item.object);
        }
        f.extend((n as u32).to_le_bytes());
        f.extend((sites.len() as u32).to_le_bytes());
        f.extend(sites);
        f.extend(&self.form.after);
        Ok((f, o))
    }
    fn save(&self, c: &mut Compound, path: &Path, previous: Option<&Folder>) -> Result<()> {
        if previous == Some(self) {
            return Ok(());
        }
        if previous.is_none() {
            c.create_storage(path).map_err(err)?;
            c.set_storage_clsid(path, self.clsid).map_err(err)?;
        }
        let (f, o) = self.records()?;
        for (key, value) in [("f", &f), ("o", &o)]
            .into_iter()
            .chain(self.streams.iter().map(|(k, v)| (k.as_str(), v)))
        {
            let p = path.join(key);
            if c.is_stream(&p) {
                if stream(c, &p)? == *value {
                    continue;
                }
            } else if key == "o" && value.is_empty() && previous.is_some() {
                continue;
            }
            c.create_stream(&p)
                .map_err(err)?
                .write_all(value)
                .map_err(err)?;
        }
        let old: Vec<_> = previous
            .into_iter()
            .flat_map(|v| v.children.iter())
            .filter_map(|v| v.nested.as_deref())
            .collect();
        let new: Vec<_> = self
            .children
            .iter()
            .filter_map(|v| v.nested.as_deref())
            .collect();
        for before in &old {
            if !new.iter().any(|v| v.storage_name == before.storage_name) {
                c.remove_storage_all(path.join(&before.storage_name))
                    .map_err(err)?;
            }
        }
        for sub in new {
            let before = old
                .iter()
                .find(|v| v.storage_name == sub.storage_name)
                .copied();
            sub.save(c, &path.join(&sub.storage_name), before)?;
        }
        Ok(())
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct FormFile {
    pub header: Header,
    pub root: Folder,
    pub rect: [i32; 4],
    source: Arc<[u8]>,
    original: Arc<Folder>,
}
impl FormFile {
    pub fn open(frm: &[u8], frx: &[u8], project: bool) -> Result<Self> {
        let header = Header::parse(frm, project)?;
        let mut b = Bytes::new(frx);
        if frx.len() < 24 || b.take(4)? != b"LB\x08\0" || b.packed(4)? as usize != frx.len() - 24 {
            return Err("invalid FRX size or signature".into());
        }
        let mut rect = [0; 4];
        for v in &mut rect {
            *v = b.packed(4)? as i32;
        }
        let storage = &frx[24..];
        let mut c = cfb::CompoundFile::open(Cursor::new(storage)).map_err(err)?;
        let root = Folder::parse(&mut c, Path::new("/"), 0)?;
        read(storage, Path::new("/"))?;
        Ok(Self {
            header,
            original: Arc::new(root.clone()),
            root,
            rect,
            source: storage.into(),
        })
    }
    pub fn encode(&self) -> Result<(Vec<u8>, Vec<u8>)> {
        let mut frx = b"LB\x08\0".to_vec();
        let mut c = cfb::CompoundFile::open(Cursor::new(self.source.to_vec())).map_err(err)?;
        self.root
            .save(&mut c, Path::new("/"), Some(&self.original))?;
        c.flush().map_err(err)?;
        let storage = c.into_inner().into_inner();
        frx.extend((storage.len() as u32).to_le_bytes());
        for v in self.rect {
            frx.extend(v.to_le_bytes())
        }
        frx.extend(storage);
        Ok((self.header.encode()?, frx))
    }
}
impl FormFile {
    pub fn blank() -> Result<Self> {
        Self::open(
            include_bytes!("../templates/Blank.frm"),
            include_bytes!("../templates/Blank.frx"),
            false,
        )
    }
    pub fn template(kind: &str) -> Result<Node> {
        let samples = Self::open(
            include_bytes!("../templates/Samples.frm"),
            include_bytes!("../templates/Samples.frx"),
            false,
        )?;
        samples
            .root
            .children
            .into_iter()
            .find(|n| n.kind().is_some_and(|k| k.class_name() == kind))
            .ok_or_else(|| format!("unknown control type {kind}"))
    }
}
impl Node {
    pub fn change_record(
        &mut self,
        update: impl FnOnce(&mut Record, ControlKind) -> Result<()>,
    ) -> Result<()> {
        let kind = self.kind().ok_or("unknown control")?;
        let (wide, layout) = layout(kind)?;
        let mut bytes = Bytes::new(&self.object);
        let mut record = bytes.record(0x0200, wide, layout)?;
        update(&mut record, kind)?;
        let mut data = record.write(0x0200, wide, layout)?;
        data.extend(&self.object[bytes.at..]);
        self.object = data;
        Ok(())
    }
}

// The GuidAndPicture data immediately follows the property record.
// A morph control's MouseIcon comes first. A form has its font in between.
const STD_PICTURE: [u8; 16] = [
    4, 0x52, 0xe3, 0x0b, 0x91, 0x8f, 0xce, 0x11, 0x9d, 0xe3, 0, 0xaa, 0, 0x4b, 0xb8, 0x51,
];
fn replace_picture(
    r: &mut Record,
    bit: u8,
    tail: &[u8],
    start: usize,
    picture: &[u8],
) -> Result<Vec<u8>> {
    let mut b = Bytes::new(tail);
    b.take(start)?;
    if r.has(bit) {
        b.picture()?;
    }
    let mut data = tail[..start].to_vec();
    if picture.is_empty() {
        r.mask &= !(1 << bit);
        r.numbers.remove(&bit);
    } else {
        let length = u32::try_from(picture.len()).map_err(|_| "picture too large")?;
        r.set_number(bit, 0xffff);
        data.extend(STD_PICTURE);
        data.extend(0x746cu32.to_le_bytes());
        data.extend(length.to_le_bytes());
        data.extend(picture);
    }
    data.extend(&tail[b.at..]);
    Ok(data)
}
impl FormData {
    fn picture_start(&self) -> Result<usize> {
        let mut b = Bytes::new(&self.before);
        if self.record.has(15) {
            b.picture()?;
        }
        if self.record.has(20) {
            if b.take(16)? == TEXT_PROPS_GUID {
                text_props(&mut b)?;
            } else {
                std_font(&mut b)?;
            }
        }
        Ok(b.at)
    }
    pub fn picture(&self) -> Result<Option<&[u8]>> {
        if !self.record.has(21) {
            return Ok(None);
        }
        let mut b = Bytes::new(&self.before);
        b.take(self.picture_start()?)?;
        b.picture().map(Some)
    }
    pub fn set_picture(&mut self, data: &[u8]) -> Result<()> {
        let start = self.picture_start()?;
        self.before = replace_picture(&mut self.record, 21, &self.before, start, data)?;
        Ok(())
    }
}
impl Node {
    fn picture_bit(&self) -> Option<u8> {
        match self.kind()? {
            ControlKind::Image | ControlKind::Label => Some(10),
            ControlKind::CommandButton => Some(7),
            ControlKind::Frame => Some(21),
            kind if kind.is_check() => Some(28),
            _ => None,
        }
    }
    pub fn accepts_picture(&self) -> bool {
        self.picture_bit().is_some()
    }
    pub fn picture(&self) -> Result<Option<&[u8]>> {
        let Some(bit) = self.picture_bit() else {
            return Ok(None);
        };
        if let Some(folder) = &self.nested {
            return folder.form.picture();
        }
        let (wide, layout) = layout(self.kind().ok_or("external class")?)?;
        let mut b = Bytes::new(&self.object);
        let r = b.record(0x0200, wide, layout)?;
        if !r.has(bit) {
            return Ok(None);
        }
        if bit == 28 && r.has(27) {
            b.picture()?;
        }
        b.picture().map(Some)
    }
    pub fn set_picture(&mut self, data: &[u8]) -> Result<()> {
        let bit = self
            .picture_bit()
            .ok_or("control does not accept a picture")?;
        if let Some(folder) = &mut self.nested {
            return folder.form.set_picture(data);
        }
        let (wide, layout) = layout(self.kind().ok_or("external class")?)?;
        let mut b = Bytes::new(&self.object);
        let mut r = b.record(0x0200, wide, layout)?;
        let offset = b.at;
        if bit == 28 && r.has(27) {
            b.picture()?;
        }
        let tail = replace_picture(&mut r, bit, &self.object[offset..], b.at - offset, data)?;
        let mut object = r.write(0x0200, wide, layout)?;
        object.extend(tail);
        self.object = object;
        Ok(())
    }
}

/// Where the parts behind a control's own record start: its text record and what follows that.
fn text_part(r: &Record, kind: ControlKind, b: &mut Bytes<'_>) -> Result<()> {
    for _ in 0..(r.mask & pictures(kind)).count_ones() {
        b.picture()?;
    }
    Ok(())
}
impl Node {
    /// `fmTextAlign`: 1 left, 2 centre, 3 right. The file has 2 and 3 the other way round.
    pub fn text_align(&self) -> Result<u32> {
        let kind = self.kind().ok_or("unknown control")?;
        let (wide, layout) = layout(kind)?;
        let mut b = Bytes::new(&self.object);
        let r = b.record(0x0200, wide, layout)?;
        text_part(&r, kind, &mut b)?;
        let text = b.record(0x0200, false, TEXT_PROPS)?;
        Ok(match text.number(6) {
            Some(2) => 3,
            Some(3) => 2,
            _ => 1,
        })
    }
    pub fn set_text_align(&mut self, align: u32) -> Result<()> {
        let saved = match align {
            1 => 1,
            2 => 3,
            3 => 2,
            _ => return Err("expected an integer from 1 to 3".into()),
        };
        let kind = self.kind().ok_or("unknown control")?;
        let (wide, layout) = layout(kind)?;
        let mut b = Bytes::new(&self.object);
        let r = b.record(0x0200, wide, layout)?;
        text_part(&r, kind, &mut b)?;
        let start = b.at;
        let mut text = b.record(0x0200, false, TEXT_PROPS)?;
        text.set_number(6, saved);
        let text = text.write(0x0200, false, TEXT_PROPS)?;
        self.object = [&self.object[..start], &text, &self.object[b.at..]].concat();
        Ok(())
    }
    /// The width of each column in points, `None` for one that the list sizes itself.
    pub fn column_widths(&self) -> Result<Vec<Option<f64>>> {
        let kind = self.kind().ok_or("unknown control")?;
        let (wide, layout) = layout(kind)?;
        let mut b = Bytes::new(&self.object);
        let r = b.record(0x0200, wide, layout)?;
        text_part(&r, kind, &mut b)?;
        b.record(0x0200, false, TEXT_PROPS)?;
        column_widths(&mut b, &r)
    }
    pub fn set_column_widths(&mut self, widths: &[Option<f64>]) -> Result<()> {
        let kind = self.kind().ok_or("unknown control")?;
        let (wide, layout) = layout(kind)?;
        let mut b = Bytes::new(&self.object);
        let mut r = b.record(0x0200, wide, layout)?;
        let start = b.at;
        text_part(&r, kind, &mut b)?;
        b.record(0x0200, false, TEXT_PROPS)?;
        let end = b.at;
        // What follows the columns, should there be anything.
        column_widths(&mut b, &r)?;
        // Only the columns up to the last one with a width of its own are there.
        let count = widths
            .iter()
            .rposition(Option::is_some)
            .map_or(0, |at| at + 1);
        let mut columns = vec![];
        for width in &widths[..count] {
            columns.extend(0x0200u16.to_le_bytes());
            columns.extend(if width.is_some() { 8u16 } else { 4 }.to_le_bytes());
            columns.extend(u32::from(width.is_some()).to_le_bytes());
            if let Some(width) = width {
                columns.extend(himetric(*width).to_le_bytes());
            }
        }
        if count == 0 {
            r.clear(15)
        } else {
            r.set_number(15, count as u32)
        }
        let mut object = r.write(0x0200, wide, layout)?;
        object.extend(&self.object[start..end]);
        object.extend(columns);
        object.extend(&self.object[b.at..]);
        self.object = object;
        Ok(())
    }
}
impl FormData {
    fn font_start(&self) -> Result<usize> {
        let mut b = Bytes::new(&self.before);
        if self.record.has(15) {
            b.picture()?;
        }
        Ok(b.at)
    }
    /// The font that the form gives its new controls, as size, effects, weight and name. `None`
    /// where the file leaves it at the default.
    pub fn font(&self) -> Result<Option<String>> {
        if !self.record.has(20) {
            return Ok(None);
        }
        let mut b = Bytes::new(&self.before);
        b.take(self.font_start()?)?;
        let font = if b.take(16)? == TEXT_PROPS_GUID {
            text_props(&mut b)?
        } else {
            std_font(&mut b)?
        };
        Ok(Some(described(
            font.size,
            [font.bold, font.italic, font.underline, font.strikethrough],
            &font.name,
        )))
    }
    pub fn set_font(&mut self, font: &str) -> Result<()> {
        let start = self.font_start()?;
        let end = if self.record.has(20) {
            let mut b = Bytes::new(&self.before);
            b.take(start)?;
            if b.take(16)? == TEXT_PROPS_GUID {
                text_props(&mut b)?;
            } else {
                std_font(&mut b)?;
            }
            b.at
        } else {
            start
        };
        let mut text = Record::default();
        set_font(&mut text, font)?;
        self.record.set_number(20, 0xffff);
        self.before = [
            &self.before[..start],
            &TEXT_PROPS_GUID,
            &text.write(0x0200, false, TEXT_PROPS)?,
            &self.before[end..],
        ]
        .concat();
        Ok(())
    }
}
