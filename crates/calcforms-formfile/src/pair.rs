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
