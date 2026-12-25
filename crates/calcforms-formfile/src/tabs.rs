use super::*;

impl Record {
    fn set_list(&mut self, bit: u8, items: Vec<String>) -> Result<()> {
        let mut data = vec![];
        for text in &items {
            let mut r = Record::default();
            r.set_text(0, text)?;
            let compressed = r.number(0).unwrap_or(0) & 0x80000000;
            let count = text.encode_utf16().count() as u32 | compressed;
            data.extend(count.to_le_bytes());
            data.extend(&r.extra[&0]);
        }
        self.set_number(bit, data.len() as u32);
        self.extra.insert(bit, data);
        self.texts.insert(bit, items);
        Ok(())
    }
}
/// A reordered list of old indices. None introduces an empty page or tab.
fn tabs(
    node: &mut Node,
    order: &[Option<usize>],
    names: &[String],
    captions: &[String],
) -> Result<()> {
    let mut b = Bytes::new(&node.object);
    let mut r = b.record(0x200, false, TAB_STRIP)?;
    let end = b.at;
    if r.has(24) {
        b.picture()?;
    }
    text_props(&mut b)?;
    let offset = b.at;
    let flags = (0..r.number(22).unwrap_or(0))
        .map(|_| b.packed(4))
        .collect::<Result<Vec<_>>>()?;
    if b.left() != 0 {
        return Err("unrecognized tab data".into());
    }
    for bit in [5, 15, 17, 21, 23] {
        if bit != 5 && bit != 17 && !r.has(bit) {
            continue;
        }
        let old = r.texts(bit);
        let items = match bit {
            5 => captions.to_vec(),
            17 => names.to_vec(),
            _ => order
                .iter()
                .map(|i| i.and_then(|n| old.get(n)).cloned().unwrap_or_default())
                .collect(),
        };
        if old != items {
            r.set_list(bit, items)?
        }
    }
    let current = r.number(0).unwrap_or(0) as usize;
    let selected = order
        .iter()
        .position(|i| *i == Some(current))
        .unwrap_or(current.min(order.len() - 1));
    if current != selected {
        r.set_number(0, selected as u32)
    }
    r.set_number(22, order.len() as u32);
    let mut data = r.write(0x200, false, TAB_STRIP)?;
    data.extend(&node.object[end..offset]);
    for i in order {
        data.extend(
            i.and_then(|i| flags.get(i))
                .copied()
                .unwrap_or(3u32)
                .to_le_bytes(),
        )
    }
    node.object = data;
    Ok(())
}
impl Node {
    pub fn tab_items(&self) -> Result<Vec<(String, String)>> {
        let node = if let Some(sub) = &self.nested {
            sub.children
                .iter()
                .find(|n| n.class() == 18)
                .ok_or("missing tab strip")?
        } else {
            self
        };
        if node.class() != 18 {
            return Err("expected a TabStrip or MultiPage".into());
        }
        let mut c = PersistedControl::new(node.name(), ControlKind::TabStrip);
        embedded(&node.object, &mut c)?;
        if let Some(sub) = &self.nested {
            let ids = page_ids(sub.streams.get("x").ok_or("missing x")?)?;
            if c.pages.len() != ids.len() {
                return Err("page count differs from tab count".into());
            }
            for (page, id) in c.pages.iter_mut().zip(ids) {
                page.name = sub
                    .children
                    .iter()
                    .find(|n| n.id() == id)
                    .ok_or("page not found")?
                    .name()
            }
        }
        Ok(c.pages.into_iter().map(|p| (p.name, p.caption)).collect())
    }
    pub fn arrange_tabs(
        &mut self,
        order: &[Option<usize>],
        names: &[String],
        captions: &[String],
        new_id: u32,
    ) -> Result<()> {
        let count = self.tab_items()?.len();
        if order.is_empty()
            || order.len() != names.len()
            || order.len() != captions.len()
            || order.iter().flatten().any(|i| *i >= count)
            || order.len() > 2047
        {
            return Err("invalid tab order".into());
        }
        let Some(sub) = self.nested.as_mut() else {
            return tabs(self, order, names, captions);
        };
        let x = sub.streams.get_mut("x").ok_or("missing page list")?;
        let ids = page_ids(x)?;
        let mut b = Bytes::new(x);
        let mut parts = vec![];
        for _ in 0..=ids.len() {
            let start = b.at;
            b.take(2)?;
            let length = b.packed(2)? as usize;
            b.take(length)?;
            parts.push(x[start..b.at].to_vec());
        }
        let mut tail = b.take(b.left() - 4 * ids.len())?.to_vec();
        if tail.len() < 12 {
            return Err("invalid MultiPage properties".into());
        }
        tail[8..12].copy_from_slice(&(order.len() as u32).to_le_bytes());
        let mut data = parts[0].clone();
        let mut pages = vec![];
        let mut list = vec![];
        let mut strip = sub
            .children
            .iter()
            .find(|n| n.class() == 18)
            .ok_or("missing tab strip")?
            .clone();
        let mut strip_names = vec![];
        let old = Bytes::new(&strip.object).record(0x200, false, TAB_STRIP)?;
        for (pos, i) in order.iter().enumerate() {
            let mut page = if let Some(i) = i {
                data.extend(&parts[i + 1]);
                strip_names.push(old.texts(17).get(*i).cloned().unwrap_or_default());
                sub.children
                    .iter()
                    .find(|n| n.id() == ids[*i])
                    .ok_or("missing page storage")?
                    .clone()
            } else {
                data.extend([0, 2, 4, 0, 0, 0, 0, 0]);
                strip_names.push(names[pos].clone());
                let mut page = FormFile::template("MultiPage")?
                    .nested
                    .ok_or("no pages")?
                    .children
                    .remove(1);
                page.site.set_number(2, new_id);
                page.nested.as_mut().ok_or("no page")?.storage_name = format!("i{new_id:02}");
                sub.form.record.set_number(3, new_id);
                page
            };
            if page.name() != names[pos] {
                page.site.set_text(0, &names[pos])?
            }
            page.site.set_number(6, (pos + 1) as u32);
            list.extend(page.id().to_le_bytes());
            pages.push(page);
        }
        data.extend(tail);
        data.extend(list);
        *x = data;
        tabs(&mut strip, order, &strip_names, captions)?;
        sub.children = std::iter::once(strip).chain(pages).collect();
        Ok(())
    }
}
