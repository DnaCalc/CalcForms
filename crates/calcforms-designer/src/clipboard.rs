use super::*;

impl Designer {
    /// Only selected controls and their descendants. Never place VBA code on the clipboard.
    pub fn copy(&self, selected: &[String]) -> Result<Value> {
        let mut clip = blank("ClipboardForm", 240., 180.)?;
        let mut original = self.file.root.clone();
        for name in selected {
            let (parent, i) = find(&mut original, name).ok_or("unknown control")?;
            let node = &parent.children[i];
            if node.kind().is_none() {
                return Err("cannot copy an external control".into());
            }
            if node
                .nested
                .as_ref()
                .is_some_and(|d| all(d).iter().any(|n| n.kind().is_none() && n.class() != 7))
            {
                return Err("cannot transplant an external class table".into());
            }
            clip.root.children.push(node.clone());
        }
        let (frm, frx) = clip.encode()?;
        Ok(json!({"frm":frm,"frx":frx}))
    }
}
fn assign(n: &mut Node, used: &mut BTreeSet<String>, id: &mut u32) -> Result<()> {
    let kind = if n.class() == 7 {
        "Page"
    } else {
        n.kind()
            .ok_or("external control cannot be pasted")?
            .class_name()
    };
    if !n.name().is_empty() {
        let name = free(kind, used);
        n.site.set_text(0, &name)?;
        used.insert(name.to_lowercase());
    }
    *id = id.checked_add(1).ok_or("control ID overflow")?;
    n.site.set_number(2, *id);
    let book = n.class() == 57;
    if let Some(sub) = &mut n.nested {
        sub.storage_name = format!("i{id:02}");
        let mut changes = std::collections::BTreeMap::new();
        for c in &mut sub.children {
            let old = c.id();
            assign(c, used, id)?;
            changes.insert(old, c.id());
        }
        if book {
            let x = sub.streams.get_mut("x").ok_or("missing page list")?;
            let ids = page_ids(x)?;
            let offset = x
                .len()
                .checked_sub(4 * (ids.len() + 1))
                .ok_or("invalid page list")?;
            for b in x[offset..].chunks_exact_mut(4) {
                let old = u32::from_le_bytes(b.try_into().unwrap());
                let new = changes.get(&old).ok_or("unrecognized MultiPage record")?;
                b.copy_from_slice(&new.to_le_bytes());
            }
        }
        sub.form.record.set_number(3, *id);
    }
    Ok(())
}
pub(super) fn paste(file: &mut FormFile, cmd: &Value) -> Result<()> {
    let bytes = |k: &str| {
        serde_json::from_value::<Vec<u8>>(cmd["source"][k].clone())
            .map_err(|_| "expected copied CalcForms controls")
    };
    let clip = FormFile::open(&bytes("frm")?, &bytes("frx")?, false)?;
    let mut id = next_id(file)? - 1;
    let mut used = names(file);
    let to = cmd["parent"].as_str().unwrap_or("");
    let dest = parent(&mut file.root, to)?;
    for mut node in clip.root.children {
        assign(&mut node, &mut used, &mut id)?;
        let (x, y) = node.position();
        let step = |a: usize| cmd["grid"][a].as_f64().unwrap_or(6.);
        node.site
            .set_pair(8, (coord(x + step(0))?, coord(y + step(1))?));
        node.site.set_number(6, dest.children.len() as u32);
        dest.children.push(node);
    }
    file.root.form.record.set_number(3, id);
    advance(&mut file.root)
}
