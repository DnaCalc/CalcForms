//! Undoable, file-independent commands shared by the browser and CLI.
use calcforms_formfile::*;
use serde_json::{json, Value};
use std::collections::BTreeSet;
mod clipboard;
mod format;
mod properties;
use properties::*;

pub type Result<T> = std::result::Result<T, String>;
pub const TOOLS: [&str; 14] = [
    "Label",
    "TextBox",
    "ComboBox",
    "ListBox",
    "CheckBox",
    "OptionButton",
    "ToggleButton",
    "Frame",
    "CommandButton",
    "TabStrip",
    "MultiPage",
    "ScrollBar",
    "SpinButton",
    "Image",
];

fn all(f: &Folder) -> Vec<&Node> {
    let mut out = vec![];
    for n in &f.children {
        out.push(n);
        if let Some(sub) = &n.nested {
            out.extend(all(sub))
        }
    }
    out
}
fn find<'a>(folder: &'a mut Folder, name: &str) -> Option<(&'a mut Folder, usize)> {
    if let Some(i) = folder
        .children
        .iter()
        .position(|n| !name.is_empty() && n.name().eq_ignore_ascii_case(name))
    {
        return Some((folder, i));
    }
    folder
        .children
        .iter_mut()
        .filter_map(|n| n.nested.as_deref_mut())
        .find_map(|d| find(d, name))
}
fn parent<'a>(root: &'a mut Folder, name: &str) -> Result<&'a mut Folder> {
    if name.is_empty() {
        return Ok(root);
    }
    let (folder, i) = find(root, name).ok_or("parent not found")?;
    let n = &mut folder.children[i];
    if !matches!(n.class(), 7 | 14) {
        return Err("choose a Frame or Page".into());
    }
    n.nested.as_deref_mut().ok_or("missing container".into())
}
fn names(file: &FormFile) -> BTreeSet<String> {
    all(&file.root)
        .iter()
        .map(|n| n.name().to_lowercase())
        .chain([file.header.name.to_lowercase()])
        .collect()
}
fn check_name(name: &str, used: &BTreeSet<String>) -> Result<()> {
    if !valid_name(name) || name.encode_utf16().count() > 40 || used.contains(&name.to_lowercase())
    {
        return Err(format!("invalid or duplicate VBA name {name:?}"));
    }
    Ok(())
}
fn free(kind: &str, used: &BTreeSet<String>) -> String {
    (1..)
        .map(|i| format!("{kind}{i}"))
        .find(|s| !used.contains(&s.to_lowercase()))
        .unwrap()
}

fn dim(v: f64) -> Result<f64> {
    if !(0.05..=32767.).contains(&v) {
        return Err("size must be positive and at most 32767 pt".into());
    }
    Ok(v)
}
fn coord(v: f64) -> Result<i32> {
    if !(-32767.0..=32767.).contains(&v) {
        return Err("invalid position".into());
    }
    Ok(himetric(v))
}
fn window(file: &FormFile) -> (f64, f64) {
    let r = file.rect;
    (
        (r[2] as f64 - r[0] as f64) / 20.,
        (r[3] as f64 - r[1] as f64) / 20.,
    )
}
fn resize(file: &mut FormFile, w: f64, h: f64) -> Result<()> {
    let mut size = [0; 2];
    for (i, (key, value)) in [("ClientWidth", w), ("ClientHeight", h)]
        .into_iter()
        .enumerate()
    {
        let old = file
            .header
            .get(key)
            .and_then(|s| s.parse::<i32>().ok())
            .ok_or("missing client size")?;
        let next = file.rect[i]
            .checked_add((dim(value)? * 20.).round() as i32)
            .ok_or("window overflow")?;
        let client = i64::from(old) + i64::from(next) - i64::from(file.rect[i + 2]);
        size[i] = himetric(dim(client as f64 / 20.)?);
        file.rect[i + 2] = next;
        if client != i64::from(old) {
            file.header.set(key, &client.to_string())?
        }
    }
    file.root.form.record.set_pair(10, (size[0], size[1]));
    Ok(())
}
pub fn blank(name: &str, w: f64, h: f64) -> Result<FormFile> {
    check_name(name, &BTreeSet::new())?;
    let mut file = FormFile::blank()?;
    file.header.rename(name)?;
    file.header.set("Caption", &format!("\"{name}\""))?;
    file.header
        .set("OleObjectBlob", &format!("\"{name}.frx\":0000"))?;
    resize(&mut file, w, h)?;
    Ok(file)
}

#[derive(Clone)]
pub struct Designer {
    pub file: FormFile,
    pub selection: Vec<String>,
    pub grid: [f64; 2],
    past: Vec<FormFile>,
    future: Vec<FormFile>,
    saved: FormFile,
}
impl Designer {
    pub fn new(file: FormFile) -> Self {
        Self {
            saved: file.clone(),
            file,
            past: vec![],
            future: vec![],
            selection: vec![],
            grid: [6., 6.],
        }
    }
    pub fn changed(&self) -> bool {
        self.file != self.saved
    }
    pub fn saved(&mut self) {
        // A save may incorporate a newer module from the code editor. Undo
        // must never restore an obsolete copy of a saved VBA module.
        for state in self.past.iter_mut().chain(&mut self.future) {
            if state.header.code != self.file.header.code {
                state.header.code.clone_from(&self.file.header.code);
            }
        }
        self.saved = self.file.clone()
    }
    pub fn show(&self) -> Result<Value> {
        let mut controls = vec![];
        fn list(f: &Folder, parent: &str, out: &mut Vec<Value>) -> Result<()> {
            for n in &f.children {
                if n.name().is_empty() {
                    continue;
                }
                let mut item = describe(n)?;
                item["parent"] = parent.into();
                out.push(item);
                if let Some(sub) = &n.nested {
                    list(sub, &n.name(), out)?
                }
            }
            Ok(())
        }
        list(&self.file.root, "", &mut controls)?;
        let mut form = form(&self.file)?;
        form["controls"] = controls.into();
        Ok(form)
    }
    pub fn command(&mut self, cmd: &Value) -> Result<()> {
        match cmd["op"].as_str() {
            Some("undo") => {
                if let Some(file) = self.past.pop() {
                    self.future.push(std::mem::replace(&mut self.file, file))
                }
            }
            Some("redo") => {
                if let Some(file) = self.future.pop() {
                    self.past.push(std::mem::replace(&mut self.file, file))
                }
            }
            _ => {
                let mut next = self.file.clone();
                edit(&mut next, cmd)?;
                next.header.encode()?;
                if self.file != next {
                    self.past.push(std::mem::replace(&mut self.file, next));
                    self.future.clear();
                }
            }
        }
        let used = names(&self.file);
        self.selection.retain(|n| used.contains(&n.to_lowercase()));
        Ok(())
    }
}
fn advance(f: &mut Folder) -> Result<()> {
    let r = &mut f.form.record;
    r.set_number(
        26,
        r.number(26)
            .unwrap_or_default()
            .checked_add(1)
            .ok_or("shape cookie overflow")?,
    );
    Ok(())
}
fn next_id(file: &FormFile) -> Result<u32> {
    let max = all(&file.root)
        .iter()
        .map(|n| n.id())
        .max()
        .unwrap_or_default();
    let id = max.max(file.root.form.record.number(3).unwrap_or_default());
    if id > i32::MAX as u32 - 2048 {
        return Err("control ID overflow".into());
    }
    Ok(id + 1)
}
fn retab(f: &mut Folder) {
    let mut order: Vec<_> = f.children.iter_mut().collect();
    order.sort_by_key(|n| n.site.number(6).unwrap_or_default());
    for (i, n) in order.into_iter().enumerate() {
        n.site.set_number(6, i as u32)
    }
}
fn required<'a>(cmd: &'a Value, key: &str) -> Result<&'a str> {
    cmd[key].as_str().ok_or_else(|| format!("missing {key}"))
}
fn numeric(cmd: &Value, key: &str, default: f64) -> Result<f64> {
    match cmd.get(key) {
        Some(v) => v.as_f64().ok_or_else(|| format!("invalid {key}")),
        None => Ok(default),
    }
}
/// What a control or page has, by the names that macros use.
pub fn control(node: &Node) -> Result<Value> {
    describe(node)
}
/// And what the form itself has.
pub fn form(file: &FormFile) -> Result<Value> {
    let mut form = describe_form(file)?;
    let (w, h) = window(file);
    form["Name"] = file.header.name.as_str().into();
    form["Width"] = w.into();
    form["Height"] = h.into();
    form["Picture"] = picture_name(file.root.form.picture()?);
    Ok(form)
}
/// One command, or a list of them, on a form that nobody edits by hand. A command that fails can
/// leave the form half changed: give it a copy.
pub fn apply(file: &mut FormFile, command: &Value) -> Result<()> {
    edit(file, command)
}
fn edit(file: &mut FormFile, cmd: &Value) -> Result<()> {
    if let Some(commands) = cmd.as_array() {
        for c in commands {
            edit(file, c)?
        }
        return Ok(());
    }
    let op = required(cmd, "op")?;
    if op == "paste" {
        return clipboard::paste(file, cmd);
    }
    if op == "format" {
        return format::format_controls(file, cmd);
    }
    let to = cmd["parent"].as_str().unwrap_or("");
    let mut used = names(file);
    if op == "add" {
        let kind = required(cmd, "kind")?;
        let mut node = FormFile::template(kind)?;
        let name = cmd["name"]
            .as_str()
            .map(String::from)
            .unwrap_or_else(|| free(kind, &used));
        check_name(&name, &used)?;
        used.insert(name.to_lowercase());
        let mut id = next_id(file)?;
        node.site.set_number(2, id);
        node.site.set_text(0, &name)?;
        if let Some(sub) = &mut node.nested {
            sub.storage_name = format!("i{id:02}");
            if node.site.number(7) == Some(57) {
                let mut ids = vec![];
                for child in &mut sub.children {
                    id += 1;
                    child.site.set_number(2, id);
                    if let Some(page) = &mut child.nested {
                        ids.push(id);
                        page.storage_name = format!("i{id:02}");
                        let page_name = free("Page", &used);
                        child.site.set_text(0, &page_name)?;
                        used.insert(page_name.to_lowercase());
                    }
                }
                sub.form.record.set_number(3, id);
                let x = sub.streams.get_mut("x").ok_or("missing page list")?;
                let start = x.len() - 12;
                for (i, value) in [id - 2, ids[0], ids[1]].iter().enumerate() {
                    x[start + 4 * i..start + 4 * i + 4].copy_from_slice(&value.to_le_bytes());
                }
            }
        }
        if node.kind().is_some_and(ControlKind::has_caption) {
            set(&mut node, "Caption", &json!(name))?
        }
        place(&mut node, cmd)?;
        file.root.form.record.set_number(3, id);
        let folder = parent(&mut file.root, to)?;
        node.site.set_number(6, folder.children.len() as u32);
        folder.children.push(node);
        return advance(&mut file.root);
    }
    if op == "tab_order" {
        let folder = parent(&mut file.root, to)?;
        let order = cmd["names"]
            .as_array()
            .ok_or("provide names in tab order")?;
        if order.len() != folder.children.len() {
            return Err("tab order must list every control in the container".into());
        }
        let mut seen = BTreeSet::new();
        for (index, name) in order.iter().enumerate() {
            let n = folder
                .children
                .iter_mut()
                .find(|n| Some(n.name().as_str()) == name.as_str())
                .ok_or("control not in container")?;
            if !seen.insert(n.name()) {
                return Err("duplicate name in tab order".into());
            }
            n.site.set_number(6, index as u32);
        }
        return Ok(());
    }
    let name = required(cmd, "name")?;
    if op == "event" {
        let (control, event) = if name.eq_ignore_ascii_case(&file.header.name) {
            ("UserForm", "Click")
        } else {
            let (folder, i) = find(&mut file.root, name).ok_or("unknown control")?;
            let kind = folder.children[i].kind().ok_or("unknown control type")?;
            let event = if matches!(
                kind,
                ControlKind::TextBox
                    | ControlKind::ComboBox
                    | ControlKind::ScrollBar
                    | ControlKind::SpinButton
                    | ControlKind::MultiPage
                    | ControlKind::TabStrip
            ) {
                "Change"
            } else {
                "Click"
            };
            (name, event)
        };
        if !valid_name(control) {
            return Err("invalid event name".into());
        }
        let procedure = format!("{control}_{event}");
        if !file
            .header
            .procedures()
            .any(|(name, _)| name.eq_ignore_ascii_case(&procedure))
        {
            let nl = file.header.newline();
            file.header
                .code
                .push_str(&format!("{nl}Private Sub {procedure}(){nl}{nl}End Sub{nl}"));
        }
        return Ok(());
    }
    if op == "set_page" {
        let (folder, i) = find(&mut file.root, name).ok_or("control not found")?;
        let node = &mut folder.children[i];
        let index = cmd["index"].as_u64().ok_or("missing index")? as usize;
        let mut tab = node
            .tabs()?
            .into_iter()
            .nth(index)
            .ok_or("invalid page index")?;
        let value = &cmd["value"];
        let text = || value.as_str().map(String::from).ok_or("expected text");
        let flag = || value.as_bool().ok_or("expected true or false");
        match required(cmd, "property")? {
            "Name" => {
                tab.name = text()?;
                if !valid_name(&tab.name) {
                    return Err("invalid tab name".into());
                }
            }
            "Caption" => tab.caption = text()?,
            "ControlTipText" => tab.tip = text()?,
            "Tag" => tab.tag = text()?,
            "Accelerator" => tab.accelerator = text()?.chars().take(1).collect(),
            "Visible" => tab.visible = flag()?,
            "Enabled" => tab.enabled = flag()?,
            property => return Err(format!("{property} is not a property of a tab")),
        }
        node.set_tab(index, tab)?;
        return advance(&mut file.root);
    }
    if matches!(op, "add_page" | "delete_page" | "move_page" | "rename_page") {
        let id = next_id(file)?;
        let (folder, i) = find(&mut file.root, name).ok_or("control not found")?;
        let node = &mut folder.children[i];
        let mut items = node.tab_items()?;
        let mut order: Vec<_> = (0..items.len()).map(Some).collect();
        let index = cmd["index"].as_u64().unwrap_or(items.len() as u64) as usize;
        if index >= items.len() && op != "add_page" {
            return Err("invalid page index".into());
        }
        match op {
            "add_page" => {
                if index > items.len() {
                    return Err("invalid page index".into());
                }
                for item in &items {
                    used.insert(item.0.to_lowercase());
                }
                let label = free(if node.class() == 57 { "Page" } else { "Tab" }, &used);
                order.insert(index, None);
                items.insert(
                    index,
                    (
                        label.clone(),
                        cmd["caption"].as_str().unwrap_or(&label).into(),
                    ),
                );
            }
            "rename_page" => items[index].1 = required(cmd, "caption")?.into(),
            "delete_page" => {
                items.remove(index);
                order.remove(index);
            }
            _ => {
                let target = cmd["to"].as_u64().ok_or("missing target index")? as usize;
                if target >= items.len() {
                    return Err("invalid target index".into());
                }
                let entry = items.remove(index);
                items.insert(target, entry);
                let entry = order.remove(index);
                order.insert(target, entry);
            }
        }
        let (names, captions): (Vec<_>, Vec<_>) = items.into_iter().unzip();
        node.arrange_tabs(&order, &names, &captions, id)?;
        if op == "add_page" {
            file.root.form.record.set_number(3, id)
        }
        return advance(&mut file.root);
    }
    let form = file.header.name.eq_ignore_ascii_case(name);
    if op == "rename" {
        let new = required(cmd, "new")?;
        used.remove(&name.to_lowercase());
        check_name(new, &used)?;
        if form {
            return file.header.rename(new);
        }
        let (folder, i) = find(&mut file.root, name).ok_or("control not found")?;
        folder.children[i].site.set_text(0, new)?;
        return advance(&mut file.root);
    }
    if form {
        let (w, h) = window(file);
        return match op {
            "resize" => resize(file, numeric(cmd, "width", w)?, numeric(cmd, "height", h)?),
            "set" => match required(cmd, "property")? {
                "Width" => resize(file, numeric(cmd, "value", w)?, h),
                "Height" => resize(file, w, numeric(cmd, "value", h)?),
                key => set_form(file, key, &cmd["value"]),
            },
            _ => Err("invalid form command".into()),
        };
    }
    let (folder, i) =
        find(&mut file.root, name).ok_or_else(|| format!("control {name:?} not found"))?;
    if folder.children[i].class() == 7 && op != "set" {
        return Err("use a page command".into());
    }
    match op {
        "move" | "resize" => place(&mut folder.children[i], cmd),
        "set" => set(
            &mut folder.children[i],
            required(cmd, "property")?,
            &cmd["value"],
        ),
        "delete" | "reparent" => {
            let mut node = folder.children.remove(i);
            retab(folder);
            if op == "reparent" {
                if node.kind().is_none() {
                    return Err("cannot relocate an external class table".into());
                }
                place(&mut node, cmd)?;
                let dest = parent(&mut file.root, to)?;
                node.site.set_number(6, dest.children.len() as u32);
                dest.children.push(node);
            }
            advance(&mut file.root)
        }
        "order" => {
            let last = folder.children.len() - 1;
            let target = match required(cmd, "direction")? {
                "front" => last,
                "back" => 0,
                "forward" => (i + 1).min(last),
                "backward" => i.saturating_sub(1),
                _ => return Err("invalid order".into()),
            };
            let n = folder.children.remove(i);
            folder.children.insert(target, n);
            Ok(())
        }
        _ => Err(format!("unknown command {op:?}")),
    }
}
