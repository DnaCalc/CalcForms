//! Binding for the trusted VBA editor. Neither host knows about tools, shortcuts,
//! gesture state, menu layout or property editing. All coordinates are points.
use super::*;
use calcforms_pal::{scene::*, Color};
use serde_json::json;

pub struct Editor {
    studio: Studio,
    pub document: Designer,
    form: Scene,
    panels: Option<Scene>,
    model: Value,
    history: Vec<Value>,
    pub events: Vec<Value>,
    hosted: bool,
    writing: bool,
    image: Vec<u8>,
    blocked: Option<String>,
}

impl Studio {
    fn text(&self, method: &str, args: &[V]) -> Result<String> {
        Ok(self
            .call(method, args)?
            .as_bstr()
            .map(|b| b.to_string())
            .unwrap_or_default())
    }
    fn snapshot(&self) -> Result<Scene> {
        self.surface
            .ui
            .snapshot()?
            .scene
            .ok_or("missing CalcForms scene".into())
    }
}
fn names(t: &str) -> Vec<&str> {
    t.split('\t').filter(|v| !v.is_empty()).collect()
}

impl Editor {
    pub fn new(mut studio: Studio, document: Designer, hosted: bool) -> Result<Self> {
        studio.call("StartDesigner", &[flag(hosted)])?;
        for (id, frm, frx) in [
            (
                "font",
                include_bytes!("../../../vba/designer/FontDialog.frm").as_slice(),
                include_bytes!("../../../vba/designer/FontDialog.frx").as_slice(),
            ),
            (
                "order",
                include_bytes!("../../../vba/designer/TabOrderDialog.frm").as_slice(),
                include_bytes!("../../../vba/designer/TabOrderDialog.frx").as_slice(),
            ),
        ] {
            let dialog = Designer::new(calcforms_formfile::FormFile::open(frm, frx, false)?);
            let (w, h) = client(&dialog)?;
            studio.call(
                "DialogPart",
                &[s(id), s(""), s(""), s(""), num(0.), num(0.), num(w), num(h)],
            )?;
            let model = dialog.show()?;
            for r in model["controls"]
                .as_array()
                .ok_or("missing dialog controls")?
            {
                studio.call(
                    "DialogPart",
                    &[
                        s(id),
                        s(word(r, "Name")),
                        s(word(r, "kind")),
                        s(word(r, "Caption")),
                        num(value(r, "Left")),
                        num(value(r, "Top")),
                        num(value(r, "Width")),
                        num(value(r, "Height")),
                    ],
                )?;
            }
        }
        studio.call(
            "ExportName",
            &[s(&format!("{}.frm", document.file.header.name))],
        )?;
        let form = studio.draw(&document)?;
        let mut e = Self {
            studio,
            document,
            form,
            model: Value::Null,
            panels: None,
            events: vec![],
            history: vec![],
            hosted,
            writing: false,
            image: vec![],
            blocked: None,
        };
        e.sync()?;
        e.flush()?;
        Ok(e)
    }
    fn sync(&mut self) -> Result<()> {
        if !self.hosted || self.model.is_null() {
            let names = self
                .document
                .file
                .header
                .procedures()
                .map(|(name, _)| name)
                .collect::<Vec<_>>()
                .join("\t");
            self.studio.call("Procedures", &[s(&names)])?;
        }
        let model = self.studio.previous.clone();
        let (w, h) = client(&self.document)?;
        let rows = model["controls"].as_array().ok_or("missing controls")?;
        let old = self.model["controls"].as_array();
        let incremental = old.filter(|prior| {
            prior.len() == rows.len()
                && prior.iter().zip(rows).all(|(a, b)| {
                    a["Name"] == b["Name"]
                        && a["kind"] == b["kind"]
                        && a["parent"] == ""
                        && b["parent"] == ""
                        && b["tabs"].is_null()
                })
        });
        if incremental.is_some() {
            self.studio.call(
                "UpdateSites",
                &[num(w), num(h), flag(self.document.changed())],
            )?;
        } else {
            self.studio.call(
                "BeginSites",
                &[
                    int(rows.len() as i32),
                    num(w),
                    num(h),
                    flag(self.document.changed()),
                ],
            )?;
        }
        for (i, r) in std::iter::once(&model).chain(rows).enumerate() {
            if i > 0 && incremental.is_some_and(|prior| prior[i - 1] == *r) {
                continue;
            }
            let name = word(r, "Name");
            let active = self
                .studio
                .active
                .get(name)
                .copied()
                .unwrap_or(value(r, "Value") as usize);
            self.studio.call(
                "SiteData",
                &[
                    int(i as i32),
                    s(name),
                    s(r["kind"].as_str().unwrap_or("UserForm")),
                    s(word(r, "parent")),
                    num(value(r, "Left")),
                    num(value(r, "Top")),
                    num(value(r, "Width")),
                    num(value(r, "Height")),
                    int(value(r, "TabIndex") as i32),
                    int(active as i32),
                    int(r["tabs"].as_array().map_or(0, Vec::len) as i32),
                    s(word(r, "Caption")),
                ],
            )?;
        }
        self.studio.call("EndSites", &[])?;
        self.model = model;
        Ok(())
    }
    fn fields(&self, selected: &[&str]) -> Result<()> {
        self.studio.call("BeginFields", &[])?;
        let rows = index(&self.model);
        let targets: Vec<_> = if selected.is_empty() {
            vec![&self.model]
        } else {
            selected
                .iter()
                .filter_map(|n| rows.get(n).copied())
                .collect()
        };
        for target in targets {
            for (key, v) in target.as_object().ok_or("missing fields")? {
                if matches!(key.as_str(), "kind" | "parent") {
                    continue;
                }
                let (content, kind) = match v {
                    Value::String(t) => (t.clone(), "text"),
                    Value::Bool(b) => ((if *b { "True" } else { "False" }).to_string(), "bool"),
                    Value::Number(n) => (n.to_string(), "number"),
                    _ => continue,
                };
                self.studio
                    .call("SupplyField", &[s(key), s(&content), s(kind), s("")])?;
            }
        }
        Ok(())
    }
    pub fn viewport(&self, w: f64, h: f64) -> Result<()> {
        self.studio.call("Viewport", &[num(w), num(h)])?;
        Ok(())
    }
    pub fn export_name(&self, name: &str) -> Result<()> {
        self.studio.call("ExportName", &[s(name)])?;
        Ok(())
    }
    pub fn read_only(&mut self, reason: &str) -> Result<()> {
        self.studio.call("ReadOnlyView", &[s(reason)])?;
        self.blocked = Some(reason.into());
        self.events.clear();
        Ok(())
    }
    pub fn writable(&self) -> Result<()> {
        match &self.blocked {
            Some(e) => Err(e.clone()),
            None => Ok(()),
        }
    }
    pub fn notice(&self, message: &str) -> Result<()> {
        self.studio
            .call("Notice", &[s(message), flag(self.document.changed())])?;
        Ok(())
    }
    pub fn picture(&mut self, bytes: Vec<u8>) -> Result<()> {
        if bytes.len() > 16_000_000 {
            return Err("Picture exceeds 16 MB".into());
        }
        let png = bytes.starts_with(b"\x89PNG\r\n\x1a\n");
        self.image = bytes;
        self.studio.call("PickedPicture", &[flag(png)])?;
        self.flush()
    }
    pub fn saved(&mut self) -> Result<()> {
        self.document.saved();
        self.history.clear();
        self.writing = false;
        self.notice("Saved")?;
        self.studio.call("DidSave", &[])?;
        self.flush()?;
        self.events.push(json!({"type":"changed","changed":false}));
        Ok(())
    }
    pub fn error(&mut self, message: &str) -> Result<()> {
        self.writing = false;
        self.studio.call("Failed", &[s(message)])?;
        self.events.push(json!({"type":"error","error":message}));
        Ok(())
    }
    pub fn command(&mut self, cmd: &Value) -> Result<()> {
        self.writable()?;
        if self.writing {
            return Err("Save in progress".into());
        }
        if self.hosted && has_code(cmd) {
            return Err("The host owns the code".into());
        }
        let original = self.document.clone();
        self.document.command(cmd)?;
        let scene = self.studio.draw(&self.document);
        match scene {
            Ok(scene) => self.form = scene,
            Err(e) => {
                self.document = original;
                self.studio.previous = Value::Null;
                return Err(e);
            }
        }
        self.studio.call(
            "Committed",
            &[
                s(word(cmd, "op")),
                flag(original.file != self.document.file),
            ],
        )?;
        self.history.push(cmd.clone());
        self.sync()?;
        if cmd["op"] == "rename" {
            self.events
                .push(json!({"type":"renamed","old":cmd["name"],"new":cmd["new"]}));
        }
        self.events
            .push(json!({"type":"changed","changed":self.document.changed()}));
        Ok(())
    }
    fn flush(&mut self) -> Result<()> {
        for _ in 0..16 {
            let batch = self.studio.text("TakeRequests", &[])?;
            if batch.is_empty() {
                return Ok(());
            }
            for req in batch.lines() {
                let (kind, data) = req.split_once('\t').unwrap_or((req, ""));
                match kind {
                    "selection" => {
                        let list = names(data);
                        self.fields(&list)?;
                        self.events.push(json!({"type":"selection","names":list}));
                    }
                    "page" => {
                        let (name, n) = data.split_once('\t').ok_or("invalid page")?;
                        self.studio
                            .active
                            .insert(name.into(), n.parse().map_err(|_| "invalid page")?);
                        self.studio.previous = Value::Null;
                        self.form = self.studio.draw(&self.document)?;
                        self.sync()?;
                    }
                    "command" => self.command(
                        &serde_json::from_str(data).map_err(|e| format!("command {data}: {e}"))?,
                    )?,
                    "save" => {
                        if !self.writing {
                            self.writing = true;
                            self.events
                                .push(json!({"type":"write","commands":self.history}));
                        }
                    }
                    "image" => {
                        let (mode, targets) = data.split_once('\t').ok_or("missing target")?;
                        let mut data = std::mem::take(&mut self.image);
                        if mode == "bmp" {
                            data = calcforms_pal::picture::opaque_bitmap(&data)
                                .ok_or("Cannot convert picture")?;
                        }
                        let actions:Vec<_>=names(targets).iter().map(|name|json!({"op":"set","name":name,"property":"Picture","value":data})).collect();
                        self.command(&Value::Array(actions))?;
                    }
                    "clipboard" => {
                        let mut args = data.splitn(4, '\t');
                        let mut arg = || args.next().ok_or("Invalid clipboard data");
                        let parent: String =
                            serde_json::from_str(arg()?).map_err(|_| "Invalid clipboard parent")?;
                        let grid = [
                            arg()?.parse::<f64>().map_err(|_| "Invalid grid")?,
                            arg()?.parse::<f64>().map_err(|_| "Invalid grid")?,
                        ];
                        let data: Value =
                            serde_json::from_str(arg()?).map_err(|_| "Copy a control first")?;
                        self.command(&json!({"op":"paste","source":data["source"],"grid":grid,"parent":parent}))?;
                    }
                    "copy" => {
                        let list = names(data)
                            .into_iter()
                            .map(str::to_owned)
                            .collect::<Vec<_>>();
                        let source = self.document.copy(&list)?;
                        self.events.push(
                            json!({"type":"copy","text":json!({"source":source}).to_string()}),
                        )
                    }
                    "paste" | "quit" | "picture" => self.events.push(json!({"type":kind})),
                    "locate" => {
                        let line = self
                            .document
                            .file
                            .header
                            .procedures()
                            .find_map(|(name, line)| {
                                name.eq_ignore_ascii_case(data).then_some(line)
                            })
                            .unwrap_or(0);
                        self.studio.call("Location", &[s(data), int(line as i32)])?;
                    }
                    "notify" => self
                        .events
                        .push(serde_json::from_str(data).map_err(|e| e.to_string())?),
                    _ => return Err(format!("unknown editor request {kind}")),
                }
            }
        }
        Err("unexpected recursive editor action".into())
    }
    pub fn host(&mut self, m: &Value) -> Result<()> {
        if !matches!(word(m, "type"), "theme" | "close" | "procedures" | "error") {
            self.writable()?;
        }
        match word(m, "type") {
            "command" => self.command(&m["command"])?,
            "select" | "procedures" => {
                let list = m["names"]
                    .as_array()
                    .ok_or("expected names")?
                    .iter()
                    .filter_map(Value::as_str)
                    .collect::<Vec<_>>()
                    .join("\t");
                self.studio.call(
                    if m["type"] == "select" {
                        "SelectNames"
                    } else {
                        "Procedures"
                    },
                    &[s(&list)],
                )?;
            }
            "save" | "undo" | "redo" => {
                self.studio.call("Action", &[s(word(m, "type"))])?;
            }
            "close" => self
                .events
                .push(json!({"type":"close","changed":self.document.changed()})),
            "theme" => {
                self.studio
                    .call("SetPalette", &[flag(m["theme"] == "dark")])?;
            }
            "saved" => self.saved()?,
            "error" => {
                self.writing = false;
                self.notice(word(m, "error"))?;
            }
            _ => return Err("Unknown host message".into()),
        }
        self.flush()
    }
    pub fn input(&mut self, kind: &str, x: f64, y: f64, mods: i32, text: &str) -> Result<String> {
        let repaint = self
            .studio
            .text("InputEvent", &[s(kind), num(x), num(y), int(mods), s(text)])?;
        self.flush()?;
        Ok(repaint)
    }
    pub fn accessibility(&self) -> Result<Value> {
        let lines = self.studio.text("Accessible", &[])?;
        let mut nodes = vec![];
        for line in lines.lines() {
            let mut parts = line.splitn(3, '\t');
            if let (Some(action), Some(mark), Some(label)) =
                (parts.next(), parts.next(), parts.next())
            {
                nodes.push(json!({"label":label,"selected":mark=="1","action":action}));
            }
        }
        Ok(Value::Array(nodes))
    }
    pub fn layers(&self) -> Result<String> {
        self.studio.text("Layers", &[])
    }
    pub fn scene(&mut self, fast: bool) -> Result<Scene> {
        self.compose(fast, false)
    }
    pub(crate) fn compose(&mut self, fast: bool, overlay_only: bool) -> Result<Scene> {
        if self.panels.is_none() || !fast {
            self.studio.call("DrawEditor", &[])?;
            self.panels = Some(self.studio.snapshot()?);
        }
        let mut out = self.panels.clone().ok_or("missing panels")?;
        out.surface.width = out.surface.width.saturating_sub(12);
        out.surface.height = out.surface.height.saturating_sub(29);
        let bounds = RectF::new(0., 0., out.surface.width as f32, out.surface.height as f32);
        let mut clip = bounds;
        let mut form = bounds;
        let mut overlay = SceneNode::new(NodeId(3 << 48));
        overlay.parent = Some(out.root);
        overlay.bounds = bounds;
        let mut popup = None;
        for line in self.layers()?.lines() {
            let mut parts = line.split_whitespace();
            let op = parts.next().ok_or("invalid scene")?;
            let f: Vec<f32> = parts.filter_map(|t| t.parse().ok()).collect();
            let [x, y, w, h] = f[..] else {
                return Err(format!("invalid drawing {line}"));
            };
            let rect = RectF::new(x, y, w, h);
            if overlay_only && matches!(op, "form" | "grid") {
                continue;
            }
            match op {
                "clip" => {
                    clip = rect;
                    overlay.clip = Some(clip);
                }
                "form" => {
                    form = rect;
                    let (cw, ch) = client(&self.document)?;
                    attach(
                        &mut out,
                        &self.form,
                        1,
                        rect,
                        clip.intersect(rect),
                        [w / cw as f32, h / ch as f32],
                    );
                }
                "menu" => popup = Some(rect),
                "guide" => overlay.prims.push(Prim::FillRect {
                    rect,
                    paint: Paint::Solid(Color::rgba(205, 38, 108, 230)),
                }),
                "grid" => {
                    // The form paints its background first, then the grid, then
                    // its children. Never paint dots over the control faces.
                    let id = NodeId((1 << 48) + 1 + self.form.root.0);
                    if let Some(root) = out.nodes.iter_mut().find(|n| n.id == id) {
                        let (w, h) = client(&self.document)?;
                        let z = form.w / w as f32;
                        let visible = clip.intersect(form);
                        let local = RectF::new(
                            (visible.x - form.x) / z,
                            (visible.y - form.y) / z,
                            visible.w / z,
                            visible.h / z,
                        );
                        dots(
                            root,
                            local,
                            RectF::new(0., 0., w as f32, h as f32),
                            [x / z, y / z],
                        );
                    }
                }
                _ => {
                    let blue = Paint::Solid(Color::rgba(24, 107, 195, 255));
                    if op != "stroke" {
                        overlay.prims.push(Prim::FillRect {
                            rect,
                            paint: if op == "primary" {
                                Paint::Solid(Color::rgba(255, 255, 255, 255))
                            } else {
                                blue.clone()
                            },
                        });
                    }
                    overlay.prims.push(Prim::StrokeRect {
                        rect,
                        stroke: Stroke {
                            paint: blue,
                            width: 0.85,
                        },
                    });
                }
            }
        }
        if overlay_only {
            overlay.parent = None;
            out.root = overlay.id;
            out.nodes = vec![overlay];
            return Ok(out);
        }
        child(&mut out, overlay);
        if let Some(r) = popup {
            self.studio.call("DrawPopup", &[])?;
            attach(&mut out, &self.studio.snapshot()?, 4, r, r, [1., 1.]);
        }
        out.nodes.sort_by_key(|n| n.id);
        out.recompute_frame_hash();
        out.damage.rects = vec![bounds];
        Ok(out)
    }
}
pub fn has_code(c: &Value) -> bool {
    c["op"] == "event" || c.as_array().is_some_and(|a| a.iter().any(has_code))
}
fn child(out: &mut Scene, node: SceneNode) {
    if let Some(root) = out.nodes.iter_mut().find(|n| n.id == out.root) {
        root.children.push(node.id)
    }
    out.nodes.push(node);
}
fn attach(out: &mut Scene, source: &Scene, layer: u64, rect: RectF, clip: RectF, scale: [f32; 2]) {
    let base = layer << 48;
    let map = |n: NodeId| NodeId(base + 1 + n.0);
    let mut wrapper = SceneNode::new(NodeId(base));
    wrapper.parent = Some(out.root);
    wrapper.children.push(map(source.root));
    wrapper.clip = Some(clip);
    wrapper.bounds = rect;
    child(out, wrapper);
    for mut n in source.nodes.iter().cloned() {
        if n.id == source.root {
            n.parent = Some(NodeId(base));
            n.transform = Affine {
                sx: scale[0],
                sy: scale[1],
                tx: rect.x,
                ty: rect.y,
            }
            .compose(n.transform);
        } else {
            n.parent = n.parent.map(map)
        }
        n.id = map(n.id);
        n.children = n.children.into_iter().map(map).collect();
        out.nodes.push(n);
    }
    out.text.extend(source.text.clone());
}
fn dots(layer: &mut SceneNode, clip: RectF, r: RectF, step: [f32; 2]) {
    let [dx, dy] = step;
    if dx < 1. || dy < 1. {
        return;
    }
    let mut x = r.x + dx * ((clip.x - r.x) / dx).ceil().max(1.);
    while x < clip.x + clip.w && layer.prims.len() < 50000 {
        let mut y = r.y + dy * ((clip.y - r.y) / dy).ceil().max(1.);
        while y < clip.y + clip.h && layer.prims.len() < 50000 {
            layer.prims.push(Prim::FillRect {
                rect: RectF::new(x, y, 0.8, 0.8),
                paint: Paint::Solid(Color::rgba(39, 66, 103, 85)),
            });
            y += dy;
        }
        x += dx;
    }
}
