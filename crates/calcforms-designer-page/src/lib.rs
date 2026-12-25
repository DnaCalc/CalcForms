//! A single precompiled CalcForms library. The edited form supplies data only.
use calcforms_calcvba_adapter::surface::{self, SharedShaper, SurfaceFactory};
use calcforms_designer::{Designer, Result};
use calcforms_formfile::{ControlKind as K, Folder, Node};
use calcforms_pal::{picture::Picture, scene::Scene};
use calcvba_com::platform::portable::{PortableDispatch, PortableObjectFactory};
use calcvba_hal::{
    adapters::builder::HostBuilder,
    callbacks::HostCallbacks,
    model::{HalProfileId, HostPolicy, WasmRuntimeClass},
};
use calcvba_host::{Backend, BoundProcedure, Module, OwnedSession};
use calcvba_runtime::Variant as V;
use serde_json::Value;
use std::sync::atomic::{AtomicBool, Ordering};
use std::{collections::BTreeMap, sync::Arc};

struct Quiet;
impl HostCallbacks for Quiet {
    fn on_msg_box(&self, _: &str, _: i32) -> i32 {
        1
    }
    fn on_input_box(&self, _: &str, default: &str) -> String {
        default.into()
    }
    fn on_status_bar(&self, _: &str) {}
    fn on_debug_print(&self, _: &str) {}
}
fn s(t: &str) -> V {
    V::from_string(t)
}
fn num(v: f64) -> V {
    V::from_f64(v)
}
fn int(v: i32) -> V {
    V::from_i32(v)
}
fn flag(v: bool) -> V {
    V::from_bool(v)
}
fn word<'a>(v: &'a Value, key: &str) -> &'a str {
    v[key].as_str().unwrap_or("")
}
fn value(v: &Value, key: &str) -> f64 {
    v[key].as_f64().unwrap_or(0.)
}
fn color(v: &Value, key: &str) -> V {
    int(v[key].as_u64().unwrap_or(0) as i32)
}

// UserForm.Render patches its last resident scene. Keep that scene when
// the VBA editor renders its own panels and dialogs between form edits.
#[derive(Debug)]
struct Surfaces {
    preview: SurfaceFactory,
    ui: SurfaceFactory,
    drawing_form: Arc<AtomicBool>,
}
// A session can reuse a dispatch object across renders. Route at invocation.
struct DrawingTarget {
    preview: Box<dyn PortableDispatch>,
    ui: Box<dyn PortableDispatch>,
    drawing_form: Arc<AtomicBool>,
}
impl PortableObjectFactory for Surfaces {
    fn create(&self) -> Box<dyn PortableDispatch> {
        Box::new(DrawingTarget {
            preview: self.preview.create(),
            ui: self.ui.create(),
            drawing_form: self.drawing_form.clone(),
        })
    }
}
impl PortableDispatch for DrawingTarget {
    fn invoke(&self, member: &str, args: &[V]) -> Result<V> {
        if self.drawing_form.load(Ordering::Relaxed) {
            self.preview.invoke(member, args)
        } else {
            self.ui.invoke(member, args)
        }
    }
    fn get(&self, member: &str) -> Result<V> {
        self.ui.get(member)
    }
    fn put(&self, member: &str, v: V) -> Result<()> {
        self.ui.put(member, v)
    }
    fn member_names(&self) -> Vec<String> {
        self.ui.member_names()
    }
}

pub struct Studio {
    session: OwnedSession,
    calls: BTreeMap<String, BoundProcedure>,
    surface: Arc<Surfaces>,
    previous: Value,
    active: BTreeMap<String, usize>,
}
impl Studio {
    pub fn new(shaper: SharedShaper) -> Result<Self> {
        let surface = Arc::new(Surfaces {
            preview: SurfaceFactory::with_shaper(shaper.clone()),
            ui: SurfaceFactory::with_shaper(shaper),
            drawing_form: Arc::default(),
        });
        let objects = Arc::new(calcvba_com::PortableComProjection::new());
        objects.register_object(surface::SURFACE_PROG_ID, surface.clone());
        let host = HostBuilder::new()
            .profile(if cfg!(target_arch = "wasm32") {
                HalProfileId::Wasm
            } else {
                HalProfileId::Linux
            })
            .policy(HostPolicy::native().with_wasm_runtime_class(WasmRuntimeClass::BrowserSandbox))
            .callbacks(Arc::new(Quiet))
            .portable_objects(objects)
            .build();
        let session =
            Module::from_image(include_bytes!(concat!(env!("OUT_DIR"), "/designer.image")))
                .map_err(|e| e.to_string())?
                .with_host(host)
                .into_session(Backend::Interpreter)
                .map_err(|e| e.to_string())?;
        let mut calls = BTreeMap::new();
        for p in session
            .procedures()
            .filter(|p| matches!(p.module.as_str(), "Host" | "Designer"))
        {
            if let Ok(bound) = session.bind_procedure(p) {
                calls.insert(p.name.clone(), bound);
            }
        }
        Ok(Self {
            session,
            calls,
            surface,
            previous: Value::Null,
            active: BTreeMap::new(),
        })
    }
    fn call(&self, name: &str, args: &[V]) -> Result<V> {
        let p = self
            .calls
            .get(name)
            .ok_or_else(|| format!("missing designer procedure {name}"))?;
        self.session
            .call_bound(p, args, u64::MAX)
            .map_err(|e| format!("{name}: {e}"))
    }
    fn render(&self) -> Result<Scene> {
        self.call("DrawBoard", &[])?;
        self.surface
            .preview
            .snapshot()?
            .scene
            .ok_or("empty scene".into())
    }
    fn field(&self, key: &str, v: V) -> Result<()> {
        self.call("SetField", &[s(key), v])
            .map_err(|e| format!("{key}: {e}"))?;
        Ok(())
    }
    fn populate(&self, n: &Node, v: &Value, owner: &str, page: bool, create: bool) -> Result<()> {
        let name = n.name();
        let k = n.kind();
        let class = k.map(K::class_name).unwrap_or("Label");
        if create {
            self.call("CreateItem", &[s(class), s(&name), s(owner), flag(page)])?;
            if matches!(k, Some(K::TabStrip | K::MultiPage)) {
                for (id, title) in n.tab_items()? {
                    self.call(
                        "AddTab",
                        &[flag(k == Some(K::MultiPage)), s(&id), s(&title)],
                    )?;
                }
            }
        } else {
            self.call("SelectItem", &[s(&name)])?;
        }
        if k.is_none() {
            self.field("Caption", s(&format!("[{name}]")))?;
        } else {
            self.call(
                "StyleItem",
                &[
                    color(v, "BackColor"),
                    color(v, "ForeColor"),
                    flag(v["Enabled"] != false),
                ],
            )?;
            if let Some(caption) = v["Caption"].as_str() {
                self.field("Caption", s(caption))?
            }
            if let Some(font) = v["Font"].as_str() {
                let mut parts = font.splitn(4, ' ');
                let size = parts.next().and_then(|v| v.parse().ok()).unwrap_or(8.25);
                let effects = parts.next().and_then(|v| v.parse().ok()).unwrap_or(0);
                let family = parts.nth(1).unwrap_or("Tahoma");
                self.call(
                    "TextStyle",
                    &[
                        s(if family.is_empty() { "Tahoma" } else { family }),
                        num(size),
                        int(effects),
                    ],
                )?;
            }
            for key in [
                "BorderStyle",
                "BorderColor",
                "SpecialEffect",
                "PictureSizeMode",
                "PictureAlignment",
                "Min",
                "Max",
                "Orientation",
            ] {
                if let Some(x) = v[key].as_i64() {
                    self.field(key, int(x as i32))?
                }
            }
            for key in ["MultiLine", "WordWrap", "IntegralHeight"] {
                if let Some(b) = v[key].as_bool() {
                    self.field(key, flag(b))?
                }
            }
            if let Some(group) = v["GroupName"].as_str() {
                self.field("GroupName", s(group))?
            }
            match k {
                Some(K::TextBox | K::ComboBox) => self.field("Text", s(word(v, "Value")))?,
                Some(kind) if kind.is_check() => {
                    self.field("Value", flag(word(v, "Value") == "1"))?
                }
                Some(K::SpinButton | K::ScrollBar) => {
                    self.field("Value", int(value(v, "Value") as i32))?
                }
                Some(K::TabStrip | K::MultiPage) => {
                    let index = self
                        .active
                        .get(&name)
                        .copied()
                        .unwrap_or(value(v, "Value") as usize);
                    if index < n.tab_items()?.len() {
                        self.field("Value", int(index as i32))?
                    }
                }
                _ => {}
            }
            if let Some((_, pic)) = n.picture()?.and_then(Picture::keep) {
                self.field("Picture", s(&pic.text()))?;
            }
        }
        self.call(
            "Place",
            &["Left", "Top", "Width", "Height"].map(|key| num(value(v, key))),
        )?;
        Ok(())
    }
    fn controls(
        &self,
        folder: &Folder,
        rows: &BTreeMap<&str, &Value>,
        owner: &str,
        page: bool,
        old: &BTreeMap<&str, &Value>,
    ) -> Result<()> {
        for n in &folder.children {
            let name = n.name();
            if name.is_empty() {
                continue;
            }
            let v = rows.get(name.as_str()).ok_or("missing control")?;
            if n.class() != 7 && old.get(name.as_str()) != Some(v) {
                self.populate(n, v, owner, page, old.is_empty())
                    .map_err(|e| format!("{name}: {e}"))?;
            }
            if let Some(sub) = &n.nested {
                self.controls(sub, rows, &name, n.class() == 7, old)?
            }
        }
        Ok(())
    }
    pub fn draw(&mut self, d: &Designer) -> Result<Scene> {
        self.surface.drawing_form.store(true, Ordering::Relaxed);
        let result = self.draw_form(d);
        self.surface.drawing_form.store(false, Ordering::Relaxed);
        result
    }
    fn draw_form(&mut self, d: &Designer) -> Result<Scene> {
        let model = d.show()?;
        let create = structure(&model) != structure(&self.previous);
        let old = if create {
            BTreeMap::new()
        } else {
            index(&self.previous)
        };
        if create {
            let (w, h) = client(d)?;
            self.call(
                "StartBoard",
                &[
                    int(0),
                    s(word(&model, "Caption")),
                    num(w),
                    num(h),
                    color(&model, "BackColor"),
                ],
            )?;
            if let Some((_, pic)) = d.file.root.form.picture()?.and_then(Picture::keep) {
                self.call("BoardPicture", &[s(&pic.text())])?;
            }
        } else {
            self.call("ChooseBoard", &[int(0)])?;
        }
        let result = self.controls(&d.file.root, &index(&model), "", false, &old);
        self.previous = Value::Null;
        result?;
        let mut scene = self.render()?;
        let (w, h) = client(d)?;
        scene.surface.width = w.round() as _;
        scene.surface.height = h.round() as _;
        self.previous = model;
        Ok(scene)
    }
}
impl Drop for Studio {
    fn drop(&mut self) {
        for id in 0..4 {
            let _ = self.call("Release", &[int(id)]);
        }
    }
}
fn index(model: &Value) -> BTreeMap<&str, &Value> {
    model["controls"]
        .as_array()
        .into_iter()
        .flatten()
        .map(|v| (word(v, "Name"), v))
        .collect()
}
fn structure(model: &Value) -> Vec<&Value> {
    let mut out: Vec<_> = ["Width", "Height", "Caption", "BackColor", "Picture"]
        .iter()
        .map(|key| &model[*key])
        .collect();
    for v in model["controls"].as_array().into_iter().flatten() {
        out.extend([
            &v["kind"],
            &v["Name"],
            &v["parent"],
            &v["tabs"],
            &v["Picture"],
        ])
    }
    out
}
pub fn client(d: &Designer) -> Result<(f64, f64)> {
    let size = |key| {
        d.file
            .header
            .get(key)
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| v.is_finite() && (1.0..=655340.).contains(v))
            .map(|v| v / 20.)
            .ok_or("invalid client dimensions".to_string())
    };
    Ok((size("ClientWidth")?, size("ClientHeight")?))
}
pub mod editor;
#[cfg(target_arch = "wasm32")]
mod web;
