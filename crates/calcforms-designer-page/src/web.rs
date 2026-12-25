//! Canvas/byte transport. The native and web hosts call the same VBA entry points.
use super::{editor::Editor, *};
use calcforms_formfile::FormFile;
use calcforms_pal_web::{paint, CanvasShaper};
use serde_json::json;
use wasm_bindgen::prelude::*;
use web_sys::CanvasRenderingContext2d as Canvas;

#[wasm_bindgen]
pub struct Page {
    editor: Editor,
    canvas: Canvas,
    backdrop: Option<web_sys::OffscreenCanvas>,
    capture: bool,
}
#[wasm_bindgen]
impl Page {
    #[wasm_bindgen(constructor)]
    pub fn new(
        canvas: Canvas,
        frm: &[u8],
        frx: &[u8],
        project: bool,
        hosted: bool,
    ) -> Result<Page> {
        let document = Designer::new(FormFile::open(frm, frx, project)?);
        let studio = Studio::new(Arc::new(CanvasShaper::new(canvas.clone())))?;
        Ok(Self {
            editor: Editor::new(studio, document, hosted)?,
            canvas,
            backdrop: None,
            capture: false,
        })
    }
    pub fn read_only(&mut self, reason: &str) -> Result<()> {
        self.editor.read_only(reason)
    }
    pub fn picture(&mut self, data: &[u8]) -> Result<()> {
        self.editor.picture(data.to_vec())
    }
    pub fn model(&self) -> Result<String> {
        Ok(self.editor.document.show()?.to_string())
    }
    pub fn changed(&self) -> bool {
        self.editor.document.changed()
    }
    pub fn message(&mut self, request: &str) -> Result<()> {
        let m: Value = serde_json::from_str(request).map_err(|e| e.to_string())?;
        if m["version"] != 1 {
            return Err("unsupported version".into());
        }
        self.editor.host(&m)
    }
    pub fn input(
        &mut self,
        kind: &str,
        x: f64,
        y: f64,
        modifiers: i32,
        text: &str,
    ) -> Result<String> {
        self.capture = kind == "down";
        if kind != "move" {
            self.backdrop = None;
        }
        self.editor.input(kind, x, y, modifiers, text)
    }
    pub fn error(&mut self, text: &str) -> Result<()> {
        self.editor.error(text)
    }
    pub fn events(&mut self) -> String {
        json!(std::mem::take(&mut self.editor.events)).to_string()
    }
    pub fn save_bytes(&self) -> Result<String> {
        self.editor.writable()?;
        let (frm, frx) = self.editor.document.file.encode()?;
        Ok(json!({"frm":frm,"frx":frx}).to_string())
    }
    pub fn viewport(&self, w: f64, h: f64) -> Result<()> {
        self.editor.viewport(w, h)
    }
    pub fn paint(&mut self, scale: f64, fast: bool) -> Result<()> {
        // A pointer drag changes just the outlines. Keep the static layer
        // offscreen until the next full paint, including resize or theme.
        if fast {
            if let Some(sheet) = &self.backdrop {
                if self
                    .canvas
                    .draw_image_with_offscreen_canvas(sheet, 0., 0.)
                    .is_ok()
                {
                    paint(&self.canvas, &self.editor.compose(true, true)?, scale);
                    return Ok(());
                }
            }
        }
        self.backdrop = None;
        let mut scene = self.editor.scene(fast)?;
        if std::mem::take(&mut self.capture) {
            let overlay = calcforms_pal::scene::NodeId(3 << 48);
            if let Some(n) = scene.nodes.iter_mut().find(|n| n.id == overlay) {
                n.visible = false;
                paint(&self.canvas, &scene, scale);
                self.backdrop = self.capture_layer();
                scene.root = overlay;
                if let Some(n) = scene.nodes.iter_mut().find(|n| n.id == overlay) {
                    n.visible = true
                }
            }
        }
        paint(&self.canvas, &scene, scale);
        Ok(())
    }
    pub fn accessibility(&self) -> Result<String> {
        Ok(self.editor.accessibility()?.to_string())
    }
}

impl Page {
    fn capture_layer(&self) -> Option<web_sys::OffscreenCanvas> {
        let source = self.canvas.canvas()?;
        let dest = web_sys::OffscreenCanvas::new(source.width(), source.height()).ok()?;
        let context = dest
            .get_context("2d")
            .ok()??
            .dyn_into::<web_sys::OffscreenCanvasRenderingContext2d>()
            .ok()?;
        context
            .draw_image_with_html_canvas_element(&source, 0., 0.)
            .ok()?;
        Some(dest)
    }
}
