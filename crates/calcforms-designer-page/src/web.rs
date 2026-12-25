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
        })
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
        self.editor.input(kind, x, y, modifiers, text)
    }
    pub fn error(&mut self, text: &str) -> Result<()> {
        self.editor.error(text)
    }
    pub fn events(&mut self) -> String {
        json!(std::mem::take(&mut self.editor.events)).to_string()
    }
    pub fn save_bytes(&self) -> Result<String> {
        let (frm, frx) = self.editor.document.file.encode()?;
        Ok(json!({"frm":frm,"frx":frx}).to_string())
    }
    pub fn viewport(&self, w: f64, h: f64) -> Result<()> {
        self.editor.viewport(w, h)
    }
    pub fn paint(&mut self, scale: f64, fast: bool) -> Result<()> {
        paint(&self.canvas, &self.editor.scene(fast)?, scale);
        Ok(())
    }
    pub fn accessibility(&self) -> Result<String> {
        Ok(self.editor.accessibility()?.to_string())
    }
}
