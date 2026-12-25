use super::*;
use calcforms_formfile::FormFile;
use calcforms_pal_web::{paint, CanvasShaper};
use serde_json::json;
use wasm_bindgen::prelude::*;
use web_sys::CanvasRenderingContext2d as Canvas;

#[wasm_bindgen]
pub struct Page {
    studio: Studio,
    designer: Designer,
    canvas: Canvas,
}
#[wasm_bindgen]
impl Page {
    #[wasm_bindgen(constructor)]
    pub fn new(canvas: Canvas, frm: &[u8], frx: &[u8], project: bool) -> Result<Page> {
        let designer = Designer::new(FormFile::open(frm, frx, project)?);
        let studio = Studio::new(Arc::new(CanvasShaper::new(canvas.clone())))?;
        Ok(Self {
            studio,
            designer,
            canvas,
        })
    }
    pub fn model(&self) -> Result<String> {
        let mut model = self.designer.show()?;
        model["client"] = json!(client(&self.designer)?);
        model["changed"] = self.designer.changed().into();
        model["procedures"] = json!(self
            .designer
            .file
            .header
            .code
            .lines()
            .filter_map(|l| {
                let words: Vec<_> = l.split_whitespace().collect();
                let pos = words.iter().position(|w| w.eq_ignore_ascii_case("Sub"))?;
                words.get(pos + 1)?.split('(').next()
            })
            .collect::<Vec<_>>());
        Ok(model.to_string())
    }
    pub fn command(&mut self, cmd: &str) -> Result<()> {
        self.designer
            .command(&serde_json::from_str(cmd).map_err(|e| e.to_string())?)
    }
    pub fn select_page(&mut self, name: &str, index: usize) {
        self.studio.active.insert(name.into(), index);
        self.studio.previous = Value::Null;
    }
    pub fn copy(&self, names: &str) -> Result<String> {
        let names: Vec<String> = serde_json::from_str(names).map_err(|e| e.to_string())?;
        Ok(self.designer.copy(&names)?.to_string())
    }
    pub fn save_bytes(&self) -> Result<String> {
        let (frm, frx) = self.designer.file.encode()?;
        Ok(json!({"frm":frm,"frx":frx}).to_string())
    }
    pub fn saved(&mut self) {
        self.designer.saved()
    }
    pub fn paint(&mut self, scale: f64) -> Result<String> {
        let scene = self.studio.draw(&self.designer)?;
        paint(&self.canvas, &scene, scale);
        let description = self
            .studio
            .call("Describe", &[])?
            .as_bstr()
            .map(|b| b.to_string())
            .unwrap_or_default();
        let a = calcforms_pal::accessibility::AccessibilitySnapshot::parse(&description)
            .map_err(|e| format!("accessibility: {e:?}"))?;
        Ok(json!(a
            .nodes
            .iter()
            .map(|n| json!({"name":n.name,"role":n.role,"place":n.place,"visible":n.visible}))
            .collect::<Vec<_>>())
        .to_string())
    }
    pub fn panel(
        &self,
        canvas: Canvas,
        scale: f64,
        width: f64,
        height: f64,
        bg: i32,
        rows: &str,
    ) -> Result<()> {
        let rows: Vec<(String, f64, f64, f64, f64, i32, i32, bool, f64)> =
            serde_json::from_str(rows).map_err(|e| e.to_string())?;
        self.studio.call(
            "StartBoard",
            &[int(1), s(""), num(width), num(height), int(bg)],
        )?;
        for (i, (caption, x, y, w, h, background, foreground, bold, size)) in
            rows.iter().enumerate()
        {
            self.studio.call(
                "PanelRow",
                &[
                    s(&format!("Row{i}")),
                    s(caption),
                    num(*x),
                    num(*y),
                    num(*w),
                    num(*h),
                    int(*background),
                    int(*foreground),
                    flag(*bold),
                    num(*size),
                ],
            )?;
        }
        let scene = self.studio.render()?;
        paint(&canvas, &scene, scale);
        Ok(())
    }
}
