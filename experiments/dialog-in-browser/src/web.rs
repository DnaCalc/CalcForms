//! The browser end: the page's calls.

use crate::{Closed, Dialog, Runtime, series};
use calcforms_pal_web::{CanvasShaper, paint};
use dna_skin_runtime::commands::KeyInput;
use std::sync::Arc;
use wasm_bindgen::prelude::*;
use web_sys::CanvasRenderingContext2d as Canvas;

/// What the page holds: the compiled library and the open dialog.
#[wasm_bindgen]
pub struct Page {
    dialog: Option<Dialog<'static>>,
    runtime: &'static Runtime,
    canvas: Canvas,
}

fn answer(closed: Option<Closed>) -> Option<String> {
    closed.map(|closed| {
        if closed == Closed::Accept {
            "accept"
        } else {
            "cancel"
        }
        .into()
    })
}

#[wasm_bindgen]
impl Page {
    #[wasm_bindgen(constructor)]
    pub fn new(canvas: Canvas) -> Result<Page, String> {
        std::panic::set_hook(Box::new(|info| wasm_bindgen::throw_str(&info.to_string())));
        let shaper = Arc::new(CanvasShaper::new(canvas.clone()));
        let runtime = Box::leak(Box::new(Runtime::new(shaper)?));
        Ok(Self {
            dialog: None,
            runtime,
            canvas,
        })
    }
    /// Opens the dialog. Its width and height, in points.
    pub fn open(&mut self) -> Result<Vec<f64>, String> {
        self.dialog = None;
        let dialog = Dialog::open(self.runtime, series::state())?;
        let size = vec![dialog.size.0, dialog.size.1];
        self.dialog = Some(dialog);
        Ok(size)
    }
    fn dialog(&mut self) -> Result<&mut Dialog<'static>, String> {
        self.dialog
            .as_mut()
            .ok_or_else(|| "no dialog is open".into())
    }
    #[allow(clippy::too_many_arguments)]
    pub fn key(
        &mut self,
        key: String,
        code: i16,
        ctrl: bool,
        alt: bool,
        shift: bool,
        meta: bool,
        alt_graph: bool,
        composing: bool,
    ) -> Result<Option<String>, String> {
        let input = KeyInput {
            key,
            ctrl,
            alt,
            shift,
            meta,
            alt_graph,
            composing,
        };
        Ok(answer(self.dialog()?.key(&input, code)?))
    }
    pub fn mouse(
        &mut self,
        kind: &str,
        x: f64,
        y: f64,
        shift: i16,
    ) -> Result<Option<String>, String> {
        Ok(answer(
            self.dialog()?.mouse(kind, x as i32, y as i32, shift)?,
        ))
    }
    pub fn paste(&mut self, text: &str) -> Result<Option<String>, String> {
        Ok(answer(self.dialog()?.paste(text)?))
    }
    pub fn accessibility(&mut self) -> Result<String, String> {
        self.dialog()?.accessibility()
    }
    /// The dialog model's values, one `field=value` to a line.
    pub fn values(&mut self) -> Result<String, String> {
        let state = &self.dialog()?.state;
        Ok(state.spec.tabs[0]
            .fields
            .iter()
            .map(|field| format!("{}={:?}\n", field.id, state.value(field.id)))
            .collect())
    }
    /// Draws the dialog at `scale` device pixels to a point.
    pub fn paint(&mut self, scale: f64) -> Result<(), String> {
        let scene = self.dialog()?.scene()?;
        paint(&self.canvas, &scene, scale);
        Ok(())
    }
}
