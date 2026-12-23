//! The browser end: text measured and the Scene drawn with a canvas.

use crate::{Closed, Dialog, Runtime, series};
use calcforms_pal::Color;
use calcforms_pal::scene::{
    Affine, CaretTable, EdgeBorder, EdgeEffect, Paint, Prim, PrimSink, RectF, RunMetrics, Scene,
    Stroke, TextAlign, TextKey, TextRun, TextShaper, render_full, text_run_id,
};
use dna_skin_runtime::commands::KeyInput;
use std::sync::Arc;
use wasm_bindgen::prelude::*;
use web_sys::CanvasRenderingContext2d as Canvas;

const FACE: &str = "Tahoma, 'Segoe UI', 'DejaVu Sans', sans-serif";

thread_local! {
    static CANVAS: std::cell::RefCell<Option<Canvas>> = const { std::cell::RefCell::new(None) };
}

#[derive(Debug)]
struct CanvasShaper;

fn font(key: &TextKey) -> String {
    format!("{}px {FACE}", f64::from(key.size_milli_pt) / 1000.0)
}

impl TextShaper for CanvasShaper {
    fn shape(&self, key: &TextKey, text: &str) -> TextRun {
        CANVAS.with_borrow(|canvas| {
            let canvas = canvas.as_ref().expect("a canvas before the first text");
            canvas.set_font(&font(key));
            let width = |text: &str| {
                canvas
                    .measure_text(text)
                    .map_or(0.0, |found| found.width() as f32)
            };
            let mut stops = vec![0.0];
            stops.extend(
                text.char_indices()
                    .map(|(at, letter)| width(&text[..at + letter.len_utf8()])),
            );
            let line = canvas.measure_text("Hg").expect("text metrics");
            TextRun {
                id: text_run_id(key, text),
                key: key.clone(),
                glyphs: Vec::new(),
                metrics: RunMetrics {
                    advance: *stops.last().unwrap_or(&0.0),
                    ascent: line.font_bounding_box_ascent() as f32,
                    descent: line.font_bounding_box_descent() as f32,
                    line_gap: 0.0,
                },
                caret: CaretTable { stops },
                accelerator: key.accelerator_index.map(|index| index as usize),
                source: text.into(),
            }
        })
    }
}

struct Painter<'a> {
    canvas: &'a Canvas,
    scene: &'a Scene,
    /// One device pixel, in points.
    pixel: f64,
}

fn css(color: Color) -> String {
    format!(
        "rgba({},{},{},{})",
        color.red,
        color.green,
        color.blue,
        f64::from(color.alpha) / 255.0
    )
}
fn solid(paint: &Paint) -> String {
    match paint {
        Paint::Solid(color) => css(*color),
        Paint::LinearGradient { stops, .. } => {
            stops.first().map(|stop| css(stop.1)).unwrap_or_default()
        }
    }
}

impl Painter<'_> {
    fn rect(&self, r: RectF, color: &str) {
        self.canvas.set_fill_style_str(color);
        self.canvas
            .fill_rect(r.x.into(), r.y.into(), r.w.into(), r.h.into());
    }
    fn finish(&self, fill: Option<&Paint>, stroke: Option<&Stroke>) {
        if let Some(fill) = fill {
            self.canvas.set_fill_style_str(&solid(fill));
            self.canvas.fill();
        }
        if let Some(stroke) = stroke {
            self.canvas.set_stroke_style_str(&solid(&stroke.paint));
            self.canvas
                .set_line_width(f64::from(stroke.width).max(self.pixel));
            self.canvas.stroke();
        }
    }
    fn edge(&self, r: RectF, border: EdgeBorder, near: Color, far: Color) {
        let t = self.pixel as f32;
        let (near, far) = (css(near), css(far));
        for (on, line, color) in [
            (border.top, RectF::new(r.x, r.y, r.w, t), &near),
            (border.left, RectF::new(r.x, r.y, t, r.h), &near),
            (border.bottom, RectF::new(r.x, r.y + r.h - t, r.w, t), &far),
            (border.right, RectF::new(r.x + r.w - t, r.y, t, r.h), &far),
        ] {
            if on {
                self.rect(line, color);
            }
        }
    }
}

impl PrimSink for Painter<'_> {
    fn push_transform(&mut self, t: Affine) {
        self.canvas.save();
        let _ = self
            .canvas
            .transform(t.sx.into(), 0.0, 0.0, t.sy.into(), t.tx.into(), t.ty.into());
    }
    fn pop_transform(&mut self) {
        self.canvas.restore();
    }
    fn push_clip(&mut self, r: RectF) {
        self.canvas.save();
        self.canvas.begin_path();
        self.canvas
            .rect(r.x.into(), r.y.into(), r.w.into(), r.h.into());
        self.canvas.clip();
    }
    fn pop_clip(&mut self) {
        self.canvas.restore();
    }
    fn draw(&mut self, prim: &Prim) {
        let c = self.canvas;
        match prim {
            Prim::FillRect { rect, paint } => self.rect(*rect, &solid(paint)),
            Prim::Gradient { rect, stops, .. } => {
                self.rect(
                    *rect,
                    &stops.first().map(|stop| css(stop.1)).unwrap_or_default(),
                );
            }
            Prim::StrokeRect { rect, stroke } => {
                c.begin_path();
                let half = f64::from(stroke.width).max(self.pixel) / 2.0;
                c.rect(
                    f64::from(rect.x) + half,
                    f64::from(rect.y) + half,
                    f64::from(rect.w) - 2.0 * half,
                    f64::from(rect.h) - 2.0 * half,
                );
                self.finish(None, Some(stroke));
            }
            Prim::RoundRect {
                rect,
                radius,
                fill,
                stroke,
            } => {
                c.begin_path();
                let _ = c.round_rect_with_f64(
                    rect.x.into(),
                    rect.y.into(),
                    rect.w.into(),
                    rect.h.into(),
                    (*radius).into(),
                );
                self.finish(fill.as_ref(), stroke.as_ref());
            }
            Prim::Ellipse { rect, fill, stroke } => {
                c.begin_path();
                let (rx, ry) = (f64::from(rect.w) / 2.0, f64::from(rect.h) / 2.0);
                let _ = c.ellipse(
                    f64::from(rect.x) + rx,
                    f64::from(rect.y) + ry,
                    rx,
                    ry,
                    0.0,
                    0.0,
                    std::f64::consts::TAU,
                );
                self.finish(fill.as_ref(), stroke.as_ref());
            }
            Prim::Line { a, b, stroke } => {
                c.begin_path();
                c.move_to(a.x.into(), a.y.into());
                c.line_to(b.x.into(), b.y.into());
                self.finish(None, Some(stroke));
            }
            Prim::Polygon { pts, fill, stroke } => {
                c.begin_path();
                for point in pts {
                    c.line_to(point.x.into(), point.y.into());
                }
                c.close_path();
                self.finish(fill.as_ref(), stroke.as_ref());
            }
            Prim::DrawText {
                run,
                rect,
                align,
                clip,
                paint,
                ..
            } => {
                let Some(run) = self.scene.text_run(*run) else {
                    return;
                };
                c.save();
                if *clip {
                    self.push_clip(*rect);
                }
                let c = self.canvas;
                c.set_font(&font(&run.key));
                c.set_fill_style_str(&solid(paint));
                let left = match align {
                    TextAlign::Left => rect.x,
                    TextAlign::Center => rect.x + (rect.w - run.metrics.advance) / 2.0,
                    TextAlign::Right => rect.x + rect.w - run.metrics.advance,
                };
                let line = run.metrics.ascent + run.metrics.descent;
                let base = rect.y + (rect.h - line) / 2.0 + run.metrics.ascent;
                let _ = c.fill_text(&run.source, left.into(), base.into());
                if *clip {
                    self.pop_clip();
                }
                c.restore();
            }
            Prim::DrawImage { .. } => {}
            Prim::DrawEdge {
                rect,
                effect,
                border,
                light,
                shadow,
            } => {
                let t = self.pixel as f32;
                let inner = RectF::new(rect.x + t, rect.y + t, rect.w - 2.0 * t, rect.h - 2.0 * t);
                match effect {
                    EdgeEffect::Flat => self.edge(*rect, *border, *shadow, *shadow),
                    EdgeEffect::Raised => self.edge(*rect, *border, *light, *shadow),
                    EdgeEffect::Sunken => self.edge(*rect, *border, *shadow, *light),
                    EdgeEffect::Etched => {
                        self.edge(*rect, *border, *shadow, *light);
                        self.edge(inner, *border, *light, *shadow);
                    }
                    EdgeEffect::Bump => {
                        self.edge(*rect, *border, *light, *shadow);
                        self.edge(inner, *border, *shadow, *light);
                    }
                }
            }
        }
    }
}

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
        CANVAS.set(Some(canvas.clone()));
        let runtime = Box::leak(Box::new(Runtime::new(Arc::new(CanvasShaper))?));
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
        self.canvas.save();
        let _ = self.canvas.set_transform(scale, 0.0, 0.0, scale, 0.0, 0.0);
        render_full(
            &scene,
            &mut Painter {
                canvas: &self.canvas,
                scene: &scene,
                pixel: 1.0 / scale,
            },
        );
        self.canvas.restore();
        Ok(())
    }
}
