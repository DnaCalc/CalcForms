//! Text measured and a Scene drawn with a canvas of a browser page.

use calcforms_pal::scene::{
    render_full, text_run_id, Affine, CaretTable, EdgeBorder, EdgeEffect, Paint, Prim, PrimSink,
    RectF, RunMetrics, Scene, Stroke, TextAlign, TextKey, TextRun, TextShaper,
};
use calcforms_pal::Color;
use web_sys::CanvasRenderingContext2d as Canvas;

const FACE: &str = "Tahoma, 'Segoe UI', 'DejaVu Sans', sans-serif";

/// The most letters measured at one time.
const MOST_LETTERS: usize = 256;

thread_local! {
    static CANVAS: std::cell::RefCell<Option<Canvas>> = const { std::cell::RefCell::new(None) };
}

/// Measures text with the canvas given to [`CanvasShaper::new`]. A canvas belongs to its thread, and so
/// does the measuring.
#[derive(Debug)]
pub struct CanvasShaper(());

impl CanvasShaper {
    pub fn new(canvas: Canvas) -> Self {
        CANVAS.set(Some(canvas));
        Self(())
    }
}

fn font(key: &TextKey) -> String {
    format!("{}px {FACE}", f64::from(key.size_milli_pt) / 1000.0)
}

impl TextShaper for CanvasShaper {
    fn shape(&self, key: &TextKey, text: &str) -> TextRun {
        CANVAS.with_borrow(|canvas| {
            // Without a canvas, or with one that the page lost, letters are half as wide as high.
            let em = key.size_milli_pt as f32 / 1000.0;
            let found = |text: &str| canvas.as_ref()?.measure_text(text).ok();
            if let Some(canvas) = canvas {
                canvas.set_font(&font(key));
            }
            let width = |text: &str| {
                found(text).map_or(text.chars().count() as f32 * em / 2.0, |found| {
                    found.width() as f32
                })
            };
            let mut stops = vec![0.0];
            // The browser reads all of a text to measure it, so a long one is measured in parts
            // and not from its start for each letter.
            let mut from = (0, 0.0);
            for (count, (at, letter)) in text.char_indices().enumerate() {
                let end = at + letter.len_utf8();
                let stop = from.1 + width(&text[from.0..end]);
                stops.push(stop);
                if (count + 1) % MOST_LETTERS == 0 {
                    from = (end, stop);
                }
            }
            let line = found("Hg");
            let side = |side: Option<f64>, otherwise: f32| {
                side.filter(|side| side.is_finite())
                    .map_or(em * otherwise, |side| side as f32)
            };
            TextRun {
                id: text_run_id(key, text),
                key: key.clone(),
                glyphs: Vec::new(),
                metrics: RunMetrics {
                    advance: *stops.last().unwrap_or(&0.0),
                    ascent: side(
                        line.as_ref()
                            .map(web_sys::TextMetrics::font_bounding_box_ascent),
                        1.0,
                    ),
                    descent: side(
                        line.as_ref()
                            .map(web_sys::TextMetrics::font_bounding_box_descent),
                        0.2,
                    ),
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

/// Draws nothing.
const CLEAR: &str = "rgba(0,0,0,0)";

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
        Paint::LinearGradient { stops, .. } => stops
            .first()
            .map_or_else(|| CLEAR.into(), |stop| css(stop.1)),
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
                    &stops
                        .first()
                        .map_or_else(|| CLEAR.into(), |stop| css(stop.1)),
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
            Prim::DrawImage { image, dst, .. } => {
                if draw_picture(self.canvas, *image, *dst).is_none() {
                    self.canvas.set_fill_style_str("#d6dce6");
                    self.canvas
                        .fill_rect(dst.x.into(), dst.y.into(), dst.w.into(), dst.h.into());
                }
            }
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

/// Draws `scene` on the whole canvas at `scale` device pixels to a point.
pub fn paint(canvas: &Canvas, scene: &Scene, scale: f64) {
    // A canvas that is folded away has no size.
    if !(scale.is_finite() && scale > 0.0) {
        return;
    }
    canvas.save();
    let _ = canvas.set_transform(scale, 0.0, 0.0, scale, 0.0, 0.0);
    render_full(
        scene,
        &mut Painter {
            canvas,
            scene,
            pixel: 1.0 / scale,
        },
    );
    canvas.restore();
}

fn draw_picture(canvas: &Canvas, id: calcforms_pal::scene::ImageHandle, dst: RectF) -> Option<()> {
    use wasm_bindgen::{Clamped, JsCast};
    let pic = calcforms_pal::picture::Picture::of(id)?;
    let data = calcforms_pal::picture::pixels(&pic.bytes)?;
    let (w, h) = data.dimensions();
    let sheet = web_sys::OffscreenCanvas::new(w, h).ok()?;
    let context = sheet
        .get_context("2d")
        .ok()??
        .dyn_into::<web_sys::OffscreenCanvasRenderingContext2d>()
        .ok()?;
    let image =
        web_sys::ImageData::new_with_u8_clamped_array_and_sh(Clamped(data.as_raw()), w, h).ok()?;
    context.put_image_data(&image, 0., 0.).ok()?;
    canvas
        .draw_image_with_offscreen_canvas_and_dw_and_dh(
            &sheet,
            dst.x.into(),
            dst.y.into(),
            dst.w.into(),
            dst.h.into(),
        )
        .ok()
}
