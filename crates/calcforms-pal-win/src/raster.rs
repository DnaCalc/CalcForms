//! tiny-skia rasterizer for the Scene primitive vocabulary.
//!
//! [`SkiaSink`] implements [`calcforms_pal::scene::PrimSink`]: the Scene kernel walks
//! the retained tree, pushing transforms/clips and the §6.2 primitives, and this sink
//! turns them into pixels in a `tiny_skia::Pixmap`. It is the *visible* counterpart to
//! the deterministic [`calcforms_pal::scene::HeadlessSink`] golden oracle: same walk,
//! same geometry, but with curved fills, gradients, 3D edges, and ab_glyph text
//! actually rasterized.
//!
//! Geometry is transformed to device space by the sink (mirroring `HeadlessSink`'s
//! `cur`/`clip` stacks) and handed to tiny-skia with an identity transform, so clips —
//! always axis-aligned in v1 — live in device space as a single rect/`Mask`. Text is
//! composited per-pixel against that device clip rect (no `Mask` needed). An ambient
//! *device transform* (physical-pixels ÷ logical-surface) is the sink's initial `cur`,
//! so a 200×120-pt form fills a 600×360-px window crisply.

use ab_glyph::{point as ab_point, Font, GlyphId, PxScale};
use calcforms_pal::scene::{
    render_damage, render_full, Affine, EdgeBorder, EdgeEffect, ImageHandle, ImageMode, Paint,
    Prim, PrimSink, RectF, Scene, Stroke, TextAlign, TextFlags, TextRunId,
};
use calcforms_pal::Color;
use tiny_skia as ts;

use crate::text::{em_height, FontTable, SceneTextResolver, TextResolver};

/// 4-cubic circle/ellipse approximation constant.
const KAPPA: f32 = 0.552_284_8;

/// Render a whole scene into `pixmap`, scaling the logical surface into the
/// (physical-pixel) pixmap. Clears to opaque white first; the scene root is expected
/// to paint the form background over it.
///
/// The ambient device transform is a **uniform** scale (`min(width-fit, height-fit)`),
/// top-left anchored. The Scene `Affine` is translate + uniform-scale in v1 (see
/// `scene::Affine` / `RENDERING_ARCHITECTURE.md`), so deriving an anisotropic device
/// scale here would feed the rest of the pipeline a transform it does not model
/// (round-rect radii and edge/stroke thickness are scalar-scaled). Uniform fit keeps
/// the form's aspect ratio on any window size; if the pixmap aspect differs from the
/// surface, the unused margin shows the white clear.
pub fn render_scene_to_pixmap(scene: &Scene, pixmap: &mut ts::Pixmap, fonts: &FontTable) {
    pixmap.fill(ts::Color::WHITE);
    let scale = device_fit_scale(scene, pixmap);
    let device = Affine {
        sx: scale,
        sy: scale,
        tx: 0.0,
        ty: 0.0,
    };
    // Text is resolved from the scene's own resident run store (shaped on change), so
    // repaint blits glyphs without re-shaping. The resolver and `render_full` both
    // borrow `scene` immutably.
    let resolver = SceneTextResolver::new(scene, fonts);
    let mut sink = SkiaSink::new(pixmap, device, &resolver);
    render_full(scene, &mut sink);
}

/// The uniform device-fit scale (logical surface → device pixels), shared by full and
/// incremental repaint so both map geometry identically.
fn device_fit_scale(scene: &Scene, pixmap: &ts::Pixmap) -> f32 {
    let fit_x = pixmap.width() as f32 / (scene.surface.width.max(1) as f32);
    let fit_y = pixmap.height() as f32 / (scene.surface.height.max(1) as f32);
    fit_x.min(fit_y)
}

/// INCREMENTAL repaint (oxforms-rq5.3): repaint only the scene's damage onto a *retained*
/// `pixmap` (the previous frame's pixels), leaving everything outside the damage untouched.
/// This realizes determinism invariant (b) at the backend — the result is pixel-identical to
/// [`render_scene_to_pixmap`] of the same scene (proven by tests) — while recomputing only
/// the changed regions.
///
/// Per damage rect: clear it to the background, then `render_damage` **clipped to that rect**.
/// The per-rect clip is load-bearing: `render_damage` repaints every node intersecting the
/// damage (including the root, whose background fill spans the whole surface), so without a
/// per-rect clip the root would erase undamaged controls that lie between two disjoint damage
/// rects. The clip + clear use the same integer-outward device rect, so the repainted region
/// exactly covers the cleared region (no sub-pixel seam at a fractional scale).
///
/// Caller contract: `pixmap` already holds the prior frame and matches the window size; on a
/// resize or first frame the caller must `render_scene_to_pixmap` (full) instead, since there
/// is no valid prior framebuffer to retain.
pub fn repaint_scene_damage(scene: &Scene, pixmap: &mut ts::Pixmap, fonts: &FontTable) {
    if scene.damage.rects.is_empty() {
        return; // nothing changed since the prior frame: the retained pixmap is current.
    }
    let scale = device_fit_scale(scene, pixmap);
    let (pw, ph) = (pixmap.width(), pixmap.height());

    // Clear every damage rect first (all rects, before any repaint), so an overlapping pair
    // is cleared once and each rect's repaint pass paints over a clean background.
    let dev_rects: Vec<(u32, u32, u32, u32)> = scene
        .damage
        .rects
        .iter()
        .map(|r| device_pixel_rect(*r, scale, pw, ph))
        .collect();
    for &dr in &dev_rects {
        clear_device_rect(pixmap, pw, dr);
    }

    let resolver = SceneTextResolver::new(scene, fonts);
    let device = Affine {
        sx: scale,
        sy: scale,
        tx: 0.0,
        ty: 0.0,
    };
    let mut sink = SkiaSink::new(pixmap, device, &resolver);
    for &(x, y, w, h) in &dev_rects {
        if w == 0 || h == 0 {
            continue;
        }
        // Clip to the integer-aligned device rect (matches the cleared region exactly), then
        // repaint every node intersecting the damage. Passing the full DamageSet each pass
        // keeps an overlapping region's z-stack consistent across passes (idempotent).
        sink.push_device_clip(RectF::new(x as f32, y as f32, w as f32, h as f32));
        render_damage(scene, &mut sink, &scene.damage);
        sink.pop_clip();
    }
}

/// The device-pixel rectangles `[(x, y, width, height)]` that [`repaint_scene_damage`] will
/// rewrite for this scene's damage (outward-rounded and clamped to the pixmap, empty ones
/// dropped). The window presents exactly these through softbuffer's damage-aware present.
#[must_use]
pub fn device_damage_rects(scene: &Scene, pixmap: &ts::Pixmap) -> Vec<(u32, u32, u32, u32)> {
    let scale = device_fit_scale(scene, pixmap);
    let (pw, ph) = (pixmap.width(), pixmap.height());
    scene
        .damage
        .rects
        .iter()
        .map(|r| device_pixel_rect(*r, scale, pw, ph))
        .filter(|&(_, _, w, h)| w > 0 && h > 0)
        .collect()
}

/// A logical rect scaled to device pixels, rounded OUTWARD and clamped to the pixmap, so the
/// cleared/clipped region fully covers the node's device footprint (no fractional-scale seam).
fn device_pixel_rect(r: RectF, scale: f32, pw: u32, ph: u32) -> (u32, u32, u32, u32) {
    let left = (r.x * scale).floor().max(0.0) as u32;
    let top = (r.y * scale).floor().max(0.0) as u32;
    let right = (((r.x + r.w) * scale).ceil().max(0.0) as u32).min(pw);
    let bottom = (((r.y + r.h) * scale).ceil().max(0.0) as u32).min(ph);
    (
        left.min(pw),
        top.min(ph),
        right.saturating_sub(left.min(pw)),
        bottom.saturating_sub(top.min(ph)),
    )
}

/// Fill a device-pixel rect with opaque white (the same background `render_scene_to_pixmap`
/// clears to; the root node then repaints the form background over it).
fn clear_device_rect(pixmap: &mut ts::Pixmap, pw: u32, (x, y, w, h): (u32, u32, u32, u32)) {
    let data = pixmap.data_mut();
    for row in y..y + h {
        let base = (row * pw + x) as usize * 4;
        for px in 0..w as usize {
            let i = base + px * 4;
            data[i] = 255;
            data[i + 1] = 255;
            data[i + 2] = 255;
            data[i + 3] = 255;
        }
    }
}

/// Render a scene to a `width`×`height` RGBA8 buffer (row-major, 4 bytes/pixel) without
/// the caller touching `tiny_skia`. A headless convenience for tests/tools that want to
/// inspect pixels (e.g. assert glyph coverage) from a resident scene + a [`FontTable`].
#[must_use]
pub fn render_scene_to_rgba(scene: &Scene, width: u32, height: u32, fonts: &FontTable) -> Vec<u8> {
    let Some(mut pixmap) = ts::Pixmap::new(width, height) else {
        return Vec::new();
    };
    render_scene_to_pixmap(scene, &mut pixmap, fonts);
    pixmap.data().to_vec()
}

/// Render a scene to a PNG file at `path` (a headless convenience for evidence/tools).
///
/// # Errors
/// Returns an error string if the pixmap can't be allocated or the PNG can't be written.
pub fn render_scene_to_png(
    scene: &Scene,
    width: u32,
    height: u32,
    fonts: &FontTable,
    path: &std::path::Path,
) -> Result<(), String> {
    let mut pixmap =
        ts::Pixmap::new(width, height).ok_or_else(|| "non-zero pixmap required".to_string())?;
    render_scene_to_pixmap(scene, &mut pixmap, fonts);
    pixmap
        .save_png(path)
        .map_err(|err| format!("save_png {}: {err}", path.display()))
}

/// A `PrimSink` that paints into a borrowed `tiny_skia::Pixmap`.
pub struct SkiaSink<'a> {
    pixmap: &'a mut ts::Pixmap,
    resolver: &'a dyn TextResolver,
    surface_w: f32,
    surface_h: f32,
    cur: Affine,
    xf_stack: Vec<Affine>,
    /// Current clip in device space (intersection of all active clips).
    clip: RectF,
    clip_stack: Vec<RectF>,
    /// Reused device-space clip mask buffer; see `ensure_mask`. `mask_dirty` forces a
    /// refresh after a clip change.
    mask_store: Option<ts::Mask>,
    /// Device rows/columns `[x0, x1) x [y0, y1)` the last fill may have written.
    mask_region: Option<(u32, u32, u32, u32)>,
    /// Whether `mask_store` currently holds the active clip.
    mask_active: bool,
    mask_dirty: bool,
}

impl<'a> SkiaSink<'a> {
    #[must_use]
    pub fn new(pixmap: &'a mut ts::Pixmap, device: Affine, resolver: &'a dyn TextResolver) -> Self {
        let surface_w = pixmap.width() as f32;
        let surface_h = pixmap.height() as f32;
        Self {
            pixmap,
            resolver,
            surface_w,
            surface_h,
            cur: device,
            xf_stack: Vec::new(),
            clip: RectF::new(0.0, 0.0, surface_w, surface_h),
            clip_stack: Vec::new(),
            mask_store: None,
            mask_region: None,
            mask_active: false,
            mask_dirty: false,
        }
    }

    /// Device scale for scalar quantities (stroke width, edge thickness, glyph px).
    /// The ambient transform is uniform (see `render_scene_to_pixmap`), so `sx == sy`
    /// and this average is exact; the mean is a safe fallback if that ever changes.
    fn scale(&self) -> f32 {
        (self.cur.sx.abs() + self.cur.sy.abs()) * 0.5
    }

    /// Push a clip already expressed in DEVICE space (unlike the `PrimSink::push_clip`
    /// trait method, which maps a logical rect through the current transform). Used by
    /// [`repaint_scene_damage`] to confine a damage pass to an integer-aligned device rect.
    /// Pair with `PrimSink::pop_clip`.
    fn push_device_clip(&mut self, device_rect: RectF) {
        self.clip_stack.push(self.clip);
        self.clip = self.clip.intersect(device_rect);
        self.mask_dirty = true;
    }

    /// True when the active clip is the whole surface (no masking needed).
    fn clip_is_full(&self) -> bool {
        self.clip.x <= 0.0
            && self.clip.y <= 0.0
            && self.clip.x + self.clip.w >= self.surface_w
            && self.clip.y + self.clip.h >= self.surface_h
    }

    /// Refresh the device clip mask if a clip change invalidated it. After this,
    /// `mask_active` says whether `mask_store` is the mask to pass (`false` means the full
    /// surface, no masking).
    ///
    /// The mask buffer is allocated once and reused: a rebuild zeroes only the rows the
    /// previous clip touched and fills the new rect, so the cost follows the clip, not the
    /// surface (a fresh surface-sized mask per clip change made every repaint cost the
    /// same however small the damage).
    ///
    /// An *empty* clip never reaches a real draw: [`PrimSink::draw`] short-circuits the
    /// whole node when `self.clip.is_empty()`, matching `HeadlessSink` (which suppresses
    /// via clip intersection). So an inactive mask unambiguously means "full surface, no
    /// masking" — it is never "empty clip, paint everywhere".
    fn ensure_mask(&mut self) {
        if !self.mask_dirty {
            return;
        }
        self.mask_dirty = false;
        self.mask_active = false;
        if self.clip_is_full() || self.clip.is_empty() {
            return;
        }
        let (w, h) = (self.pixmap.width(), self.pixmap.height());
        if self
            .mask_store
            .as_ref()
            .is_some_and(|m| m.width() != w || m.height() != h)
        {
            self.mask_store = None;
            self.mask_region = None;
        }
        if self.mask_store.is_none() {
            self.mask_store = ts::Mask::new(w, h);
        }
        let Some(mask) = self.mask_store.as_mut() else {
            return;
        };
        // Zero what the previous fill may have touched.
        if let Some((x0, y0, x1, y1)) = self.mask_region.take() {
            let data = mask.data_mut();
            for row in y0..y1 {
                let base = (row * w) as usize;
                data[base + x0 as usize..base + x1 as usize].fill(0);
            }
        }
        let Some(rect) = ts::Rect::from_xywh(self.clip.x, self.clip.y, self.clip.w, self.clip.h)
        else {
            return;
        };
        let mut pb = ts::PathBuilder::new();
        pb.push_rect(rect);
        let Some(path) = pb.finish() else { return };
        mask.fill_path(
            &path,
            ts::FillRule::Winding,
            false,
            ts::Transform::identity(),
        );
        // Anti-aliasing can reach one pixel beyond the rect on each side.
        let x0 = (self.clip.x.floor().max(0.0) as u32)
            .saturating_sub(1)
            .min(w);
        let y0 = (self.clip.y.floor().max(0.0) as u32)
            .saturating_sub(1)
            .min(h);
        let x1 = ((self.clip.x + self.clip.w).ceil().max(0.0) as u32 + 1).min(w);
        let y1 = ((self.clip.y + self.clip.h).ceil().max(0.0) as u32 + 1).min(h);
        self.mask_region = Some((x0, y0, x1, y1));
        self.mask_active = true;
    }

    fn dev_point(&self, x: f32, y: f32) -> (f32, f32) {
        (x * self.cur.sx + self.cur.tx, y * self.cur.sy + self.cur.ty)
    }

    /// A solid `tiny_skia::Paint` for a paint, falling back to a representative solid
    /// for gradients when no usable gradient line exists. `dev_rect` bounds gradients.
    fn build_paint(
        &self,
        paint: &Paint,
        dev_rect: RectF,
        anti_alias: bool,
    ) -> Option<ts::Paint<'a>> {
        let mut p = ts::Paint {
            anti_alias,
            ..ts::Paint::default()
        };
        match paint {
            Paint::Solid(c) => {
                p.set_color(sk_color(*c));
                Some(p)
            }
            Paint::LinearGradient { stops, angle } => {
                if let Some(shader) = linear_gradient(dev_rect, stops, *angle) {
                    p.shader = shader;
                    Some(p)
                } else {
                    let c = stops.first().map(|(_, c)| *c)?;
                    p.set_color(sk_color(c));
                    Some(p)
                }
            }
        }
    }

    fn fill_device_rect(&mut self, dev: RectF, paint: &Paint, anti_alias: bool) {
        // tiny-skia's aliased Rect::round rounds origin and width separately.
        // Shared fractional edges must round once to avoid gaps/overlap between
        // adjacent fills. This also agrees with the text clip's device edges.
        let rectangle = if anti_alias {
            ts::Rect::from_xywh(dev.x, dev.y, dev.w, dev.h)
        } else {
            let (left, top, right, bottom) = (
                dev.x.round(),
                dev.y.round(),
                (dev.x + dev.w).round(),
                (dev.y + dev.h).round(),
            );
            if right <= left || bottom <= top {
                return;
            }
            ts::Rect::from_ltrb(left, top, right, bottom)
        };
        let Some(rect) = rectangle else {
            return;
        };
        let Some(p) = self.build_paint(paint, dev, anti_alias) else {
            return;
        };
        // Fill only the part of the rect inside the active clip's outward-rounded pixel box.
        // The mask is zero outside that box, so the result is identical, but the rasterizer
        // no longer walks (and masks) every pixel of a large rect such as the form
        // background when the clip is a small damage rect.
        let (l, t, r, b) = (
            self.clip.x.floor().max(0.0),
            self.clip.y.floor().max(0.0),
            (self.clip.x + self.clip.w).ceil().min(self.surface_w),
            (self.clip.y + self.clip.h).ceil().min(self.surface_h),
        );
        let Some(rect) = ts::Rect::from_ltrb(
            rect.left().max(l),
            rect.top().max(t),
            rect.right().min(r),
            rect.bottom().min(b),
        ) else {
            return;
        };
        self.ensure_mask();
        let mask = if self.mask_active {
            self.mask_store.as_ref()
        } else {
            None
        };
        self.pixmap
            .fill_rect(rect, &p, ts::Transform::identity(), mask);
    }

    /// Fill a solid device rect (helper for edges/strokes), AA off for crisp pixels.
    fn fill_solid_device(&mut self, dev: RectF, color: Color) {
        self.fill_device_rect(dev, &Paint::Solid(color), false);
    }

    fn fill_and_stroke_path(
        &mut self,
        path: &ts::Path,
        dev_rect: RectF,
        fill: Option<&Paint>,
        stroke: Option<&Stroke>,
    ) {
        self.ensure_mask();
        if let Some(fill) = fill {
            if let Some(p) = self.build_paint(fill, dev_rect, true) {
                let mask = if self.mask_active {
                    self.mask_store.as_ref()
                } else {
                    None
                };
                self.pixmap.fill_path(
                    path,
                    &p,
                    ts::FillRule::Winding,
                    ts::Transform::identity(),
                    mask,
                );
            }
        }
        if let Some(stroke) = stroke {
            if let Some(p) = self.build_paint(&stroke.paint, dev_rect, true) {
                let sk_stroke = ts::Stroke {
                    width: (stroke.width * self.scale()).max(1.0),
                    ..ts::Stroke::default()
                };
                let mask = if self.mask_active {
                    self.mask_store.as_ref()
                } else {
                    None
                };
                self.pixmap
                    .stroke_path(path, &p, &sk_stroke, ts::Transform::identity(), mask);
            }
        }
    }

    fn draw_edge(
        &mut self,
        local: RectF,
        effect: EdgeEffect,
        border: EdgeBorder,
        light: Color,
        shadow: Color,
    ) {
        let dev = self.cur.apply_rect(local);
        let t = self.scale().max(1.0);
        match effect {
            EdgeEffect::Flat => self.edge_pass(dev, border, t, shadow, shadow),
            EdgeEffect::Raised => self.edge_pass(dev, border, t, light, shadow),
            EdgeEffect::Sunken => self.edge_pass(dev, border, t, shadow, light),
            EdgeEffect::Etched => {
                // Outer shadow/light, inner light/shadow (GDI EDGE_ETCHED).
                self.edge_pass(dev, border, t, shadow, light);
                self.edge_pass(inset(dev, t), border, t, light, shadow);
            }
            EdgeEffect::Bump => {
                self.edge_pass(dev, border, t, light, shadow);
                self.edge_pass(inset(dev, t), border, t, shadow, light);
            }
        }
    }

    fn draw_picture(&mut self, image: ImageHandle, target: RectF) -> Option<()> {
        let picture = calcforms_pal::picture::Picture::of(image)?;
        let data = calcforms_pal::picture::pixels(&picture.bytes)?;
        let (w, h) = data.dimensions();
        let mut pm = ts::Pixmap::new(w, h)?;
        for (pixel, rgba) in pm.pixels_mut().iter_mut().zip(data.pixels()) {
            let [r, g, b, a] = rgba.0;
            *pixel = ts::ColorU8::from_rgba(r, g, b, a).premultiply();
        }
        let dst = self.cur.apply_rect(target);
        self.ensure_mask();
        let mask = if self.mask_active {
            self.mask_store.as_ref()
        } else {
            None
        };
        self.pixmap.draw_pixmap(
            0,
            0,
            pm.as_ref(),
            &ts::PixmapPaint::default(),
            ts::Transform::from_row(dst.w / w as f32, 0., 0., dst.h / h as f32, dst.x, dst.y),
            mask,
        );
        Some(())
    }

    fn draw_image_placeholder(&mut self, image: ImageHandle, local_dst: RectF, mode: ImageMode) {
        let dev = self.cur.apply_rect(local_dst);
        let bytes = image.0.to_le_bytes();
        let mode_bias = match mode {
            ImageMode::Stretch => 0x30,
            ImageMode::Clip => 0x60,
            ImageMode::Zoom => 0x78,
            ImageMode::Tile => 0x90,
        };
        let fill = Color::rgba(
            bytes[0].wrapping_add(mode_bias),
            bytes[3].wrapping_add(0x40),
            bytes[5].wrapping_add(0x80),
            0xFF,
        );
        self.fill_device_rect(dev, &Paint::Solid(fill), false);
        if let Some(path) = rect_path(dev) {
            self.fill_and_stroke_path(
                &path,
                dev,
                None,
                Some(&Stroke {
                    paint: Paint::Solid(Color::rgba(0x00, 0x00, 0x00, 0xFF)),
                    width: 1.0,
                }),
            );
        }
    }

    /// Paint one edge frame: `tl` on the top/left edges, `br` on the bottom/right.
    fn edge_pass(&mut self, dev: RectF, border: EdgeBorder, t: f32, tl: Color, br: Color) {
        if dev.w <= 0.0 || dev.h <= 0.0 {
            return;
        }
        if border.top {
            self.fill_solid_device(RectF::new(dev.x, dev.y, dev.w, t), tl);
        }
        if border.left {
            self.fill_solid_device(RectF::new(dev.x, dev.y, t, dev.h), tl);
        }
        if border.bottom {
            self.fill_solid_device(RectF::new(dev.x, dev.y + dev.h - t, dev.w, t), br);
        }
        if border.right {
            self.fill_solid_device(RectF::new(dev.x + dev.w - t, dev.y, t, dev.h), br);
        }
    }

    /// Lay out and composite a single line of text. v1 is single-line: the `wrap`
    /// flag is carried by the contract (and content hash) but multi-line wrapping is
    /// not yet implemented — the demo controls are single-line. Vertical centering and
    /// left/center/right horizontal alignment are honored.
    fn draw_text(
        &mut self,
        run: TextRunId,
        local_rect: RectF,
        align: TextAlign,
        clip: bool,
        paint: &Paint,
        flags: TextFlags,
    ) {
        let Some(text_run) = self.resolver.run(run) else {
            return;
        };
        let Some(font) = self.resolver.font(text_run.key.font) else {
            return;
        };
        let color = match paint {
            Paint::Solid(c) => *c,
            Paint::LinearGradient { stops, .. } => match stops.first() {
                Some((_, c)) => *c,
                None => return,
            },
        };

        // The run is already shaped in logical points; the renderer only places it and
        // scales to device — NO re-measuring/re-shaping at paint (RENDERING_ARCHITECTURE
        // §8/§16). `sx`/`sy` are the ambient uniform device scale.
        let dev_rect = self.cur.apply_rect(local_rect);
        let sx = self.cur.sx.abs();
        let sy = self.cur.sy.abs();
        let size_pt = text_run.key.size_milli_pt as f32 / 1000.0;
        let fitted_size = text_run.key.device_scale_micros.map_or(size_pt, |micros| {
            let context = micros as f32 / 1_000_000.0;
            text_run
                .key
                .device_em_pixels
                .map_or_else(|| (size_pt * context).round().max(1.0), |em| em as f32)
                / context
        });
        let em = em_height(font, fitted_size);
        let scale = PxScale {
            x: (em * sx).max(1.0),
            y: (em * sy).max(1.0),
        };

        // Alignment + baseline from the run's metrics (read, not measured).
        let text_w = text_run.metrics.advance * sx;
        let pen_start = match align {
            TextAlign::Left => dev_rect.x,
            TextAlign::Center => dev_rect.x + (dev_rect.w - text_w) * 0.5,
            TextAlign::Right => dev_rect.x + dev_rect.w - text_w,
        };
        let line_h = (text_run.metrics.ascent + text_run.metrics.descent) * sy;
        let baseline = dev_rect.y + (dev_rect.h - line_h) * 0.5 + text_run.metrics.ascent * sy;

        // Device clip rect for compositing: the active clip, optionally ∩ this rect.
        // Round all four edges to the nearest pixel so the text clip boundary matches
        // the fill/stroke `Mask` (built with anti_alias = false, i.e. pixel-center
        // sampling == the round rule). floor/ceil here would round the clip outward by
        // up to a pixel and let clipped glyphs leak past where a fill is cut.
        let clip_rect = if clip {
            self.clip.intersect(dev_rect)
        } else {
            self.clip
        };
        let (cl, ct, cr, cb) = (
            clip_rect.x.round() as i32,
            clip_rect.y.round() as i32,
            (clip_rect.x + clip_rect.w).round() as i32,
            (clip_rect.y + clip_rect.h).round() as i32,
        );

        let stride = self.pixmap.width() as i32;
        let surf_w = self.pixmap.width() as i32;
        let surf_h = self.pixmap.height() as i32;
        let data = self.pixmap.data_mut();

        // A run that DirectWrite cannot draw, such as one far larger than the surface, goes to
        // the outline rasterizer.
        #[cfg(windows)]
        let native = text_run.key.device_scale_micros.and_then(|_| {
            crate::text::gdi_glyph_mask(font, text_run, fitted_size * sy, sx, (pen_start, baseline))
                .ok()
        });
        #[cfg(windows)]
        if let Some(mask) = &native {
            for (index, coverage) in mask.pixels.iter().enumerate() {
                if *coverage != 0 {
                    let px = mask.left + (index % mask.width) as i32;
                    let py = mask.top + (index / mask.width) as i32;
                    blend_pixel(
                        data,
                        stride,
                        surf_w,
                        surf_h,
                        px,
                        py,
                        color,
                        f32::from(*coverage) / 255.0,
                        cl,
                        ct,
                        cr,
                        cb,
                    );
                }
            }
        }
        #[cfg(not(windows))]
        let use_outline = true;
        #[cfg(windows)]
        let use_outline = native.is_none();
        // Device-independent runs retain the portable outline rasterizer.
        for g in text_run.glyphs.iter().filter(|_| use_outline) {
            let gx = pen_start + g.x * sx;
            let gy = baseline + g.y * sy;
            let glyph = GlyphId(g.glyph_id).with_scale_and_position(scale, ab_point(gx, gy));
            if let Some(outline) = font.outline_glyph(glyph) {
                let bb = outline.px_bounds();
                // A letter far larger than any surface would take that much memory to draw.
                if bb.width() * bb.height() > 16_777_216.0 {
                    continue;
                }
                let ox = bb.min.x;
                let oy = bb.min.y;
                outline.draw(|px_off, py_off, cov| {
                    let px = (ox as i32).saturating_add(px_off as i32);
                    let py = (oy as i32).saturating_add(py_off as i32);
                    blend_pixel(
                        data, stride, surf_w, surf_h, px, py, color, cov, cl, ct, cr, cb,
                    );
                });
            }
        }

        // Accelerator underline: span the accelerator glyph's cell. Right edge from
        // `caret.stops[ai+1]` (the pen position *after* the glyph's advance but before
        // the kern to the next glyph) so the cell is exactly one advance wide — matching
        // the cell, not including trailing kerning. `stops` has one more entry than
        // `glyphs`, so `ai+1` always exists for a valid accelerator index.
        let accel_underline = if flags.underline_accelerator {
            text_run.accelerator.and_then(|ai| {
                text_run.glyphs.get(ai).map(|g| {
                    let x0 = pen_start + g.x * sx;
                    let cell_end = text_run
                        .caret
                        .stops
                        .get(ai + 1)
                        .copied()
                        .unwrap_or(text_run.metrics.advance);
                    (x0, pen_start + cell_end * sx)
                })
            })
        } else {
            None
        };
        if let Some((x0, x1)) = accel_underline {
            let uy = (baseline + 1.0).round() as i32;
            for px in (x0.round() as i32).max(cl).max(0)..(x1.round() as i32).min(cr).min(surf_w) {
                blend_pixel(
                    data, stride, surf_w, surf_h, px, uy, color, 1.0, cl, ct, cr, cb,
                );
            }
        }
    }
}

impl PrimSink for SkiaSink<'_> {
    fn push_transform(&mut self, t: Affine) {
        self.xf_stack.push(self.cur);
        self.cur = self.cur.compose(t);
    }

    fn pop_transform(&mut self) {
        if let Some(prev) = self.xf_stack.pop() {
            self.cur = prev;
        }
    }

    fn push_clip(&mut self, rect: RectF) {
        self.clip_stack.push(self.clip);
        self.clip = self.clip.intersect(self.cur.apply_rect(rect));
        self.mask_dirty = true;
    }

    fn pop_clip(&mut self) {
        if let Some(prev) = self.clip_stack.pop() {
            self.clip = prev;
            self.mask_dirty = true;
        }
    }

    fn draw(&mut self, prim: &Prim) {
        // An empty active clip suppresses the whole node — nothing it paints can be
        // visible. This matches `HeadlessSink` (which draws nothing once the clip
        // intersection is empty) and covers every primitive uniformly, so fills/paths/
        // edges cannot leak across the surface on a degenerate/non-overlapping clip.
        if self.clip.is_empty() {
            return;
        }
        match prim {
            Prim::FillRect { rect, paint } => {
                let dev = self.cur.apply_rect(*rect);
                self.fill_device_rect(dev, paint, false);
            }
            Prim::StrokeRect { rect, stroke } => {
                let dev = self.cur.apply_rect(*rect);
                if let Some(r) = ts::Rect::from_xywh(dev.x, dev.y, dev.w, dev.h) {
                    let mut pb = ts::PathBuilder::new();
                    pb.push_rect(r);
                    if let Some(path) = pb.finish() {
                        self.fill_and_stroke_path(&path, dev, None, Some(stroke));
                    }
                }
            }
            Prim::RoundRect {
                rect,
                radius,
                fill,
                stroke,
            } => {
                let dev = self.cur.apply_rect(*rect);
                if let Some(path) = round_rect_path(dev, *radius * self.scale()) {
                    self.fill_and_stroke_path(&path, dev, fill.as_ref(), stroke.as_ref());
                }
            }
            Prim::Ellipse { rect, fill, stroke } => {
                let dev = self.cur.apply_rect(*rect);
                if let Some(path) = ellipse_path(dev) {
                    self.fill_and_stroke_path(&path, dev, fill.as_ref(), stroke.as_ref());
                }
            }
            Prim::Line { a, b, stroke } => {
                let (ax, ay) = self.dev_point(a.x, a.y);
                let (bx, by) = self.dev_point(b.x, b.y);
                let mut pb = ts::PathBuilder::new();
                pb.move_to(ax, ay);
                pb.line_to(bx, by);
                if let Some(path) = pb.finish() {
                    let bounds =
                        RectF::new(ax.min(bx), ay.min(by), (ax - bx).abs(), (ay - by).abs());
                    self.fill_and_stroke_path(&path, bounds, None, Some(stroke));
                }
            }
            Prim::Polygon { pts, fill, stroke } => {
                if pts.len() < 2 {
                    return;
                }
                let mut pb = ts::PathBuilder::new();
                let (mut minx, mut miny, mut maxx, mut maxy) =
                    (f32::MAX, f32::MAX, f32::MIN, f32::MIN);
                for (i, p) in pts.iter().enumerate() {
                    let (x, y) = self.dev_point(p.x, p.y);
                    minx = minx.min(x);
                    miny = miny.min(y);
                    maxx = maxx.max(x);
                    maxy = maxy.max(y);
                    if i == 0 {
                        pb.move_to(x, y);
                    } else {
                        pb.line_to(x, y);
                    }
                }
                pb.close();
                if let Some(path) = pb.finish() {
                    let bounds = RectF::new(minx, miny, maxx - minx, maxy - miny);
                    self.fill_and_stroke_path(&path, bounds, fill.as_ref(), stroke.as_ref());
                }
            }
            Prim::Gradient { rect, stops, angle } => {
                let dev = self.cur.apply_rect(*rect);
                self.fill_device_rect(
                    dev,
                    &Paint::LinearGradient {
                        stops: stops.clone(),
                        angle: *angle,
                    },
                    false,
                );
            }
            Prim::DrawText {
                run,
                rect,
                align,
                wrap: _,
                clip,
                paint,
                flags,
            } => {
                self.draw_text(*run, *rect, *align, *clip, paint, *flags);
            }
            Prim::DrawEdge {
                rect,
                effect,
                border,
                light,
                shadow,
            } => {
                self.draw_edge(*rect, *effect, *border, *light, *shadow);
            }
            Prim::DrawImage {
                image, dst, mode, ..
            } => {
                if self.draw_picture(*image, *dst).is_none() {
                    self.draw_image_placeholder(*image, *dst, *mode)
                }
            }
        }
    }
}

fn sk_color(c: Color) -> ts::Color {
    ts::Color::from_rgba8(c.red, c.green, c.blue, c.alpha)
}

fn inset(r: RectF, by: f32) -> RectF {
    RectF::new(
        r.x + by,
        r.y + by,
        (r.w - 2.0 * by).max(0.0),
        (r.h - 2.0 * by).max(0.0),
    )
}

fn linear_gradient(
    dev_rect: RectF,
    stops: &[(f32, Color)],
    angle: f32,
) -> Option<ts::Shader<'static>> {
    if stops.len() < 2 || dev_rect.is_empty() {
        return None;
    }
    let cx = dev_rect.x + dev_rect.w * 0.5;
    let cy = dev_rect.y + dev_rect.h * 0.5;
    let (dx, dy) = (angle.cos(), angle.sin());
    let half = (dev_rect.w.abs() * dx.abs() + dev_rect.h.abs() * dy.abs()) * 0.5;
    let start = ts::Point::from_xy(cx - dx * half, cy - dy * half);
    let end = ts::Point::from_xy(cx + dx * half, cy + dy * half);
    let sk_stops: Vec<ts::GradientStop> = stops
        .iter()
        .map(|(pos, c)| ts::GradientStop::new(*pos, sk_color(*c)))
        .collect();
    ts::LinearGradient::new(
        start,
        end,
        sk_stops,
        ts::SpreadMode::Pad,
        ts::Transform::identity(),
    )
}

fn round_rect_path(r: RectF, radius: f32) -> Option<ts::Path> {
    if r.w <= 0.0 || r.h <= 0.0 {
        return None;
    }
    let rad = radius.clamp(0.0, r.w.min(r.h) * 0.5);
    if rad <= 0.0 {
        let rect = ts::Rect::from_xywh(r.x, r.y, r.w, r.h)?;
        let mut pb = ts::PathBuilder::new();
        pb.push_rect(rect);
        return pb.finish();
    }
    let (x, y, w, h) = (r.x, r.y, r.w, r.h);
    let mut pb = ts::PathBuilder::new();
    pb.move_to(x + rad, y);
    pb.line_to(x + w - rad, y);
    pb.quad_to(x + w, y, x + w, y + rad);
    pb.line_to(x + w, y + h - rad);
    pb.quad_to(x + w, y + h, x + w - rad, y + h);
    pb.line_to(x + rad, y + h);
    pb.quad_to(x, y + h, x, y + h - rad);
    pb.line_to(x, y + rad);
    pb.quad_to(x, y, x + rad, y);
    pb.close();
    pb.finish()
}

fn rect_path(r: RectF) -> Option<ts::Path> {
    let mut pb = ts::PathBuilder::new();
    let rect = ts::Rect::from_xywh(r.x, r.y, r.w, r.h)?;
    pb.push_rect(rect);
    pb.finish()
}

fn ellipse_path(r: RectF) -> Option<ts::Path> {
    if r.w <= 0.0 || r.h <= 0.0 {
        return None;
    }
    let (rx, ry) = (r.w * 0.5, r.h * 0.5);
    let (cx, cy) = (r.x + rx, r.y + ry);
    let (kx, ky) = (rx * KAPPA, ry * KAPPA);
    let mut pb = ts::PathBuilder::new();
    pb.move_to(cx + rx, cy);
    pb.cubic_to(cx + rx, cy + ky, cx + kx, cy + ry, cx, cy + ry);
    pb.cubic_to(cx - kx, cy + ry, cx - rx, cy + ky, cx - rx, cy);
    pb.cubic_to(cx - rx, cy - ky, cx - kx, cy - ry, cx, cy - ry);
    pb.cubic_to(cx + kx, cy - ry, cx + rx, cy - ky, cx + rx, cy);
    pb.close();
    pb.finish()
}

/// Blend a straight-alpha color over an opaque device pixel at `cov` coverage,
/// inside both the surface and the integer device clip box. Output alpha stays 255
/// (the window is opaque), so premultiplied == straight and the store is exact.
#[allow(clippy::too_many_arguments)]
fn blend_pixel(
    data: &mut [u8],
    stride: i32,
    surf_w: i32,
    surf_h: i32,
    x: i32,
    y: i32,
    color: Color,
    cov: f32,
    cl: i32,
    ct: i32,
    cr: i32,
    cb: i32,
) {
    if x < 0 || y < 0 || x >= surf_w || y >= surf_h {
        return;
    }
    if x < cl || x >= cr || y < ct || y >= cb {
        return;
    }
    let a = (cov * (color.alpha as f32 / 255.0)).clamp(0.0, 1.0);
    if a <= 0.0 {
        return;
    }
    let off = ((y * stride + x) * 4) as usize;
    data[off] = lerp_u8(data[off], color.red, a);
    data[off + 1] = lerp_u8(data[off + 1], color.green, a);
    data[off + 2] = lerp_u8(data[off + 2], color.blue, a);
    data[off + 3] = 255;
}

fn lerp_u8(dst: u8, src: u8, a: f32) -> u8 {
    (src as f32 * a + dst as f32 * (1.0 - a))
        .round()
        .clamp(0.0, 255.0) as u8
}

#[cfg(test)]
mod tests {
    use super::*;
    use ab_glyph::FontArc;
    use calcforms_pal::scene::{
        render_full, FontId, HeadlessSink, NodeEdit, NodeId, Paint, PointF, RectF, Scene,
        SceneNode, ScenePatch, TextKey, TextRun, TextShaper, SCENE_PATCH_VERSION,
    };
    use calcforms_pal::{DpiScale, SurfaceSize};

    use crate::text::{AbGlyphShaper, FontTable};

    fn dpi() -> DpiScale {
        DpiScale::new(96.0, 96.0)
    }

    /// Shape `caption` at 24pt into a [`TextRun`] + the [`FontTable`] it resolves
    /// against — the test analog of the boundary's MeasureText + font registration.
    fn shaped(font: &FontArc, caption: &str) -> (TextRun, FontTable) {
        let shaper = AbGlyphShaper::new(FontId(1), font.clone());
        let key = TextKey {
            font: FontId(1),
            size_milli_pt: 24_000,
            wrap_width_milli_pt: None,
            device_scale_micros: None,
            device_em_pixels: None,
            accelerator_index: None,
        };
        let mut fonts = FontTable::new();
        fonts.add(FontId(1), font.clone());
        (shaper.shape(&key, caption), fonts)
    }

    /// Dependency-free FNV-1a (calcforms-pal's is pub(crate)); for golden hashing.
    fn fnv1a64(bytes: &[u8]) -> u64 {
        bytes.iter().fold(0xcbf2_9ce4_8422_2325_u64, |h, b| {
            (h ^ u64::from(*b)).wrapping_mul(0x0000_0100_0000_01b3)
        })
    }

    fn pixel(pixmap: &ts::Pixmap, x: u32, y: u32) -> [u8; 4] {
        let stride = pixmap.width() as usize;
        let off = ((y as usize * stride) + x as usize) * 4;
        let d = pixmap.data();
        [d[off], d[off + 1], d[off + 2], d[off + 3]]
    }

    /// A scene whose root fills the surface blue and paints a red rect in the middle.
    fn two_rect_scene() -> Scene {
        let mut scene = Scene::new(SurfaceSize::new(20, 20), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 20.0, 20.0);
        root.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 20.0, 20.0),
                paint: Paint::Solid(Color::rgba(0, 0, 0xFF, 0xFF)),
            },
            Prim::FillRect {
                rect: RectF::new(5.0, 5.0, 10.0, 10.0),
                paint: Paint::Solid(Color::rgba(0xFF, 0, 0, 0xFF)),
            },
        ];
        scene.nodes.push(root);
        scene.recompute_frame_hash();
        scene
    }

    /// oxforms-rq5.3 invariant (b) at the backend: an INCREMENTAL repaint (retained pixmap +
    /// repaint only the damage) is pixel-identical to a FULL repaint of the same scene — for a
    /// single change AND for two disjoint changes (the per-rect clip must not let the root's
    /// full-surface background fill erase an undamaged control between/around the damage).
    #[test]
    fn incremental_damage_repaint_is_pixel_identical_to_full_repaint() {
        let fonts = FontTable::new(); // no text in this scene
        let surf = SurfaceSize::new(40, 40);
        let bg = Color::rgba(0xF0, 0xF0, 0xF0, 0xFF);
        let red = Color::rgba(0xFF, 0, 0, 0xFF);
        let blue = Color::rgba(0, 0, 0xFF, 0xFF);
        let green = Color::rgba(0, 0x80, 0, 0xFF);

        let root = || {
            let mut r = SceneNode::new(NodeId(0));
            r.bounds = RectF::new(0.0, 0.0, 40.0, 40.0);
            r.children = vec![NodeId(1), NodeId(2)];
            r.prims = vec![Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 40.0, 40.0),
                paint: Paint::Solid(bg),
            }];
            r
        };
        // Two disjoint controls with a background gap between them.
        let ctl = |id: u64, y: f32, color: Color| {
            let mut n = SceneNode::new(NodeId(id));
            n.parent = Some(NodeId(0));
            n.bounds = RectF::new(6.0, y, 12.0, 8.0);
            n.prims = vec![Prim::FillRect {
                rect: RectF::new(6.0, y, 12.0, 8.0),
                paint: Paint::Solid(color),
            }];
            n
        };
        let patch = |base: u64, edits: Vec<NodeEdit>| ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: base,
            surface: surf,
            dpi: dpi(),
            edits,
        };

        let mut scene = Scene::new(surf, dpi(), NodeId(0));
        scene
            .apply_patch(&patch(
                scene.frame_hash,
                vec![
                    NodeEdit::Upsert(root()),
                    NodeEdit::Upsert(ctl(1, 6.0, red)),
                    NodeEdit::Upsert(ctl(2, 26.0, blue)),
                ],
            ))
            .expect("initial full patch");
        let mut retained = ts::Pixmap::new(40, 40).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut retained, &fonts);

        let assert_incremental_matches_full = |scene: &Scene, retained: &ts::Pixmap| {
            assert!(
                !scene.damage.rects.is_empty(),
                "the change must have produced damage"
            );
            let mut incremental = retained.clone();
            repaint_scene_damage(scene, &mut incremental, &fonts);
            let mut full = ts::Pixmap::new(40, 40).expect("pixmap");
            render_scene_to_pixmap(scene, &mut full, &fonts);
            assert_eq!(
                incremental.data(),
                full.data(),
                "incremental damage repaint must equal a full repaint (invariant b)"
            );
        };

        // (1) Single change: control A red -> green (one damage rect; B + gap must survive).
        scene
            .apply_patch(&patch(
                scene.frame_hash,
                vec![NodeEdit::Upsert(ctl(1, 6.0, green))],
            ))
            .expect("single-change patch");
        assert_incremental_matches_full(&scene, &retained);

        // (2) Two disjoint changes in one frame: A green->red and B blue->green (two damage
        // rects with a background gap between — the per-rect clip must preserve the gap).
        render_scene_to_pixmap(&scene, &mut retained, &fonts); // refresh the "prior frame"
        scene
            .apply_patch(&patch(
                scene.frame_hash,
                vec![
                    NodeEdit::Upsert(ctl(1, 6.0, red)),
                    NodeEdit::Upsert(ctl(2, 26.0, green)),
                ],
            ))
            .expect("two-change patch");
        assert_incremental_matches_full(&scene, &retained);
    }

    /// oxforms-rq5.3: the same invariant (b) at a FRACTIONAL device scale (pixmap dims a
    /// non-integer multiple of the surface) with a TRANSLUCENT control — exercises the
    /// integer-outward clear/clip rounding (no sub-pixel seam) and alpha compositing over the
    /// retained background, neither of which the 1:1 opaque test above reaches.
    #[test]
    fn incremental_repaint_matches_full_at_fractional_scale_with_alpha() {
        let fonts = FontTable::new();
        let surf = SurfaceSize::new(40, 40);
        let bg = Color::rgba(0xF0, 0xF0, 0xF0, 0xFF);

        let root = || {
            let mut r = SceneNode::new(NodeId(0));
            r.bounds = RectF::new(0.0, 0.0, 40.0, 40.0);
            r.children = vec![NodeId(1)];
            r.prims = vec![Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 40.0, 40.0),
                paint: Paint::Solid(bg),
            }];
            r
        };
        // Odd coordinates so x*scale / y*scale land off integer pixel boundaries.
        let ctl = |alpha: u8| {
            let mut n = SceneNode::new(NodeId(1));
            n.parent = Some(NodeId(0));
            n.bounds = RectF::new(7.0, 9.0, 15.0, 11.0);
            n.prims = vec![Prim::FillRect {
                rect: RectF::new(7.0, 9.0, 15.0, 11.0),
                paint: Paint::Solid(Color::rgba(0x20, 0x60, 0xC0, alpha)),
            }];
            n
        };
        let patch = |base: u64, edits: Vec<NodeEdit>| ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: base,
            surface: surf,
            dpi: dpi(),
            edits,
        };

        let mut scene = Scene::new(surf, dpi(), NodeId(0));
        scene
            .apply_patch(&patch(
                scene.frame_hash,
                vec![NodeEdit::Upsert(root()), NodeEdit::Upsert(ctl(0x80))],
            ))
            .expect("initial full patch");

        // 57/40 = 1.425: a non-integer device scale.
        let (pw, ph) = (57u32, 57u32);
        let mut retained = ts::Pixmap::new(pw, ph).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut retained, &fonts);

        // Change the translucent control's alpha -> damage = its bounds.
        scene
            .apply_patch(&patch(scene.frame_hash, vec![NodeEdit::Upsert(ctl(0xC0))]))
            .expect("alpha-change patch");
        assert!(!scene.damage.rects.is_empty(), "the change produced damage");

        let mut incremental = retained.clone();
        repaint_scene_damage(&scene, &mut incremental, &fonts);
        let mut full = ts::Pixmap::new(pw, ph).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut full, &fonts);
        assert_eq!(
            incremental.data(),
            full.data(),
            "incremental == full at a fractional scale with a translucent control (invariant b)"
        );
    }

    #[test]
    fn fills_paint_in_device_space_at_unit_scale() {
        let scene = two_rect_scene();
        let mut pixmap = ts::Pixmap::new(20, 20).expect("pixmap");
        let reg = FontTable::new();
        render_scene_to_pixmap(&scene, &mut pixmap, &reg);

        // Corner is the blue background; center is the red rect.
        assert_eq!(pixel(&pixmap, 0, 0), [0, 0, 0xFF, 0xFF]);
        assert_eq!(pixel(&pixmap, 10, 10), [0xFF, 0, 0, 0xFF]);
        // Just outside the red rect (x=4) is still blue.
        assert_eq!(pixel(&pixmap, 4, 10), [0, 0, 0xFF, 0xFF]);
    }

    #[test]
    fn aliased_fills_round_shared_device_edges_and_skip_collapsed_rectangles() {
        let blue = Color::rgba(0, 0, 255, 255);
        let red = Color::rgba(255, 0, 0, 255);
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 10.0, 10.0);
        root.prims = vec![
            Prim::FillRect {
                rect: root.bounds,
                paint: Paint::Solid(blue),
            },
            Prim::FillRect {
                rect: RectF::new(1.25, 1.25, 1.5, 1.5),
                paint: Paint::Solid(red),
            },
            Prim::FillRect {
                rect: RectF::new(7.05, 1.0, 0.1, 2.0),
                paint: Paint::Solid(red),
            },
        ];
        let mut scene = Scene::new(SurfaceSize::new(10, 10), dpi(), NodeId(0));
        scene
            .apply_patch(&ScenePatch {
                version: SCENE_PATCH_VERSION,
                base_hash: scene.frame_hash,
                surface: scene.surface,
                dpi: scene.dpi,
                edits: vec![NodeEdit::Upsert(root)],
            })
            .unwrap();
        let mut pixmap = ts::Pixmap::new(20, 20).unwrap();
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());
        assert_eq!(pixel(&pixmap, 2, 3), [0, 0, 255, 255]);
        assert_eq!(pixel(&pixmap, 3, 3), [255, 0, 0, 255]);
        assert_eq!(pixel(&pixmap, 5, 5), [255, 0, 0, 255]);
        assert_eq!(pixel(&pixmap, 6, 5), [0, 0, 255, 255]);
        assert_eq!(pixel(&pixmap, 14, 3), [0, 0, 255, 255]);
    }

    #[test]
    fn ambient_device_scale_maps_logical_to_physical() {
        // 20x20 logical scene into a 40x40 pixmap: the red rect [5,15) scales to
        // [10,30), so device pixel (20,20) is red and (8,8) is background.
        let scene = two_rect_scene();
        let mut pixmap = ts::Pixmap::new(40, 40).expect("pixmap");
        let reg = FontTable::new();
        render_scene_to_pixmap(&scene, &mut pixmap, &reg);
        assert_eq!(pixel(&pixmap, 20, 20), [0xFF, 0, 0, 0xFF]);
        assert_eq!(pixel(&pixmap, 8, 8), [0, 0, 0xFF, 0xFF]);
    }

    #[test]
    fn raised_edge_paints_light_top_left_and_shadow_bottom_right() {
        let mut scene = Scene::new(SurfaceSize::new(10, 10), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 10.0, 10.0);
        root.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 10.0, 10.0),
                paint: Paint::Solid(Color::rgba(0xC0, 0xC0, 0xC0, 0xFF)),
            },
            Prim::DrawEdge {
                rect: RectF::new(0.0, 0.0, 10.0, 10.0),
                effect: EdgeEffect::Raised,
                border: EdgeBorder::ALL,
                light: Color::rgba(0xFF, 0xFF, 0xFF, 0xFF),
                shadow: Color::rgba(0x40, 0x40, 0x40, 0xFF),
            },
        ];
        scene.nodes.push(root);
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(10, 10).expect("pixmap");
        let reg = FontTable::new();
        render_scene_to_pixmap(&scene, &mut pixmap, &reg);

        assert_eq!(
            pixel(&pixmap, 0, 0),
            [0xFF, 0xFF, 0xFF, 0xFF],
            "top-left light"
        );
        assert_eq!(
            pixel(&pixmap, 9, 9),
            [0x40, 0x40, 0x40, 0xFF],
            "bottom-right shadow"
        );
    }

    #[test]
    fn clip_confines_a_fill_to_the_clip_rect() {
        // Root clips to the left half; a full-surface red fill must not cross x>=10.
        let mut scene = Scene::new(SurfaceSize::new(20, 20), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 20.0, 20.0);
        root.clip = Some(RectF::new(0.0, 0.0, 10.0, 20.0));
        root.prims = vec![Prim::FillRect {
            rect: RectF::new(0.0, 0.0, 20.0, 20.0),
            paint: Paint::Solid(Color::rgba(0xFF, 0, 0, 0xFF)),
        }];
        scene.nodes.push(root);
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(20, 20).expect("pixmap");
        let reg = FontTable::new();
        render_scene_to_pixmap(&scene, &mut pixmap, &reg);

        assert_eq!(
            pixel(&pixmap, 2, 10),
            [0xFF, 0, 0, 0xFF],
            "inside clip is red"
        );
        assert_eq!(
            pixel(&pixmap, 15, 10),
            [0xFF, 0xFF, 0xFF, 0xFF],
            "outside clip stays base"
        );
    }

    #[test]
    fn text_draws_glyph_coverage_when_a_font_is_available() {
        // On Windows the UI font must load (honest skip only off-Windows).
        let Some(font) = crate::text::host_font_or_skip() else {
            return;
        };
        let (run, fonts) = shaped(&font, "OK");
        let run_id = run.id;

        let mut scene = Scene::new(SurfaceSize::new(80, 40), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 80.0, 40.0);
        root.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 80.0, 40.0),
                paint: Paint::Solid(Color::rgba(0xFF, 0xFF, 0xFF, 0xFF)),
            },
            Prim::DrawText {
                run: run_id,
                rect: RectF::new(0.0, 0.0, 80.0, 40.0),
                align: TextAlign::Center,
                wrap: false,
                clip: true,
                paint: Paint::Solid(Color::rgba(0, 0, 0, 0xFF)),
                flags: TextFlags::default(),
            },
        ];
        scene.nodes.push(root);
        scene.upsert_text_run(run);
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(80, 40).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &fonts);

        // At least some near-black pixels exist (glyphs actually rasterized).
        let dark = dark_pixels(&pixmap);
        assert!(dark > 0, "expected rasterized glyph coverage, found none");
    }

    #[test]
    fn repaint_reuses_the_resident_run_without_re_shaping() {
        // The §16 invariant: a Repaint reads the resident shaped run and never re-shapes.
        // Rendering the SAME scene twice is byte-identical, and the run's glyphs are
        // consumed as-is — proven here by mutating a glyph position and seeing the output
        // move (i.e. the renderer trusts the stored positions, it does not recompute them).
        let Some(font) = crate::text::host_font_or_skip() else {
            return;
        };
        let (mut run, fonts) = shaped(&font, "OK");
        let run_id = run.id;
        let scene_with = |run: TextRun| {
            let mut scene = Scene::new(SurfaceSize::new(80, 40), dpi(), NodeId(0));
            let mut root = SceneNode::new(NodeId(0));
            root.bounds = RectF::new(0.0, 0.0, 80.0, 40.0);
            root.prims = vec![Prim::DrawText {
                run: run_id,
                rect: RectF::new(0.0, 0.0, 80.0, 40.0),
                align: TextAlign::Left,
                wrap: false,
                clip: false,
                paint: Paint::Solid(Color::rgba(0, 0, 0, 0xFF)),
                flags: TextFlags::default(),
            }];
            scene.nodes.push(root);
            scene.upsert_text_run(run);
            scene.recompute_frame_hash();
            scene
        };
        let render = |scene: &Scene| {
            let mut pixmap = ts::Pixmap::new(80, 40).expect("pixmap");
            render_scene_to_pixmap(scene, &mut pixmap, &fonts);
            pixmap.data().to_vec()
        };
        let base = render(&scene_with(run.clone()));
        // Same run → identical pixels (deterministic, no per-paint shaping state).
        assert_eq!(
            base,
            render(&scene_with(run.clone())),
            "repaint is deterministic"
        );
        // Shift every stored glyph right by 10pt; the output must change, proving the
        // renderer blits the stored positions rather than re-deriving them from the text.
        for g in &mut run.glyphs {
            g.x += 10.0;
        }
        assert_ne!(
            base,
            render(&scene_with(run)),
            "the renderer consumes the run's stored glyph positions"
        );
    }

    fn dark_pixels(pixmap: &ts::Pixmap) -> usize {
        pixmap
            .data()
            .as_chunks::<4>()
            .0
            .iter()
            .filter(|p| p[0] < 0x40 && p[1] < 0x40 && p[2] < 0x40 && p[3] == 0xFF)
            .count()
    }

    /// A single-node scene exercising every geometry primitive + all five edge
    /// effects (no text, so it is host-independent and deterministic).
    fn geometry_showcase_scene() -> Scene {
        let mut scene = Scene::new(SurfaceSize::new(64, 48), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 64.0, 48.0);
        let black = Stroke {
            paint: Paint::Solid(Color::rgba(0, 0, 0, 0xFF)),
            width: 1.0,
        };
        root.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 64.0, 48.0),
                paint: Paint::Solid(Color::rgba(0xC0, 0xC0, 0xC0, 0xFF)),
            },
            Prim::StrokeRect {
                rect: RectF::new(2.0, 2.0, 18.0, 10.0),
                stroke: black.clone(),
            },
            Prim::RoundRect {
                rect: RectF::new(24.0, 2.0, 18.0, 10.0),
                radius: 4.0,
                fill: Some(Paint::Solid(Color::rgba(0x20, 0x40, 0xC0, 0xFF))),
                stroke: Some(black.clone()),
            },
            Prim::Ellipse {
                rect: RectF::new(46.0, 2.0, 16.0, 10.0),
                fill: Some(Paint::Solid(Color::rgba(0x20, 0xA0, 0x20, 0xFF))),
                stroke: None,
            },
            Prim::Line {
                a: PointF::new(2.0, 16.0),
                b: PointF::new(62.0, 16.0),
                stroke: Stroke {
                    paint: Paint::Solid(Color::rgba(0xC0, 0x20, 0x20, 0xFF)),
                    width: 1.0,
                },
            },
            Prim::Polygon {
                pts: vec![
                    PointF::new(4.0, 30.0),
                    PointF::new(12.0, 20.0),
                    PointF::new(20.0, 30.0),
                ],
                fill: Some(Paint::Solid(Color::rgba(0xC0, 0x20, 0xC0, 0xFF))),
                stroke: None,
            },
            Prim::Gradient {
                rect: RectF::new(26.0, 20.0, 16.0, 12.0),
                stops: vec![
                    (0.0, Color::rgba(0, 0, 0, 0xFF)),
                    (1.0, Color::rgba(0xFF, 0xFF, 0xFF, 0xFF)),
                ],
                angle: 0.0,
            },
            edge_prim(RectF::new(2.0, 34.0, 12.0, 10.0), EdgeEffect::Raised),
            edge_prim(RectF::new(16.0, 34.0, 12.0, 10.0), EdgeEffect::Sunken),
            edge_prim(RectF::new(30.0, 34.0, 12.0, 10.0), EdgeEffect::Etched),
            edge_prim(RectF::new(44.0, 34.0, 12.0, 10.0), EdgeEffect::Bump),
            edge_prim(RectF::new(2.0, 44.0, 20.0, 3.0), EdgeEffect::Flat),
        ];
        scene.nodes.push(root);
        scene.recompute_frame_hash();
        scene
    }

    fn edge_prim(rect: RectF, effect: EdgeEffect) -> Prim {
        Prim::DrawEdge {
            rect,
            effect,
            border: EdgeBorder::ALL,
            light: Color::rgba(0xFF, 0xFF, 0xFF, 0xFF),
            shadow: Color::rgba(0x40, 0x40, 0x40, 0xFF),
        }
    }

    #[test]
    fn geometry_showcase_has_a_stable_golden_hash() {
        // Whole-frame golden for the deterministic geometry path: a shift,
        // recolor, or drop of any primitive across the surface changes this hash even
        // if the handful of spot-checked pixels in other tests stay put.
        let scene = geometry_showcase_scene();
        let mut pixmap = ts::Pixmap::new(64, 48).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());

        // Each colored primitive actually painted its color (so the hash is not merely
        // pinning an all-background frame): RoundRect blue, Ellipse green, Polygon
        // magenta, Line red.
        let count = |pred: fn(&[u8]) -> bool| {
            pixmap
                .data()
                .as_chunks::<4>()
                .0
                .iter()
                .filter(|p| pred(*p))
                .count()
        };
        assert!(
            count(|p| p[2] > 0xA0 && p[0] < 0x60) > 0,
            "round-rect blue fill present"
        );
        assert!(
            count(|p| p[1] > 0x80 && p[0] < 0x60 && p[2] < 0x60) > 0,
            "ellipse green fill present"
        );
        assert!(
            count(|p| p[0] > 0xA0 && p[2] > 0xA0 && p[1] < 0x60) > 0,
            "polygon magenta fill present"
        );
        // The 1px line is anti-aliased over the gray background, so detect its reddish
        // tint (g and b pulled below the gray) rather than full saturation.
        assert!(
            count(|p| p[0] > 0xA0 && p[1] < 0xA0 && p[2] < 0xA0) > 0,
            "line red present"
        );

        let hash = fnv1a64(pixmap.data());
        assert_eq!(
            hash, 0x612a_1114_73b1_1ab3,
            "geometry golden changed (got {hash:#018x}); update only after a deliberate render change"
        );
    }

    #[test]
    fn draw_image_placeholder_is_visible_until_decode_lands() {
        let mut scene = Scene::new(SurfaceSize::new(32, 24), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 32.0, 24.0);
        root.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 32.0, 24.0),
                paint: Paint::Solid(Color::rgba(0xFF, 0xFF, 0xFF, 0xFF)),
            },
            Prim::DrawImage {
                image: ImageHandle(42),
                src: RectF::new(0.0, 0.0, 16.0, 16.0),
                dst: RectF::new(8.0, 6.0, 16.0, 12.0),
                mode: ImageMode::Stretch,
            },
        ];
        scene.nodes.push(root);
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(32, 24).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());

        assert_ne!(
            pixel(&pixmap, 16, 12),
            [0xFF, 0xFF, 0xFF, 0xFF],
            "DrawImage must not be silently dropped by the visible renderer"
        );
    }

    #[test]
    fn skia_matches_headless_oracle_for_opaque_fillrects() {
        // The crate's load-bearing claim: SkiaSink is the visible twin of HeadlessSink.
        // For an opaque, axis-aligned, integer-coordinate FillRect scene at unit device
        // scale the two rasterizers must agree pixel-for-pixel (both place edges on
        // integer pixel boundaries; the surface is fully covered so the differing clears
        // do not matter).
        let scene = two_rect_scene();
        let mut headless = HeadlessSink::new(scene.surface);
        render_full(&scene, &mut headless);
        let head = headless.into_pixels();

        let mut pixmap = ts::Pixmap::new(20, 20).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());

        assert_eq!(
            pixmap.data(),
            head.as_slice(),
            "SkiaSink must match the HeadlessSink golden for opaque integer fills"
        );
    }

    #[test]
    fn empty_clip_suppresses_all_drawing() {
        // A child clipped fully outside its parent's clip yields an empty clip; nothing
        // it paints may appear (mirrors HeadlessSink). Regression for the empty-clip
        // fail-open bug.
        let mut scene = Scene::new(SurfaceSize::new(20, 20), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 20.0, 20.0);
        root.clip = Some(RectF::new(0.0, 0.0, 20.0, 20.0));
        root.children = vec![NodeId(1)];
        let mut child = SceneNode::new(NodeId(1));
        child.parent = Some(NodeId(0));
        child.bounds = RectF::new(0.0, 0.0, 20.0, 20.0);
        child.clip = Some(RectF::new(50.0, 50.0, 5.0, 5.0)); // outside the root clip
        child.prims = vec![Prim::FillRect {
            rect: RectF::new(0.0, 0.0, 20.0, 20.0),
            paint: Paint::Solid(Color::rgba(0xFF, 0, 0, 0xFF)),
        }];
        scene.nodes = vec![root, child];
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(20, 20).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());

        let red = pixmap
            .data()
            .as_chunks::<4>()
            .0
            .iter()
            .filter(|p| p[0] == 0xFF && p[1] == 0 && p[2] == 0)
            .count();
        assert_eq!(
            red, 0,
            "empty clip must suppress the fill, not flood the surface"
        );
    }

    #[test]
    fn sunken_edge_paints_shadow_top_left_and_light_bottom_right() {
        // Sunken ships in the demo field; it must be the corner-swap of Raised.
        let mut scene = Scene::new(SurfaceSize::new(10, 10), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 10.0, 10.0);
        root.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 10.0, 10.0),
                paint: Paint::Solid(Color::rgba(0xC0, 0xC0, 0xC0, 0xFF)),
            },
            edge_prim(RectF::new(0.0, 0.0, 10.0, 10.0), EdgeEffect::Sunken),
        ];
        scene.nodes.push(root);
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(10, 10).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());

        assert_eq!(
            pixel(&pixmap, 0, 0),
            [0x40, 0x40, 0x40, 0xFF],
            "top-left shadow"
        );
        assert_eq!(
            pixel(&pixmap, 9, 9),
            [0xFF, 0xFF, 0xFF, 0xFF],
            "bottom-right light"
        );
    }

    #[test]
    fn linear_gradient_runs_in_its_angle_direction() {
        // angle 0 == left→right: black at the left, white at the right.
        let mut scene = Scene::new(SurfaceSize::new(40, 10), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 40.0, 10.0);
        root.prims = vec![Prim::Gradient {
            rect: RectF::new(0.0, 0.0, 40.0, 10.0),
            stops: vec![
                (0.0, Color::rgba(0, 0, 0, 0xFF)),
                (1.0, Color::rgba(0xFF, 0xFF, 0xFF, 0xFF)),
            ],
            angle: 0.0,
        }];
        scene.nodes.push(root);
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(40, 10).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());
        let left = pixel(&pixmap, 2, 5)[0];
        let right = pixel(&pixmap, 37, 5)[0];
        assert!(
            left < right,
            "gradient should darken toward the start: left={left} right={right}"
        );
    }

    #[test]
    fn degenerate_single_stop_gradient_falls_back_to_that_solid() {
        // A 1-stop LinearGradient has no gradient line; it must paint that stop's solid.
        let mut scene = Scene::new(SurfaceSize::new(10, 10), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 10.0, 10.0);
        root.prims = vec![Prim::FillRect {
            rect: RectF::new(0.0, 0.0, 10.0, 10.0),
            paint: Paint::LinearGradient {
                stops: vec![(0.0, Color::rgba(0x12, 0x34, 0x56, 0xFF))],
                angle: 0.0,
            },
        }];
        scene.nodes.push(root);
        scene.recompute_frame_hash();

        let mut pixmap = ts::Pixmap::new(10, 10).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());
        assert_eq!(pixel(&pixmap, 5, 5), [0x12, 0x34, 0x56, 0xFF]);
    }

    #[test]
    fn fractional_device_scale_places_geometry_and_survives_tiny_surfaces() {
        // 20×20 logical into 30×30 px → uniform scale 1.5; the red rect [5,15) maps to
        // [7.5,22.5). Interior/exterior pixels checked with margin (not edge-exact).
        let scene = two_rect_scene();
        let mut pixmap = ts::Pixmap::new(30, 30).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut pixmap, &FontTable::new());
        assert_eq!(
            pixel(&pixmap, 15, 15),
            [0xFF, 0, 0, 0xFF],
            "interior is red"
        );
        assert_eq!(
            pixel(&pixmap, 2, 2),
            [0, 0, 0xFF, 0xFF],
            "exterior is background"
        );

        // A 1×1 surface must not panic (degenerate but valid).
        let mut tiny = ts::Pixmap::new(1, 1).expect("pixmap");
        render_scene_to_pixmap(&scene, &mut tiny, &FontTable::new());
    }

    #[test]
    fn accelerator_underline_adds_pixels_under_the_glyph() {
        let Some(font) = crate::text::host_font_or_skip() else {
            return;
        };
        let (plain, fonts) = shaped(&font, "File");
        let mut key = plain.key;
        key.accelerator_index = Some(0);
        let run = AbGlyphShaper::new(key.font, font.clone()).shape(&key, "File");
        let run_id = run.id;
        assert_eq!(run.accelerator, Some(0), "F is the accelerator");

        let render = |underline: bool| {
            let mut scene = Scene::new(SurfaceSize::new(80, 40), dpi(), NodeId(0));
            let mut root = SceneNode::new(NodeId(0));
            root.bounds = RectF::new(0.0, 0.0, 80.0, 40.0);
            root.prims = vec![
                Prim::FillRect {
                    rect: RectF::new(0.0, 0.0, 80.0, 40.0),
                    paint: Paint::Solid(Color::rgba(0xFF, 0xFF, 0xFF, 0xFF)),
                },
                Prim::DrawText {
                    run: run_id,
                    rect: RectF::new(4.0, 0.0, 72.0, 40.0),
                    align: TextAlign::Left,
                    wrap: false,
                    clip: true,
                    paint: Paint::Solid(Color::rgba(0, 0, 0, 0xFF)),
                    flags: TextFlags {
                        underline_accelerator: underline,
                        disabled: false,
                    },
                },
            ];
            scene.nodes.push(root);
            scene.upsert_text_run(run.clone());
            scene.recompute_frame_hash();
            let mut pixmap = ts::Pixmap::new(80, 40).expect("pixmap");
            render_scene_to_pixmap(&scene, &mut pixmap, &fonts);
            dark_pixels(&pixmap)
        };

        assert!(
            render(true) > render(false),
            "the accelerator underline must add dark pixels"
        );
    }
}
