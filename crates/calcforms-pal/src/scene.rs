//! The Scene: a control-agnostic, serializable, retained primitive tree.
//!
//! VBA controls paint themselves in immediate mode by emitting the §6.2 primitive
//! vocabulary under a stable [`NodeId`]; this kernel retains those primitives as a
//! keyed arena it diffs to repaint minimally. The kernel knows pixels, geometry,
//! color, glyphs, clips, transforms — never "TextBox"/"Label". See
//! `docs/specs/RENDERING_ARCHITECTURE.md`.
//!
//! Invariants this module upholds (and tests assert):
//! - `render_damage(full surface)` is pixel-identical to `render_full` (permanent);
//! - a one-node FillRect scene reproduces the historical W002 framebuffer hash
//!   (a Scene-native fixture; the pre-Scene immediate `DisplayList` path and its
//!   transitional `flatten` check — RENDERING_ARCHITECTURE.md §12 step 8 — were removed
//!   in bead `oxforms-rq5.1`).

use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::{Mutex, PoisonError};

use serde::{Deserialize, Serialize};

use crate::input::DpiScale;
use crate::{
    fnv1a64, Color, Rect, SurfaceSize, BYTES_PER_PIXEL, FNV_OFFSET_BASIS, FNV_PRIME,
    FRAMEBUFFER_HASH_ALGORITHM,
};

/// Scene wire/storage schema version.
pub const SCENE_VERSION: u16 = 1;
/// Scene patch wire schema version.
pub const SCENE_PATCH_VERSION: u16 = 1;

/// The most levels of nodes that are painted. Forms use a handful. A deeper tree, or one that
/// holds itself, comes from a patch that no library wrote, and is cut here.
const MOST_LEVELS: usize = 200;

/// Opaque, stable per-node identity. VBA interns it from
/// `(form_id, control_id, sub_part_tag)`. The kernel never interprets it beyond
/// `Eq`/`Hash`/`Ord`.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, Ord, PartialOrd, Serialize, Deserialize)]
pub struct NodeId(pub u64);

/// Logical-coordinate rectangle (points). The kernel never bakes pixels.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize)]
pub struct RectF {
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

impl RectF {
    #[must_use]
    pub const fn new(x: f32, y: f32, w: f32, h: f32) -> Self {
        Self { x, y, w, h }
    }

    #[must_use]
    pub fn intersect(self, other: RectF) -> RectF {
        // `max` and `min` pass over a number that is none, which would leave the other rect.
        if self.is_unknown() || other.is_unknown() {
            return RectF::new(0.0, 0.0, 0.0, 0.0);
        }
        let x = self.x.max(other.x);
        let y = self.y.max(other.y);
        let right = (self.x + self.w).min(other.x + other.w);
        let bottom = (self.y + self.h).min(other.y + other.h);
        RectF::new(x, y, (right - x).max(0.0), (bottom - y).max(0.0))
    }

    #[must_use]
    pub fn intersects(self, other: RectF) -> bool {
        self.x < other.x + other.w
            && other.x < self.x + self.w
            && self.y < other.y + other.h
            && other.y < self.y + self.h
    }

    #[must_use]
    pub fn contains(self, p: PointF) -> bool {
        p.x >= self.x && p.y >= self.y && p.x < self.x + self.w && p.y < self.y + self.h
    }

    #[must_use]
    pub fn is_empty(self) -> bool {
        self.w <= 0.0 || self.h <= 0.0 || self.is_unknown()
    }

    /// Whether its place or its far edges are no numbers, as after a sum of two infinities.
    fn is_unknown(self) -> bool {
        self.x.is_nan()
            || self.y.is_nan()
            || (self.x + self.w).is_nan()
            || (self.y + self.h).is_nan()
    }

    /// Smallest rect holding both (an empty operand contributes nothing).
    #[must_use]
    pub fn union(self, other: RectF) -> RectF {
        if self.is_empty() {
            return other;
        }
        if other.is_empty() {
            return self;
        }
        let x = self.x.min(other.x);
        let y = self.y.min(other.y);
        let right = (self.x + self.w).max(other.x + other.w);
        let bottom = (self.y + self.h).max(other.y + other.h);
        RectF::new(x, y, right - x, bottom - y)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize)]
pub struct PointF {
    pub x: f32,
    pub y: f32,
}

impl PointF {
    #[must_use]
    pub const fn new(x: f32, y: f32) -> Self {
        Self { x, y }
    }
}

/// Translate + uniform scale only for v1 (covers DPI, scroll, control offset).
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize)]
pub struct Affine {
    pub sx: f32,
    pub sy: f32,
    pub tx: f32,
    pub ty: f32,
}

impl Affine {
    pub const IDENTITY: Affine = Affine {
        sx: 1.0,
        sy: 1.0,
        tx: 0.0,
        ty: 0.0,
    };

    #[must_use]
    pub const fn translate(tx: f32, ty: f32) -> Self {
        Self {
            sx: 1.0,
            sy: 1.0,
            tx,
            ty,
        }
    }

    /// `self` ∘ `inner`: apply `inner` first (a node's own transform), then `self`
    /// (its accumulated ancestor transform).
    #[must_use]
    pub fn compose(self, inner: Affine) -> Affine {
        Affine {
            sx: self.sx * inner.sx,
            sy: self.sy * inner.sy,
            tx: self.sx * inner.tx + self.tx,
            ty: self.sy * inner.ty + self.ty,
        }
    }

    #[must_use]
    pub fn apply_rect(self, r: RectF) -> RectF {
        RectF::new(
            r.x * self.sx + self.tx,
            r.y * self.sy + self.ty,
            r.w * self.sx,
            r.h * self.sy,
        )
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
pub enum Paint {
    Solid(Color),
    LinearGradient {
        stops: Vec<(f32, Color)>,
        angle: f32,
    },
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
pub struct Stroke {
    pub paint: Paint,
    pub width: f32,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum TextAlign {
    Left,
    Center,
    Right,
}

/// Text rendering flags (accelerator underline, disabled state). Kept as data so
/// the kernel never decides control state.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct TextFlags {
    pub underline_accelerator: bool,
    pub disabled: bool,
}

/// Opaque handle to a font registered with the kernel text service.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, Serialize, Deserialize)]
pub struct FontId(pub u64);

/// The font names that a [`FontId`] can stand for, in the order they were first used.
static FACES: Mutex<Vec<String>> = Mutex::new(Vec::new());
/// The most names kept, and the longest one. A macro can ask for any name, and Windows has none
/// longer than 31 characters. Further names stand for Tahoma.
const MOST_FACES: usize = 1024;
const LONGEST_FACE: usize = 256;

/// What a [`FontId`] stands for, for a backend that chooses its font by name and style.
/// Id 1 is Tahoma, the MSForms default, in its regular style.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct FontFace {
    pub name: String,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strikethrough: bool,
}

impl FontFace {
    pub const DEFAULT_NAME: &'static str = "Tahoma";

    /// `style`: bold 1, italic 2, underline 4, strikethrough 8.
    #[must_use]
    pub fn id(name: &str, style: u8) -> FontId {
        let place = if name.eq_ignore_ascii_case(Self::DEFAULT_NAME) {
            0
        } else {
            let mut faces = FACES.lock().unwrap_or_else(PoisonError::into_inner);
            let known = faces
                .iter()
                .position(|face| face.eq_ignore_ascii_case(name));
            match known {
                Some(place) => 1 + place,
                None if faces.len() < MOST_FACES && name.len() <= LONGEST_FACE => {
                    faces.push(name.to_owned());
                    faces.len()
                }
                None => 0,
            }
        };
        FontId(1 + u64::from(style & 15) + 16 * place as u64)
    }

    #[must_use]
    pub fn of(id: FontId) -> Self {
        let number = id.0.saturating_sub(1);
        let faces = FACES.lock().unwrap_or_else(PoisonError::into_inner);
        let name = usize::try_from(number / 16)
            .ok()
            .and_then(|place| faces.get(place.checked_sub(1)?).cloned());
        Self {
            name: name.unwrap_or_else(|| Self::DEFAULT_NAME.into()),
            bold: number & 1 != 0,
            italic: number & 2 != 0,
            underline: number & 4 != 0,
            strikethrough: number & 8 != 0,
        }
    }
}

/// Opaque handle to a measured text run (see the text-metrics service). Paint
/// references runs, never raw strings, so a recolor/reposition re-measures nothing.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, Serialize, Deserialize)]
pub struct TextRunId(pub u64);

/// Opaque handle to a decoded image.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, Serialize, Deserialize)]
pub struct ImageHandle(pub u64);

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum ImageMode {
    Stretch,
    Clip,
    Zoom,
    Tile,
}

/// Generic 3D edge style (GDI `BDR_*`-flavored). MSForms `SpecialEffect` maps onto
/// this in VBA theme code; the kernel just draws the edge.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum EdgeEffect {
    Flat,
    Raised,
    Sunken,
    Etched,
    Bump,
}

/// Which edges of the rect the edge effect draws.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct EdgeBorder {
    pub left: bool,
    pub top: bool,
    pub right: bool,
    pub bottom: bool,
}

impl EdgeBorder {
    pub const ALL: EdgeBorder = EdgeBorder {
        left: true,
        top: true,
        right: true,
        bottom: true,
    };
}

// ── Text-metrics seam: the retained shaped run (RENDERING_ARCHITECTURE.md §8) ──
//
// Following every retained-mode stack (SkTextBlob / IDWriteTextLayout / cosmic
// `Buffer` / cc `DrawTextBlobOp`), text is retained as a *shaped run* — positioned
// glyphs + a metrics block — never the raw string as a draw payload. A
// [`TextShaper`] produces a [`TextRun`] once per content change; the visible
// backend blits the glyphs (scaled to device) on every VM-free repaint without
// re-shaping. All geometry here is in logical points; the renderer applies the
// device scale. The string is retained only as side-metadata (caret/a11y/re-shape).

/// One positioned glyph within a shaped run, in logical (point) units. The renderer
/// scales position + em to device pixels at paint time; shaping is never repeated.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize)]
pub struct PositionedGlyph {
    /// Font-specific glyph index (valid against the run's [`FontId`]).
    pub glyph_id: u16,
    pub x: f32,
    pub y: f32,
}

/// Metrics of a shaped run, in logical points. This is the deterministic seam
/// (§8): VBA layout (AutoSize/wrap) consumes these exactly; only the raster layer
/// carries tolerance. `ascent`/`descent` are positive distances from the baseline.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize)]
pub struct RunMetrics {
    /// Total pen advance (the run's logical width).
    pub advance: f32,
    /// Distance above the baseline (positive).
    pub ascent: f32,
    /// Distance below the baseline (positive).
    pub descent: f32,
    /// Extra leading between lines (positive).
    pub line_gap: f32,
}

impl RunMetrics {
    /// `ascent + descent + line_gap`.
    #[must_use]
    pub fn line_height(&self) -> f32 {
        self.ascent + self.descent + self.line_gap
    }
}

/// Caret x-stops in logical points: `stops[i]` is the caret x before caret stop `i`,
/// `stops.len() == stops_produced + 1` (last entry = run end). The granularity of a
/// "stop" is the shaper's contract: [`StubShaper`] (and the v1 ab_glyph shaper) emit
/// one stop per `char` (Unicode scalar); grapheme-cluster carets are a real-shaper
/// concern for later (cosmic-text). Supersedes the fixed 6px cell in `calcforms-core`
/// `controls.rs`; wired to TextBox caret work later.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
pub struct CaretTable {
    pub stops: Vec<f32>,
}

/// The style identity of a text run (everything but the text itself). The
/// [`TextRunId`] is the content hash of `(this, text)`, so identical runs collapse
/// to one id automatically. Sizes are in 1/1000 pt to be locale/float-stable.
///
/// Device-fitted shapers include their pixels-per-point context. Positions remain
/// logical; contexts must not alias when grid fitting changes advances.
#[derive(Clone, Debug, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct TextKey {
    pub font: FontId,
    pub size_milli_pt: u32,
    /// Wrap width in 1/1000 pt; `None` = single line / no wrap.
    pub wrap_width_milli_pt: Option<u32>,
    /// Explicit display-character index to underline. Text itself is always literal.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub accelerator_index: Option<u32>,
    /// Pixels per point, in millionths; absent for device-independent shaping.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub device_scale_micros: Option<u32>,
    /// Explicit fitted em in device pixels when the shaping policy differs
    /// from nearest-pixel rounding. This is an output of device shaping.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub device_em_pixels: Option<u32>,
}

/// A shaped, retained text run — the SkTextBlob / cosmic-`Buffer` analog (glyph-run
/// tier). Produced once on change by a [`TextShaper`]; the renderer blits its glyphs
/// every repaint without re-shaping. Logical (point) units throughout.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
pub struct TextRun {
    /// Content-hash id ([`text_run_id`]); the kernel store keys on `id.0`.
    pub id: TextRunId,
    pub key: TextKey,
    pub glyphs: Vec<PositionedGlyph>,
    pub metrics: RunMetrics,
    pub caret: CaretTable,
    /// Explicit accelerator index, underlined when `DrawText` requests it.
    /// `None` = no accelerator. v1 assumes
    /// 1:1 char↔glyph, so this is also the display-char index.
    pub accelerator: Option<usize>,
    /// Literal display string, retained for re-shape
    /// (DPI/size change) and caret/a11y only — never the draw payload (the glyphs are).
    /// Owned: the shaper copies on register.
    pub source: Box<str>,
}

impl TextRun {
    /// Logical x of the caret before caret stop `index` (`None` past the end). Stop
    /// granularity is the shaper's contract (one per `char` in v1; see [`CaretTable`]).
    #[must_use]
    pub fn caret_x(&self, index: usize) -> Option<f32> {
        self.caret.stops.get(index).copied()
    }

    /// Caret stop nearest the logical x `x` (for hit-testing a click to a caret
    /// position). Returns `0` for an empty run.
    #[must_use]
    pub fn index_at_x(&self, x: f32) -> usize {
        let mut best = 0usize;
        let mut best_d = f32::INFINITY;
        for (i, &stop) in self.caret.stops.iter().enumerate() {
            let d = (stop - x).abs();
            if d < best_d {
                best_d = d;
                best = i;
            }
        }
        best
    }
}

/// Content-hash id for a text run, assigned **Rust-side** (the same `fnv1a64` family
/// as the framebuffer/content hashes) over `(font, size, wrap, text)`.
///
/// The id is computed by whoever registers a run (the Surface `MeasureText` handler,
/// or canonical test scenes), never by VBA: VBA learns the id from the `MeasureText`
/// round-trip and memoizes it by text, so it needs no FNV implementation and the id
/// is an opaque token it just echoes in the patch (held as a decimal/string, not a
/// signed `Long`). Being content-derived, it gives automatic de-dup and a
/// deterministic frame token across runs. 64-bit makes a collision between two live
/// runs astronomically unlikely; the residual is documented on [`Scene::text`] and
/// guarded by [`Scene::upsert_text_run`].
///
/// Encoding (little-endian): font `u64`, size `u32`, a flags byte (bit 0 = wrap
/// width present, bit 1 = explicit accelerator index present, bit 2 = device
/// scale present), then each present width/index/scale as `u32`, then UTF-8 text.
/// Device-independent run ids retain
/// their existing encoding; explicit underline indices cannot alias that domain.
#[must_use]
pub fn text_run_id(key: &TextKey, text: &str) -> TextRunId {
    let mut buf: Vec<u8> = Vec::new();
    buf.extend_from_slice(&key.font.0.to_le_bytes());
    buf.extend_from_slice(&key.size_milli_pt.to_le_bytes());
    let mut accelerator_flag = if key.accelerator_index.is_some() {
        2
    } else {
        0
    };
    if key.device_scale_micros.is_some() {
        accelerator_flag |= 4;
    }
    if key.device_em_pixels.is_some() {
        accelerator_flag |= 8;
    }
    match key.wrap_width_milli_pt {
        None => buf.push(accelerator_flag),
        Some(w) => {
            buf.push(accelerator_flag | 1);
            buf.extend_from_slice(&w.to_le_bytes());
        }
    }
    if let Some(index) = key.accelerator_index {
        buf.extend_from_slice(&index.to_le_bytes());
    }
    if let Some(scale) = key.device_scale_micros {
        buf.extend_from_slice(&scale.to_le_bytes());
    }
    if let Some(em) = key.device_em_pixels {
        buf.extend_from_slice(&em.to_le_bytes());
    }
    buf.extend_from_slice(text.as_bytes());
    TextRunId(fnv1a64(&buf))
}

/// Shapes a string into a retained [`TextRun`]. The backend owns the font engine
/// (ab_glyph now, cosmic-text later) and implements this; the kernel/adapter only
/// hold the resulting runs. Pure + deterministic for a given font set, called once
/// per content change — never at paint time. `Debug` is required so holders (e.g. the
/// adapter's `SurfaceFactory`) can derive it.
pub trait TextShaper: std::fmt::Debug {
    fn shape(&self, key: &TextKey, text: &str) -> TextRun;

    /// Device font sizing is a host policy. Device-independent shapers keep
    /// their logical geometry and ignore this option.
    fn shape_with_font_rounding(
        &self,
        key: &TextKey,
        text: &str,
        _rounding: FontEmRounding,
    ) -> TextRun {
        self.shape(key, text)
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum FontEmRounding {
    #[default]
    Nearest,
    NearestTiesDown,
}

/// A deterministic, font-free shaper for tests and headless determinism: each char
/// advances half the em, `glyph_id` = the char's low 16 bits, ascent/descent are
/// fixed fractions. Exact metrics let adapter tests assert without a font file.
#[derive(Clone, Copy, Debug, Default)]
pub struct StubShaper;

impl TextShaper for StubShaper {
    fn shape(&self, key: &TextKey, text: &str) -> TextRun {
        let display = text;
        let accelerator = key
            .accelerator_index
            .map(|index| index as usize)
            .filter(|index| *index < display.chars().count());
        let em = key.size_milli_pt as f32 / 1000.0;
        let advance_per = em * 0.5;
        let mut glyphs = Vec::new();
        let mut stops = vec![0.0_f32];
        let mut pen = 0.0_f32;
        for ch in display.chars() {
            glyphs.push(PositionedGlyph {
                glyph_id: ch as u32 as u16,
                x: pen,
                y: 0.0,
            });
            pen += advance_per;
            stops.push(pen);
        }
        TextRun {
            id: text_run_id(key, text),
            key: key.clone(),
            glyphs,
            metrics: RunMetrics {
                advance: pen,
                ascent: em * 0.8,
                descent: em * 0.2,
                line_gap: 0.0,
            },
            caret: CaretTable { stops },
            accelerator,
            source: display.into(),
        }
    }
}

/// Exactly the spec §6.2 vocabulary. No control words. Transform/clip live on the
/// node, so the prim stream is purely geometric paint.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(tag = "op", rename_all = "snake_case")]
pub enum Prim {
    FillRect {
        rect: RectF,
        paint: Paint,
    },
    StrokeRect {
        rect: RectF,
        stroke: Stroke,
    },
    RoundRect {
        rect: RectF,
        radius: f32,
        fill: Option<Paint>,
        stroke: Option<Stroke>,
    },
    Ellipse {
        rect: RectF,
        fill: Option<Paint>,
        stroke: Option<Stroke>,
    },
    Line {
        a: PointF,
        b: PointF,
        stroke: Stroke,
    },
    Polygon {
        pts: Vec<PointF>,
        fill: Option<Paint>,
        stroke: Option<Stroke>,
    },
    Gradient {
        rect: RectF,
        stops: Vec<(f32, Color)>,
        angle: f32,
    },
    DrawText {
        run: TextRunId,
        rect: RectF,
        align: TextAlign,
        wrap: bool,
        clip: bool,
        paint: Paint,
        flags: TextFlags,
    },
    DrawImage {
        image: ImageHandle,
        src: RectF,
        dst: RectF,
        mode: ImageMode,
    },
    DrawEdge {
        rect: RectF,
        effect: EdgeEffect,
        border: EdgeBorder,
        light: Color,
        shadow: Color,
    },
}

/// One retained node. Children are referenced by key (paint order), so a subtree
/// move is a key edit.
#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct SceneNode {
    pub id: NodeId,
    pub parent: Option<NodeId>,
    pub z: i32,
    pub transform: Affine,
    pub clip: Option<RectF>,
    /// Self bounds in parent space (damage + pick).
    pub bounds: RectF,
    pub visible: bool,
    pub prims: Vec<Prim>,
    /// Resolved (z, insert) paint order.
    pub children: Vec<NodeId>,
}

impl SceneNode {
    #[must_use]
    pub fn new(id: NodeId) -> Self {
        Self {
            id,
            parent: None,
            z: 0,
            transform: Affine::IDENTITY,
            clip: None,
            bounds: RectF::new(0.0, 0.0, 0.0, 0.0),
            visible: true,
            prims: Vec::new(),
            children: Vec::new(),
        }
    }

    /// Deterministic content hash over everything that affects paint/damage,
    /// excluding identity. Same FNV family as the framebuffer hash.
    #[must_use]
    pub fn content_hash(&self) -> u64 {
        let mut h = ContentHasher::new();
        h.u8(u8::from(self.visible));
        h.i32(self.z);
        h.affine(self.transform);
        match self.clip {
            Some(c) => {
                h.u8(1);
                h.rect(c);
            }
            None => h.u8(0),
        }
        h.rect(self.bounds);
        h.u32(self.prims.len() as u32);
        for prim in &self.prims {
            h.prim(prim);
        }
        h.u32(self.children.len() as u32);
        for child in &self.children {
            h.u64(child.0);
        }
        h.finish()
    }
}

/// The canonical retained representation: a node arena kept sorted by `NodeId` for
/// deterministic serialization and O(log n) lookup. Paint order is via `children`.
#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct Scene {
    pub version: u16,
    pub surface: SurfaceSize,
    pub dpi: DpiScale,
    pub root: NodeId,
    /// Sorted by `NodeId` (canonical). Use [`Scene::get`] for lookup.
    #[serde(deserialize_with = "sorted_nodes")]
    pub nodes: Vec<SceneNode>,
    /// Resident shaped-run store, keyed by [`TextRunId`]`.0`. A `DrawText` prim
    /// references a run here; the backend resolves + blits it on repaint with no
    /// re-shaping. Populated Rust-side (the adapter projects measured runs in), not
    /// carried in a [`ScenePatch`].
    ///
    /// Deliberately excluded from `frame_hash` (see [`Scene::recompute_frame_hash`]):
    /// a content-derived [`text_run_id`] moves whenever the text changes, so the
    /// `DrawText` prim's `run.0` (which *is* hashed) already reflects the change. This
    /// is sound while ids are unique across the live working set. The residual: a
    /// 64-bit hash collision between two distinct live runs would map both to one
    /// store entry and (because only `run.0` is hashed) suppress the token bump for
    /// the second — a missed repaint, not benign de-dup. At 64 bits this is
    /// astronomically unlikely; [`Scene::upsert_text_run`] debug-asserts against the
    /// silent-overwrite case so any collision surfaces in tests rather than on screen.
    #[serde(default)]
    pub text: BTreeMap<u64, TextRun>,
    #[serde(skip)]
    pub damage: DamageSet,
    #[serde(skip)]
    pub frame_hash: u64,
    /// Per-node content hash, cached when the node is upserted so a patch rehashes only the
    /// nodes it carries and the frame hash is rolled up from these values.
    #[serde(skip)]
    hash_cache: HashMap<NodeId, u64>,
    /// Per-node subtree paint extent (see [`Scene::subtree_extent`]) that lets
    /// [`render_damage`] skip a subtree without visiting it.
    #[serde(skip)]
    extent_cache: HashMap<NodeId, Extent>,
}

/// The nodes of a stored scene, in the order that [`Scene::get`] looks them up in.
fn sorted_nodes<'de, D: serde::Deserializer<'de>>(from: D) -> Result<Vec<SceneNode>, D::Error> {
    let mut nodes = Vec::<SceneNode>::deserialize(from)?;
    nodes.sort_by_key(|node| node.id);
    nodes.dedup_by_key(|node| node.id);
    Ok(nodes)
}

/// Where a subtree can paint, in the node's own space (after its transform).
/// `Unbounded` marks a subtree holding an empty-bounds node, which paints wherever it is
/// asked to, so it can never be skipped.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Extent {
    Bounded(RectF),
    Unbounded,
}

impl Scene {
    #[must_use]
    pub fn new(surface: SurfaceSize, dpi: DpiScale, root: NodeId) -> Self {
        let mut scene = Self {
            version: SCENE_VERSION,
            surface,
            dpi,
            root,
            nodes: Vec::new(),
            text: BTreeMap::new(),
            damage: DamageSet::default(),
            frame_hash: 0,
            hash_cache: HashMap::new(),
            extent_cache: HashMap::new(),
        };
        scene.recompute_frame_hash();
        scene
    }

    /// Insert or replace a shaped run by its content-hash id. Idempotent: re-inserting
    /// the same content is a no-op-equivalent (identical id → identical run, since the
    /// shaper is deterministic). In debug builds, asserts that an existing entry under
    /// the same id is content-equal — so a [`text_run_id`] collision between two
    /// distinct live runs (which would otherwise silently overwrite and miss a
    /// repaint, see [`Scene::text`]) fails loudly in tests rather than on screen.
    pub fn upsert_text_run(&mut self, run: TextRun) {
        debug_assert!(
            self.text
                .get(&run.id.0)
                .is_none_or(|existing| *existing == run),
            "text_run_id collision: id {:#x} maps to two distinct runs ({:?} vs {:?})",
            run.id.0,
            self.text.get(&run.id.0).map(|r| &r.source),
            run.source,
        );
        self.text.insert(run.id.0, run);
    }

    /// Resolve a `DrawText` prim's run handle to its retained shaped run.
    #[must_use]
    pub fn text_run(&self, id: TextRunId) -> Option<&TextRun> {
        self.text.get(&id.0)
    }

    #[must_use]
    pub fn get(&self, id: NodeId) -> Option<&SceneNode> {
        self.index_of(id).map(|i| &self.nodes[i])
    }

    fn index_of(&self, id: NodeId) -> Option<usize> {
        self.nodes.binary_search_by_key(&id, |n| n.id).ok()
    }

    fn upsert_node(&mut self, node: SceneNode) {
        match self.nodes.binary_search_by_key(&node.id, |n| n.id) {
            Ok(i) => self.nodes[i] = node,
            Err(i) => self.nodes.insert(i, node),
        }
    }

    fn remove_node(&mut self, id: NodeId) -> Option<SceneNode> {
        self.index_of(id).map(|i| self.nodes.remove(i))
    }

    /// Rebuild every cache from `nodes` and roll up the frame hash. Call after editing
    /// `nodes` directly (fixtures, tests); [`Scene::apply_patch`] maintains the caches
    /// incrementally and never needs this.
    pub fn recompute_frame_hash(&mut self) {
        self.hash_cache.clear();
        for node in &self.nodes {
            self.hash_cache.insert(node.id, node.content_hash());
        }
        self.rebuild_extents();
        self.roll_up_frame_hash();
    }

    /// Roll the cached per-node hashes into the frame hash. The definition is unchanged
    /// from the original (count, then `(id, content hash)` per node in `NodeId` order, one
    /// fnv1a64 over those bytes), so recorded hashes stay valid; only the per-node hashing
    /// moved out of this path.
    fn roll_up_frame_hash(&mut self) {
        let mut h = FNV_OFFSET_BASIS;
        let mut feed = |bytes: &[u8]| {
            for b in bytes {
                h = (h ^ u64::from(*b)).wrapping_mul(FNV_PRIME);
            }
        };
        feed(&(self.nodes.len() as u32).to_le_bytes());
        for node in &self.nodes {
            let hash = self.node_hash(node);
            feed(&node.id.0.to_le_bytes());
            feed(&hash.to_le_bytes());
        }
        self.frame_hash = h;
    }

    /// Cached content hash of a resident node; computed on the spot if the cache has no
    /// entry (a scene deserialized or edited by hand).
    fn node_hash(&self, node: &SceneNode) -> u64 {
        self.hash_cache
            .get(&node.id)
            .copied()
            .unwrap_or_else(|| node.content_hash())
    }

    /// Absolute (surface-space) transform accumulated from the root to `id`.
    #[must_use]
    pub fn absolute_transform(&self, id: NodeId) -> Affine {
        self.absolute_transform_memo(id, &mut HashMap::new())
    }

    /// `absolute_transform` memoized for the span of one patch, so many edits under the
    /// same parents walk each ancestor chain once.
    ///
    /// Nodes deeper than [`MOST_LEVELS`] are never painted, so a longer chain, which can also
    /// be a circle of parents, is cut there.
    fn absolute_transform_memo(&self, id: NodeId, memo: &mut HashMap<NodeId, Affine>) -> Affine {
        let mut chain = Vec::new();
        let mut xf = Affine::IDENTITY;
        let mut cur = Some(id);
        while let Some(node_id) = cur.filter(|_| chain.len() < MOST_LEVELS) {
            if let Some(known) = memo.get(&node_id) {
                xf = *known;
                break;
            }
            let Some(node) = self.get(node_id) else { break };
            chain.push((node_id, node.transform));
            cur = node.parent;
        }
        for (node_id, transform) in chain.into_iter().rev() {
            xf = xf.compose(transform);
            memo.insert(node_id, xf);
        }
        xf
    }

    /// Rebuild the subtree extents of every node reachable from the root.
    fn rebuild_extents(&mut self) {
        let mut cache = HashMap::new();
        let mut visiting = HashSet::new();
        self.extent_of(self.root, &mut cache, &mut visiting);
        self.extent_cache = cache;
    }

    /// Extent of `id` (own bounds plus its children, the latter confined to the node's
    /// clip), memoized into `cache`. It is a superset of what the subtree paints, which is
    /// what makes skipping on it safe; a missing or cyclic child contributes nothing.
    fn extent_of(
        &self,
        id: NodeId,
        cache: &mut HashMap<NodeId, Extent>,
        visiting: &mut HashSet<NodeId>,
    ) -> Option<Extent> {
        if let Some(e) = cache.get(&id) {
            return Some(*e);
        }
        let node = self.get(id)?;
        if visiting.len() >= MOST_LEVELS {
            return Some(Extent::Unbounded);
        }
        if !visiting.insert(id) {
            return None;
        }
        let mut children = RectF::new(0.0, 0.0, 0.0, 0.0);
        let mut unbounded = node.bounds.is_empty();
        for child in &node.children {
            let Some(extent) = self.extent_of(*child, cache, visiting) else {
                continue;
            };
            match extent {
                Extent::Unbounded => unbounded = true,
                Extent::Bounded(r) => {
                    // A child's extent is in the child's own space; its transform maps it
                    // into this node's space.
                    let r = self.get(*child).map_or(r, |c| c.transform.apply_rect(r));
                    children = children.union(r);
                }
            }
        }
        visiting.remove(&id);
        let extent = if unbounded {
            Extent::Unbounded
        } else {
            if let Some(clip) = node.clip {
                children = children.intersect(clip);
            }
            Extent::Bounded(node.bounds.union(children))
        };
        cache.insert(id, extent);
        Some(extent)
    }

    /// Recompute the extent of `id` from its children's cached extents, then of each
    /// ancestor in turn while the value keeps changing.
    fn refresh_extent_chain(&mut self, id: NodeId) {
        let mut cur = Some(id);
        let mut hops = 0usize;
        while let Some(node_id) = cur {
            hops += 1;
            if hops > self.nodes.len() + 1 {
                // A parent cycle: fall back to a full rebuild rather than loop.
                self.rebuild_extents();
                return;
            }
            let Some(node) = self.get(node_id) else {
                return;
            };
            let parent = node.parent;
            let before = self.extent_cache.remove(&node_id);
            let mut cache = std::mem::take(&mut self.extent_cache);
            let after = self.extent_of(node_id, &mut cache, &mut HashSet::new());
            self.extent_cache = cache;
            // The edited node's parent always needs a look (the child's transform enters its
            // extent even when the child's own extent is unchanged); above that, stop as soon
            // as a recomputed value comes out the same.
            if hops > 1 && before == after {
                return;
            }
            cur = parent;
        }
    }

    /// The paint extent of `id`'s subtree in the node's own space (after its transform),
    /// when bounded and known. `None` means the subtree cannot be skipped: it holds an
    /// empty-bounds node, or the cache has no entry (a scene edited by hand without
    /// `recompute_frame_hash`).
    #[must_use]
    pub fn subtree_extent(&self, id: NodeId) -> Option<RectF> {
        match self.extent_cache.get(&id) {
            Some(Extent::Bounded(r)) => Some(*r),
            _ => None,
        }
    }

    fn surface_rect(&self) -> RectF {
        RectF::new(
            0.0,
            0.0,
            self.surface.width as f32,
            self.surface.height as f32,
        )
    }

    /// Where a change of node `id` shows, in surface space: its own bounds, or everything under
    /// it when `whole`. A node without bounds paints wherever it likes, so it takes the surface.
    /// `None` when there is no such node.
    fn paint_rect(
        &self,
        id: NodeId,
        whole: bool,
        memo: &mut HashMap<NodeId, Affine>,
    ) -> Option<RectF> {
        let node = self.get(id)?;
        let xf = self.absolute_transform_memo(id, memo);
        let rect = if whole {
            self.subtree_extent(id)
        } else {
            (!node.bounds.is_empty()).then_some(node.bounds)
        };
        Some(rect.map_or_else(|| self.surface_rect(), |rect| xf.apply_rect(rect)))
    }

    /// Adds `child` to the children of `parent`, or takes it out.
    fn relist_child(&mut self, parent: Option<NodeId>, child: NodeId, add: bool) {
        let Some(i) = parent.and_then(|parent| self.index_of(parent)) else {
            return;
        };
        let node = &mut self.nodes[i];
        node.children.retain(|id| *id != child);
        if add {
            node.children.push(child);
        }
        let (id, hash) = (node.id, node.content_hash());
        self.hash_cache.insert(id, hash);
    }

    /// Apply a batched patch. Returns the damage produced, or [`SceneError::StaleBase`]
    /// (the runtime then resubmits a full rebuild). Content-equal upserts are no-ops,
    /// which absorbs over-invalidation.
    ///
    /// Cost follows the patch: each upsert hashes the incoming node once (the resident
    /// node's hash is cached), ancestor transforms are memoized across the patch, and the
    /// subtree extents are touched only when an edit changes geometry or structure. The
    /// frame hash roll-up then folds the cached per-node values.
    pub fn apply_patch(&mut self, patch: &ScenePatch) -> Result<DamageSet, SceneError> {
        if patch.version != SCENE_PATCH_VERSION {
            return Err(SceneError::UnsupportedVersion {
                actual: patch.version,
                expected: SCENE_PATCH_VERSION,
            });
        }
        if patch.base_hash != self.frame_hash {
            return Err(SceneError::StaleBase {
                expected: self.frame_hash,
                actual: patch.base_hash,
            });
        }

        // What each changed node paints now, before any edit: a later edit's node can hang under
        // an earlier one's.
        let mut damage = DamageSet::default();
        let mut memo: HashMap<NodeId, Affine> = HashMap::new();
        let mut changed: Vec<(NodeId, bool)> = Vec::new();
        for edit in &patch.edits {
            let (id, whole) = match edit {
                NodeEdit::Retain(_) => continue,
                NodeEdit::Upsert(node) => match self.get(node.id) {
                    Some(old) if self.node_hash(old) == node.content_hash() => continue,
                    Some(old) => (node.id, moves_children(old, node)),
                    None => (node.id, true),
                },
                NodeEdit::Remove(id) | NodeEdit::Reorder { id, .. } => (*id, true),
            };
            if let Some(rect) = self.paint_rect(id, whole, &mut memo) {
                damage.add(id, rect);
            }
            changed.push((id, whole));
        }

        // The whole picture is another one.
        let resized = self.surface != patch.surface || self.dpi != patch.dpi;
        self.surface = patch.surface;
        self.dpi = patch.dpi;
        let mut rebuild_extents = false;
        let mut geometry_changed: Vec<NodeId> = Vec::new();

        for edit in &patch.edits {
            match edit {
                NodeEdit::Retain(_) => {}
                NodeEdit::Upsert(node) => {
                    let incoming_hash = node.content_hash();
                    let id = node.id;
                    match self.get(id) {
                        Some(old) if self.node_hash(old) == incoming_hash => continue,
                        Some(old) => {
                            if old.parent != node.parent || old.children != node.children {
                                rebuild_extents = true;
                            } else if old.transform != node.transform
                                || old.clip != node.clip
                                || old.bounds != node.bounds
                            {
                                geometry_changed.push(id);
                            }
                        }
                        None => rebuild_extents = true,
                    }
                    self.upsert_node(node.clone());
                    self.hash_cache.insert(id, incoming_hash);
                }
                NodeEdit::Remove(id) => {
                    if self.remove_node(*id).is_some() {
                        self.hash_cache.remove(id);
                        rebuild_extents = true;
                    }
                }
                NodeEdit::Reorder { id, z, parent } => {
                    if let Some(i) = self.index_of(*id) {
                        self.nodes[i].z = *z;
                        let old = std::mem::replace(&mut self.nodes[i].parent, *parent);
                        // Painting follows the children, so both parents' lists follow the link.
                        if old != *parent {
                            self.relist_child(old, *id, false);
                            self.relist_child(*parent, *id, true);
                        }
                        let hash = self.nodes[i].content_hash();
                        self.hash_cache.insert(*id, hash);
                        rebuild_extents = true;
                    }
                }
            }
        }

        if rebuild_extents {
            self.rebuild_extents();
        } else {
            for id in geometry_changed {
                self.refresh_extent_chain(id);
            }
        }
        memo.clear();
        for (id, whole) in changed {
            if let Some(rect) = self.paint_rect(id, whole, &mut memo) {
                damage.add(id, rect);
            }
        }
        if resized {
            damage.rects.push(self.surface_rect());
        }
        self.roll_up_frame_hash();
        self.damage = damage.clone();
        Ok(damage)
    }
}

/// Damage accrued by a patch: dirty node ids plus the surface-space rects to
/// recomposite.
#[derive(Clone, Debug, Default)]
pub struct DamageSet {
    pub rects: Vec<RectF>,
    pub dirty: HashSet<NodeId>,
}

impl DamageSet {
    fn add(&mut self, id: NodeId, rect: RectF) {
        self.dirty.insert(id);
        if !rect.is_empty() {
            self.rects.push(rect);
        }
    }

    #[must_use]
    pub fn covers(&self, rect: RectF) -> bool {
        self.rects.iter().any(|d| d.intersects(rect))
    }
}

/// The unit that crosses the VBA↔Rust boundary. Versioned, serde-shaped,
/// hand-inspectable; `base_hash` makes a stale incremental patch self-heal to a
/// full rebuild rather than corrupt.
#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct ScenePatch {
    pub version: u16,
    pub base_hash: u64,
    pub surface: SurfaceSize,
    pub dpi: DpiScale,
    pub edits: Vec<NodeEdit>,
}

/// Externally tagged (not internally tagged) on purpose: `Retain`/`Remove` carry a
/// bare [`NodeId`] (a numeric newtype), which serde cannot internally tag. The
/// external `{"upsert": {…}}` / `{"retain": 7}` shape round-trips every variant
/// through JSON and is what the VBA `OxSceneBuilder` emits across the boundary.
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum NodeEdit {
    Upsert(SceneNode),
    Retain(NodeId),
    Remove(NodeId),
    Reorder {
        id: NodeId,
        z: i32,
        parent: Option<NodeId>,
    },
}

/// Geometry-only hit node, keyed identically to paint but structurally separate
/// (authoritative routing is reducer/VBA policy, not the kernel).
#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct HitNode {
    pub id: NodeId,
    pub bounds: RectF,
    pub clip: Option<RectF>,
    pub transform: Affine,
    pub z: i32,
    pub transparent: bool,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum SceneError {
    UnsupportedVersion { actual: u16, expected: u16 },
    StaleBase { expected: u64, actual: u64 },
}

impl std::fmt::Display for SceneError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::UnsupportedVersion { actual, expected } => {
                write!(f, "unsupported scene patch version {actual}; expected {expected}")
            }
            Self::StaleBase { expected, actual } => write!(
                f,
                "scene patch base_hash {actual} does not match resident frame_hash {expected}; resubmit a full rebuild"
            ),
        }
    }
}

impl std::error::Error for SceneError {}

/// A backend draws a scene by implementing this trait; the kernel walks the tree
/// and pushes transform/clip + primitives. Backends are control-blind.
pub trait PrimSink {
    fn push_transform(&mut self, t: Affine);
    fn pop_transform(&mut self);
    fn push_clip(&mut self, rect: RectF);
    fn pop_clip(&mut self);
    fn draw(&mut self, prim: &Prim);
}

/// Walk the whole scene in (parent, child-order) applying transform/clip — the
/// deterministic canonical render path. `render_headless` generalized to the full
/// vocabulary.
pub fn render_full(scene: &Scene, sink: &mut dyn PrimSink) {
    Walk::new(scene, None).node(scene.root, Affine::IDENTITY, 0, sink);
}

/// Render only nodes intersecting the damage rects (z/clip-aware via the same
/// walk). With damage covering the whole surface this equals [`render_full`].
///
/// A subtree whose cached paint extent misses every damage rect is skipped without being
/// visited, so the walk costs in proportion to the part of the tree near the damage.
pub fn render_damage(scene: &Scene, sink: &mut dyn PrimSink, damage: &DamageSet) {
    Walk::new(scene, Some(damage)).node(scene.root, Affine::IDENTITY, 0, sink);
}

/// One walk over a scene's tree.
struct Walk<'a> {
    scene: &'a Scene,
    damage: Option<&'a DamageSet>,
    /// How many nodes it still visits. In a tree each node comes once; a patch can also name a
    /// node as the child of several, or of itself.
    left: usize,
}

impl<'a> Walk<'a> {
    fn new(scene: &'a Scene, damage: Option<&'a DamageSet>) -> Self {
        Self {
            scene,
            damage,
            left: scene.nodes.len(),
        }
    }

    fn node(&mut self, id: NodeId, parent_abs: Affine, level: usize, sink: &mut dyn PrimSink) {
        let scene = self.scene;
        let Some(node) = scene.get(id) else { return };
        if !node.visible || level >= MOST_LEVELS || self.left == 0 {
            return;
        }
        self.left -= 1;
        // The absolute transform is carried down from the parent instead of re-walked to the
        // root for every node (same composition order as `Scene::absolute_transform`).
        let abs_xf = parent_abs.compose(node.transform);
        if let Some(d) = self.damage {
            if let Some(extent) = scene.subtree_extent(id) {
                if !d.covers(abs_xf.apply_rect(extent)) {
                    return;
                }
            }
        }
        sink.push_transform(node.transform);
        if let Some(clip) = node.clip {
            sink.push_clip(clip);
        }

        let paint_self = match self.damage {
            None => true,
            Some(d) => node.bounds.is_empty() || d.covers(abs_xf.apply_rect(node.bounds)),
        };
        if paint_self {
            for prim in &node.prims {
                sink.draw(prim);
            }
        }

        for child in &node.children {
            self.node(*child, abs_xf, level + 1, sink);
        }

        if node.clip.is_some() {
            sink.pop_clip();
        }
        sink.pop_transform();
    }
}

/// Whether the change from `old` to `new` can move, show or hide what stands under the node.
fn moves_children(old: &SceneNode, new: &SceneNode) -> bool {
    old.transform != new.transform
        || old.clip != new.clip
        || old.visible != new.visible
        || old.parent != new.parent
        || old.children != new.children
}

/// Topmost (by z, then arena order) hit node whose absolute bounds contain the
/// point and whose clip admits it. Pure geometry — routing policy lives elsewhere.
#[must_use]
pub fn pick(hits: &[HitNode], point: PointF) -> Option<NodeId> {
    hits.iter()
        .filter(|h| !h.transparent)
        .filter(|h| h.transform.apply_rect(h.bounds).contains(point))
        .filter(|h| {
            h.clip
                .is_none_or(|c| h.transform.apply_rect(c).contains(point))
        })
        .enumerate()
        .max_by_key(|(order, h)| (h.z, *order))
        .map(|(_, h)| h.id)
}

/// Round a logical rect to device pixels (floor-left / ceil-right per
/// `COORDINATE_MODEL.md`). Returns `None` for non-finite or degenerate rects.
fn rect_to_device(r: RectF) -> Option<Rect> {
    if !(r.x.is_finite() && r.y.is_finite() && r.w.is_finite() && r.h.is_finite()) {
        return None;
    }
    let left = r.x.floor();
    let top = r.y.floor();
    let right = (r.x + r.w).ceil();
    let bottom = (r.y + r.h).ceil();
    let width = right - left;
    let height = bottom - top;
    if width <= 0.0 || height <= 0.0 {
        return None;
    }
    Some(Rect::new(
        left as i32,
        top as i32,
        width as i32,
        height as i32,
    ))
}

/// The most bytes of a headless picture: 16,384 by 16,384 pixels.
const MOST_BYTES: usize = 1 << 30;

/// Deterministic headless rasterizer (the reference oracle). It rasterizes every
/// primitive in the Scene vocabulary. Curves, text, gradients, and images use small
/// deterministic reference approximations rather than platform font/image engines,
/// so every supported primitive perturbs the framebuffer hash without making the
/// headless oracle depend on host resources.
pub struct HeadlessSink {
    surface: SurfaceSize,
    pixels: Vec<u8>,
    cur: Affine,
    xf_stack: Vec<Affine>,
    clip: RectF,
    clip_stack: Vec<RectF>,
    draw_count: usize,
}

impl HeadlessSink {
    #[must_use]
    pub fn new(surface: SurfaceSize) -> Self {
        // A surface that no screen has is drawn as an empty one.
        let count = (surface.width as usize)
            .checked_mul(surface.height as usize)
            .and_then(|pixels| pixels.checked_mul(BYTES_PER_PIXEL))
            .filter(|bytes| *bytes <= MOST_BYTES);
        let surface = if count.is_some() {
            surface
        } else {
            SurfaceSize::new(0, 0)
        };
        let clip = RectF::new(0.0, 0.0, surface.width as f32, surface.height as f32);
        Self {
            surface,
            pixels: vec![0; count.unwrap_or(0)],
            cur: Affine::IDENTITY,
            xf_stack: Vec::new(),
            clip,
            clip_stack: Vec::new(),
            draw_count: 0,
        }
    }

    #[must_use]
    pub fn into_pixels(self) -> Vec<u8> {
        self.pixels
    }

    #[must_use]
    pub fn framebuffer_hash(&self) -> u64 {
        fnv1a64(&self.pixels)
    }

    /// Number of primitives walked (drawn or recorded) since construction — the
    /// scene analog of `RenderDiagnostics::command_count`.
    #[must_use]
    pub fn command_count(&self) -> usize {
        self.draw_count
    }

    fn fill_solid(&mut self, rect: RectF, color: Color) {
        let device = self.cur.apply_rect(rect).intersect(self.clip);
        let Some(device) = rect_to_device(device) else {
            return;
        };
        let left = device.x.max(0);
        let top = device.y.max(0);
        let right = device
            .x
            .saturating_add(device.width)
            .min(self.surface.width as i32);
        let bottom = device
            .y
            .saturating_add(device.height)
            .min(self.surface.height as i32);
        if left >= right || top >= bottom {
            return;
        }
        let stride = self.surface.width as usize;
        let rgba = color.to_rgba8();
        for y in top..bottom {
            for x in left..right {
                let offset = ((y as usize * stride) + x as usize) * BYTES_PER_PIXEL;
                self.pixels[offset..offset + BYTES_PER_PIXEL].copy_from_slice(&rgba);
            }
        }
    }

    fn solid_of(paint: &Paint) -> Option<Color> {
        match paint {
            Paint::Solid(c) => Some(*c),
            Paint::LinearGradient { stops, .. } => stops.first().map(|(_, c)| *c),
        }
    }

    fn stroke_border(&mut self, rect: RectF, stroke: &Stroke) {
        let Some(color) = Self::solid_of(&stroke.paint) else {
            return;
        };
        let t = stroke.width.max(1.0);
        // top, bottom, left, right thin fills (logical space; transformed on fill).
        self.fill_solid(RectF::new(rect.x, rect.y, rect.w, t), color);
        self.fill_solid(RectF::new(rect.x, rect.y + rect.h - t, rect.w, t), color);
        self.fill_solid(RectF::new(rect.x, rect.y, t, rect.h), color);
        self.fill_solid(RectF::new(rect.x + rect.w - t, rect.y, t, rect.h), color);
    }

    fn fill_device_solid(&mut self, rect: RectF, color: Color) {
        let device = rect.intersect(self.clip);
        let Some(device) = rect_to_device(device) else {
            return;
        };
        let left = device.x.max(0);
        let top = device.y.max(0);
        let right = device
            .x
            .saturating_add(device.width)
            .min(self.surface.width as i32);
        let bottom = device
            .y
            .saturating_add(device.height)
            .min(self.surface.height as i32);
        if left >= right || top >= bottom {
            return;
        }
        let stride = self.surface.width as usize;
        let rgba = color.to_rgba8();
        for y in top..bottom {
            for x in left..right {
                let offset = ((y as usize * stride) + x as usize) * BYTES_PER_PIXEL;
                self.pixels[offset..offset + BYTES_PER_PIXEL].copy_from_slice(&rgba);
            }
        }
    }

    fn scalar_scale(&self) -> f32 {
        ((self.cur.sx.abs() + self.cur.sy.abs()) * 0.5).max(1.0)
    }

    fn stroke_line(&mut self, a: PointF, b: PointF, stroke: &Stroke) {
        let Some(color) = Self::solid_of(&stroke.paint) else {
            return;
        };
        let (ax, ay) = (
            a.x * self.cur.sx + self.cur.tx,
            a.y * self.cur.sy + self.cur.ty,
        );
        let (bx, by) = (
            b.x * self.cur.sx + self.cur.tx,
            b.y * self.cur.sy + self.cur.ty,
        );
        let steps = ((bx - ax).abs().max((by - ay).abs()).ceil() as u32).max(1);
        let most = (self.surface.width.max(self.surface.height) as f32).max(1.0);
        let t = (stroke.width * self.scalar_scale())
            .max(1.0)
            .min(2.0 * most);
        // Only the part near the clip can show, and a step is at most a pixel long.
        let (mut from, mut to) = (0.0_f32, 1.0_f32);
        for (start, end, low, high) in [
            (ax, bx, self.clip.x, self.clip.x + self.clip.w),
            (ay, by, self.clip.y, self.clip.y + self.clip.h),
        ] {
            let (low, high) = (low - t - 1.0, high + t + 1.0);
            let length = end - start;
            if length == 0.0 {
                if start < low || start > high {
                    return;
                }
                continue;
            }
            let (one, other) = ((low - start) / length, (high - start) / length);
            from = from.max(one.min(other));
            to = to.min(one.max(other));
        }
        if !(from <= to && (bx - ax).is_finite() && (by - ay).is_finite()) {
            return;
        }
        let first = (from * steps as f32).floor() as u32;
        let last = ((to * steps as f32).ceil() as u32).min(steps);
        for step in first..=last {
            let f = step as f32 / steps as f32;
            let x = ax + (bx - ax) * f;
            let y = ay + (by - ay) * f;
            self.fill_device_solid(RectF::new(x - t * 0.5, y - t * 0.5, t, t), color);
        }
    }

    fn polygon_bounds(&self, pts: &[PointF]) -> Option<RectF> {
        let first = pts.first()?;
        let (mut min_x, mut min_y, mut max_x, mut max_y) = (first.x, first.y, first.x, first.y);
        for p in &pts[1..] {
            min_x = min_x.min(p.x);
            min_y = min_y.min(p.y);
            max_x = max_x.max(p.x);
            max_y = max_y.max(p.y);
        }
        Some(RectF::new(min_x, min_y, max_x - min_x, max_y - min_y))
    }

    fn draw_text_placeholder(&mut self, rect: RectF, paint: &Paint, flags: TextFlags) {
        let Some(color) = Self::solid_of(paint) else {
            return;
        };
        let band_h = 1.0_f32.max(rect.h.min(3.0));
        let y = rect.y + ((rect.h - band_h) * 0.5).max(0.0);
        self.fill_solid(RectF::new(rect.x, y, rect.w, band_h), color);
        if flags.underline_accelerator {
            self.fill_solid(
                RectF::new(rect.x, rect.y + rect.h - 2.0, rect.w.min(12.0), 1.0),
                color,
            );
        }
        if flags.disabled {
            let shadow = Color::rgba(0x80, 0x80, 0x80, color.alpha);
            self.fill_solid(RectF::new(rect.x, y + band_h + 1.0, rect.w, 1.0), shadow);
        }
    }

    fn draw_image_placeholder(&mut self, image: ImageHandle, dst: RectF, mode: ImageMode) {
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
            0xff,
        );
        self.fill_solid(dst, fill);
        self.stroke_border(
            dst,
            &Stroke {
                paint: Paint::Solid(Color::rgba(0x00, 0x00, 0x00, 0xff)),
                width: 1.0,
            },
        );
    }

    fn draw_edge(
        &mut self,
        rect: RectF,
        effect: EdgeEffect,
        border: EdgeBorder,
        light: Color,
        shadow: Color,
    ) {
        match effect {
            EdgeEffect::Flat => self.edge_pass(rect, border, shadow, shadow),
            EdgeEffect::Raised => self.edge_pass(rect, border, light, shadow),
            EdgeEffect::Sunken => self.edge_pass(rect, border, shadow, light),
            EdgeEffect::Etched => {
                self.edge_pass(rect, border, shadow, light);
                self.edge_pass(inset_rect(rect, 1.0), border, light, shadow);
            }
            EdgeEffect::Bump => {
                self.edge_pass(rect, border, light, shadow);
                self.edge_pass(inset_rect(rect, 1.0), border, shadow, light);
            }
        }
    }

    fn edge_pass(&mut self, rect: RectF, border: EdgeBorder, tl: Color, br: Color) {
        let t = 1.0;
        if rect.w <= 0.0 || rect.h <= 0.0 {
            return;
        }
        if border.top {
            self.fill_solid(RectF::new(rect.x, rect.y, rect.w, t), tl);
        }
        if border.left {
            self.fill_solid(RectF::new(rect.x, rect.y, t, rect.h), tl);
        }
        if border.bottom {
            self.fill_solid(RectF::new(rect.x, rect.y + rect.h - t, rect.w, t), br);
        }
        if border.right {
            self.fill_solid(RectF::new(rect.x + rect.w - t, rect.y, t, rect.h), br);
        }
    }
}

impl PrimSink for HeadlessSink {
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
    }

    fn pop_clip(&mut self) {
        if let Some(prev) = self.clip_stack.pop() {
            self.clip = prev;
        }
    }

    fn draw(&mut self, prim: &Prim) {
        self.draw_count += 1;
        match prim {
            Prim::FillRect { rect, paint } => {
                if let Some(color) = Self::solid_of(paint) {
                    self.fill_solid(*rect, color);
                }
            }
            Prim::StrokeRect { rect, stroke } => self.stroke_border(*rect, stroke),
            Prim::RoundRect {
                rect, fill, stroke, ..
            }
            | Prim::Ellipse { rect, fill, stroke } => {
                if let Some(fill) = fill {
                    if let Some(color) = Self::solid_of(fill) {
                        self.fill_solid(*rect, color);
                    }
                }
                if let Some(stroke) = stroke {
                    self.stroke_border(*rect, stroke);
                }
            }
            Prim::Line { a, b, stroke } => self.stroke_line(*a, *b, stroke),
            Prim::Polygon { pts, fill, stroke } => {
                if let Some(fill) = fill {
                    if let (Some(color), Some(bounds)) =
                        (Self::solid_of(fill), self.polygon_bounds(pts))
                    {
                        self.fill_solid(bounds, color);
                    }
                }
                if let Some(stroke) = stroke {
                    for pair in pts.windows(2) {
                        self.stroke_line(pair[0], pair[1], stroke);
                    }
                    if let (Some(first), Some(last)) = (pts.first(), pts.last()) {
                        self.stroke_line(*last, *first, stroke);
                    }
                }
            }
            Prim::Gradient { rect, stops, .. } => {
                if let Some((_, color)) = stops.first() {
                    self.fill_solid(*rect, *color);
                }
            }
            Prim::DrawText {
                rect, paint, flags, ..
            } => self.draw_text_placeholder(*rect, paint, *flags),
            Prim::DrawImage {
                image, dst, mode, ..
            } => self.draw_image_placeholder(*image, *dst, *mode),
            Prim::DrawEdge {
                rect,
                effect,
                border,
                shadow,
                light,
            } => self.draw_edge(*rect, *effect, *border, *light, *shadow),
        }
    }
}

fn inset_rect(r: RectF, by: f32) -> RectF {
    RectF::new(
        r.x + by,
        r.y + by,
        (r.w - 2.0 * by).max(0.0),
        (r.h - 2.0 * by).max(0.0),
    )
}

/// Stable diagnostics from rendering a [`Scene`] through the headless reference.
/// Reports the same shape the historical W002 headless renderer did
/// (width/height/command_count/framebuffer_hash/hash_algorithm).
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct SceneRenderReport {
    pub width: u32,
    pub height: u32,
    pub command_count: usize,
    pub framebuffer_hash: u64,
    /// Canonical framebuffer-hash algorithm identifier ([`FRAMEBUFFER_HASH_ALGORITHM`]).
    pub hash_algorithm: &'static str,
}

/// Render a scene through the headless reference and return stable diagnostics.
#[must_use]
pub fn render_headless_report(scene: &Scene) -> SceneRenderReport {
    let mut sink = HeadlessSink::new(scene.surface);
    render_full(scene, &mut sink);
    SceneRenderReport {
        width: scene.surface.width,
        height: scene.surface.height,
        command_count: sink.command_count(),
        framebuffer_hash: sink.framebuffer_hash(),
        hash_algorithm: FRAMEBUFFER_HASH_ALGORITHM,
    }
}

/// Convenience: render a scene through the headless reference and return only the
/// framebuffer hash (matches `RenderDiagnostics::framebuffer_hash`).
#[must_use]
pub fn render_headless_hash(scene: &Scene) -> u64 {
    render_headless_report(scene).framebuffer_hash
}

/// Manual, dependency-free canonical byte feed for content hashing (serde_json is
/// dev-only, so node hashing cannot route through it).
struct ContentHasher {
    buf: Vec<u8>,
}

impl ContentHasher {
    fn new() -> Self {
        Self { buf: Vec::new() }
    }
    fn u8(&mut self, v: u8) {
        self.buf.push(v);
    }
    fn u32(&mut self, v: u32) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }
    fn i32(&mut self, v: i32) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }
    fn u64(&mut self, v: u64) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }
    fn f32(&mut self, v: f32) {
        self.buf.extend_from_slice(&v.to_bits().to_le_bytes());
    }
    fn color(&mut self, c: Color) {
        self.buf.extend_from_slice(&c.to_rgba8());
    }
    fn point(&mut self, p: PointF) {
        self.f32(p.x);
        self.f32(p.y);
    }
    fn rect(&mut self, r: RectF) {
        self.f32(r.x);
        self.f32(r.y);
        self.f32(r.w);
        self.f32(r.h);
    }
    fn affine(&mut self, a: Affine) {
        self.f32(a.sx);
        self.f32(a.sy);
        self.f32(a.tx);
        self.f32(a.ty);
    }
    fn paint(&mut self, p: &Paint) {
        match p {
            Paint::Solid(c) => {
                self.u8(0);
                self.color(*c);
            }
            Paint::LinearGradient { stops, angle } => {
                self.u8(1);
                self.f32(*angle);
                self.u32(stops.len() as u32);
                for (stop, color) in stops {
                    self.f32(*stop);
                    self.color(*color);
                }
            }
        }
    }
    fn opt_paint(&mut self, p: &Option<Paint>) {
        match p {
            Some(paint) => {
                self.u8(1);
                self.paint(paint);
            }
            None => self.u8(0),
        }
    }
    fn stroke(&mut self, s: &Stroke) {
        self.paint(&s.paint);
        self.f32(s.width);
    }
    fn opt_stroke(&mut self, s: &Option<Stroke>) {
        match s {
            Some(stroke) => {
                self.u8(1);
                self.stroke(stroke);
            }
            None => self.u8(0),
        }
    }
    fn prim(&mut self, prim: &Prim) {
        match prim {
            Prim::FillRect { rect, paint } => {
                self.u8(0);
                self.rect(*rect);
                self.paint(paint);
            }
            Prim::StrokeRect { rect, stroke } => {
                self.u8(1);
                self.rect(*rect);
                self.stroke(stroke);
            }
            Prim::RoundRect {
                rect,
                radius,
                fill,
                stroke,
            } => {
                self.u8(2);
                self.rect(*rect);
                self.f32(*radius);
                self.opt_paint(fill);
                self.opt_stroke(stroke);
            }
            Prim::Ellipse { rect, fill, stroke } => {
                self.u8(3);
                self.rect(*rect);
                self.opt_paint(fill);
                self.opt_stroke(stroke);
            }
            Prim::Line { a, b, stroke } => {
                self.u8(4);
                self.point(*a);
                self.point(*b);
                self.stroke(stroke);
            }
            Prim::Polygon { pts, fill, stroke } => {
                self.u8(5);
                self.u32(pts.len() as u32);
                for p in pts {
                    self.point(*p);
                }
                self.opt_paint(fill);
                self.opt_stroke(stroke);
            }
            Prim::Gradient { rect, stops, angle } => {
                self.u8(6);
                self.rect(*rect);
                self.f32(*angle);
                self.u32(stops.len() as u32);
                for (stop, color) in stops {
                    self.f32(*stop);
                    self.color(*color);
                }
            }
            Prim::DrawText {
                run,
                rect,
                align,
                wrap,
                clip,
                paint,
                flags,
            } => {
                self.u8(7);
                self.u64(run.0);
                self.rect(*rect);
                self.u8(*align as u8);
                self.u8(u8::from(*wrap));
                self.u8(u8::from(*clip));
                self.paint(paint);
                self.u8(u8::from(flags.underline_accelerator));
                self.u8(u8::from(flags.disabled));
            }
            Prim::DrawImage {
                image,
                src,
                dst,
                mode,
            } => {
                self.u8(8);
                self.u64(image.0);
                self.rect(*src);
                self.rect(*dst);
                self.u8(*mode as u8);
            }
            Prim::DrawEdge {
                rect,
                effect,
                border,
                light,
                shadow,
            } => {
                self.u8(9);
                self.rect(*rect);
                self.u8(*effect as u8);
                self.u8(u8::from(border.left));
                self.u8(u8::from(border.top));
                self.u8(u8::from(border.right));
                self.u8(u8::from(border.bottom));
                self.color(*light);
                self.color(*shadow);
            }
        }
    }
    fn finish(self) -> u64 {
        fnv1a64(&self.buf)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The historical W002 rectangle framebuffer hash, now reproduced by a Scene-native
    /// fixture (the pre-Scene `w002_rectangle_fixture_*` helpers retired in oxforms-rq5.1).
    const W002_FRAMEBUFFER_HASH: u64 = 13_797_848_596_963_948_501;

    fn dpi() -> DpiScale {
        DpiScale::new(72.0, 72.0)
    }

    /// One-node FillRect scene equivalent to the W002 fixture.
    fn w002_scene() -> Scene {
        let mut scene = Scene::new(SurfaceSize::new(4, 3), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 4.0, 3.0);
        root.prims = vec![Prim::FillRect {
            rect: RectF::new(1.0, 1.0, 2.0, 1.0),
            paint: Paint::Solid(Color::rgba(0x10, 0x20, 0x30, 0xff)),
        }];
        scene.nodes.push(root);
        scene.recompute_frame_hash();
        scene
    }

    fn single_prim_scene(prim: Prim) -> Scene {
        let mut scene = Scene::new(SurfaceSize::new(40, 32), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 40.0, 32.0);
        root.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 40.0, 32.0),
                paint: Paint::Solid(Color::rgba(0xf0, 0xf0, 0xf0, 0xff)),
            },
            prim,
        ];
        scene.nodes.push(root);
        scene.recompute_frame_hash();
        scene
    }

    #[test]
    fn a_scene_whose_nodes_hold_each_other_ends_and_draws() {
        let holding = |children: &dyn Fn(u64) -> Vec<NodeId>, count: u64| {
            let mut scene = w002_scene();
            scene.nodes[0].children = children(0);
            for id in 1..count {
                let mut node = SceneNode::new(NodeId(id));
                node.bounds = RectF::new(0.0, 0.0, 4.0, 3.0);
                node.children = children(id);
                scene.nodes.push(node);
            }
            scene.recompute_frame_hash();
            scene
        };
        let scenes = [
            // Itself, a circle, a chain far deeper than any form, and a node that many paths lead to.
            holding(&|id| vec![NodeId(id)], 1),
            holding(&|id| vec![NodeId((id + 1) % 3)], 3),
            holding(&|id| vec![NodeId(id + 1)], 50_000),
            holding(&|id| vec![NodeId(id + 1), NodeId(id + 1)], 100),
        ];
        for scene in &scenes {
            let _ = render_headless_hash(scene);
            let mut changed = scene.clone();
            let mut root = changed.nodes[0].clone();
            root.bounds.w = 2.0;
            let patch = ScenePatch {
                version: SCENE_PATCH_VERSION,
                base_hash: changed.frame_hash,
                surface: changed.surface,
                dpi: changed.dpi,
                edits: vec![NodeEdit::Upsert(root)],
            };
            changed.apply_patch(&patch).unwrap();
        }
    }

    #[test]
    fn a_rectangle_without_a_number_is_empty() {
        let whole = RectF::new(0.0, 0.0, 4.0, 3.0);
        for bad in [
            RectF::new(f32::NAN, 0.0, 4.0, 3.0),
            RectF::new(0.0, 0.0, f32::NAN, 3.0),
        ] {
            assert!(bad.is_empty());
            assert!(whole.intersect(bad).is_empty() && bad.intersect(whole).is_empty());
        }
        // A line to far away is drawn where it can be seen, and no further.
        let _ = render_headless_hash(&single_prim_scene(Prim::Line {
            a: PointF::new(2.0, 16.0),
            b: PointF::new(1.0e30, 16.0),
            stroke: Stroke {
                paint: Paint::Solid(Color::rgba(0, 0, 0, 0xff)),
                width: 1.0,
            },
        }));
    }

    #[test]
    fn headless_reference_rasterizes_every_primitive_variant() {
        let black = Color::rgba(0x00, 0x00, 0x00, 0xff);
        let red = Color::rgba(0xc0, 0x20, 0x20, 0xff);
        let blue = Color::rgba(0x20, 0x40, 0xc0, 0xff);
        let green = Color::rgba(0x20, 0xa0, 0x20, 0xff);
        let magenta = Color::rgba(0xc0, 0x20, 0xc0, 0xff);
        let stroke = |color| Stroke {
            paint: Paint::Solid(color),
            width: 1.0,
        };
        let base = render_headless_hash(&single_prim_scene(Prim::FillRect {
            rect: RectF::new(8.0, 8.0, 10.0, 8.0),
            paint: Paint::Solid(Color::rgba(0xf0, 0xf0, 0xf0, 0xff)),
        }));
        let prims = [
            Prim::StrokeRect {
                rect: RectF::new(2.0, 2.0, 18.0, 10.0),
                stroke: stroke(black),
            },
            Prim::RoundRect {
                rect: RectF::new(4.0, 4.0, 18.0, 10.0),
                radius: 4.0,
                fill: Some(Paint::Solid(blue)),
                stroke: Some(stroke(black)),
            },
            Prim::Ellipse {
                rect: RectF::new(6.0, 6.0, 16.0, 10.0),
                fill: Some(Paint::Solid(green)),
                stroke: Some(stroke(black)),
            },
            Prim::Line {
                a: PointF::new(2.0, 16.0),
                b: PointF::new(30.0, 16.0),
                stroke: stroke(red),
            },
            Prim::Polygon {
                pts: vec![
                    PointF::new(4.0, 28.0),
                    PointF::new(12.0, 18.0),
                    PointF::new(20.0, 28.0),
                ],
                fill: Some(Paint::Solid(magenta)),
                stroke: Some(stroke(black)),
            },
            Prim::Gradient {
                rect: RectF::new(2.0, 2.0, 16.0, 12.0),
                stops: vec![(0.0, black), (1.0, Color::rgba(0xff, 0xff, 0xff, 0xff))],
                angle: 0.0,
            },
            Prim::DrawText {
                run: TextRunId(123),
                rect: RectF::new(3.0, 10.0, 30.0, 10.0),
                align: TextAlign::Left,
                wrap: false,
                clip: true,
                paint: Paint::Solid(black),
                flags: TextFlags {
                    underline_accelerator: true,
                    disabled: false,
                },
            },
            Prim::DrawImage {
                image: ImageHandle(42),
                src: RectF::new(0.0, 0.0, 16.0, 16.0),
                dst: RectF::new(8.0, 8.0, 16.0, 12.0),
                mode: ImageMode::Stretch,
            },
            Prim::DrawEdge {
                rect: RectF::new(2.0, 2.0, 20.0, 12.0),
                effect: EdgeEffect::Bump,
                border: EdgeBorder::ALL,
                light: Color::rgba(0xff, 0xff, 0xff, 0xff),
                shadow: Color::rgba(0x40, 0x40, 0x40, 0xff),
            },
        ];

        for prim in prims {
            let scene = single_prim_scene(prim.clone());
            let hash = render_headless_hash(&scene);
            assert_ne!(
                hash, base,
                "headless rasterizer must not silently drop {prim:?}"
            );

            let full = {
                let mut sink = HeadlessSink::new(scene.surface);
                render_full(&scene, &mut sink);
                sink.into_pixels()
            };
            let damaged = {
                let mut damage = DamageSet::default();
                damage.add(NodeId(0), RectF::new(0.0, 0.0, 40.0, 32.0));
                let mut sink = HeadlessSink::new(scene.surface);
                render_damage(&scene, &mut sink, &damage);
                sink.into_pixels()
            };
            assert_eq!(
                full, damaged,
                "damage==full must hold for primitive {prim:?}"
            );
        }
    }

    #[test]
    fn render_full_reproduces_the_w002_framebuffer_hash() {
        let scene = w002_scene();
        assert_eq!(
            render_headless_hash(&scene),
            W002_FRAMEBUFFER_HASH,
            "scene render must reproduce the historical W002 framebuffer hash"
        );
    }

    // ── Text-metrics seam (4pn.10) ──

    fn text_key(size_pt: u32) -> TextKey {
        TextKey {
            font: FontId(1),
            size_milli_pt: size_pt * 1000,
            wrap_width_milli_pt: None,
            device_scale_micros: None,
            device_em_pixels: None,
            accelerator_index: None,
        }
    }

    #[test]
    fn text_run_id_is_stable_and_content_derived() {
        let key = text_key(12);
        // Stable: same inputs → same id.
        assert_eq!(text_run_id(&key, "OK"), text_run_id(&key, "OK"));
        // Text-sensitive: a caption change yields a different id (so the DrawText
        // prim's run changes → frame_hash changes, with no text-store hashing).
        assert_ne!(text_run_id(&key, "OK"), text_run_id(&key, "Cancel"));
        // Style-sensitive: size and font participate.
        assert_ne!(text_run_id(&key, "OK"), text_run_id(&text_key(14), "OK"));
        let other_font = TextKey {
            font: FontId(2),
            ..key.clone()
        };
        assert_ne!(text_run_id(&key, "OK"), text_run_id(&other_font, "OK"));
    }

    #[test]
    fn text_run_id_golden_vector_is_frozen() {
        // A frozen reference so the canonical encoding cannot drift unnoticed: any
        // change to the byte layout / hash is a deliberate, reviewed break. (The id is
        // Rust-assigned; VBA learns it via MeasureText and never recomputes it.)
        let key = TextKey {
            font: FontId(1),
            size_milli_pt: 12_000,
            wrap_width_milli_pt: None,
            device_scale_micros: None,
            device_em_pixels: None,
            accelerator_index: None,
        };
        assert_eq!(text_run_id(&key, "OK").0, 150_257_306_305_228_244);
    }

    #[test]
    fn ampersands_are_literal_and_keep_caret_indices() {
        let key = text_key(12);
        for text in ["A&B", "A&&B", "tail&", "A&B && C&"] {
            let run = StubShaper.shape(&key, text);
            assert_eq!(&*run.source, text);
            assert_eq!(run.glyphs.len(), text.chars().count());
            assert_eq!(run.caret.stops.len(), text.chars().count() + 1);
            assert_eq!(run.accelerator, None);
        }
    }

    #[test]
    fn stub_shaper_marks_only_an_explicit_accelerator() {
        let mut key = text_key(12);
        let plain_id = text_run_id(&key, "E&xit");
        key.accelerator_index = Some(2);
        let run = StubShaper.shape(&key, "E&xit");
        assert_eq!(&*run.source, "E&xit");
        assert_eq!(run.glyphs.len(), 5);
        assert_eq!(run.accelerator, Some(2), "x is the explicit accelerator");
        // The id is over the RAW caption, so the accelerator variant is distinct.
        assert_eq!(run.id, text_run_id(&key, "E&xit"));
        assert_ne!(
            run.id, plain_id,
            "underline policy belongs to the content key"
        );
    }

    #[test]
    fn stub_shaper_produces_exact_metrics_and_caret() {
        let key = text_key(12); // em = 12.0, half-em advance = 6.0
        let run = StubShaper.shape(&key, "OK");
        assert_eq!(run.id, text_run_id(&key, "OK"));
        assert_eq!(run.glyphs.len(), 2);
        assert_eq!(run.glyphs[0].x, 0.0);
        assert_eq!(run.glyphs[1].x, 6.0);
        assert_eq!(run.metrics.advance, 12.0);
        assert_eq!(run.metrics.ascent, 9.6);
        assert_eq!(run.metrics.descent, 2.4);
        assert_eq!(run.metrics.line_height(), 12.0);
        assert_eq!(run.caret.stops, vec![0.0, 6.0, 12.0]);
        assert_eq!(&*run.source, "OK");
    }

    #[test]
    fn caret_maps_index_and_x_both_ways() {
        let run = StubShaper.shape(&text_key(12), "OK");
        assert_eq!(run.caret_x(0), Some(0.0));
        assert_eq!(run.caret_x(2), Some(12.0)); // end caret
        assert_eq!(run.caret_x(3), None);
        assert_eq!(run.index_at_x(-1.0), 0); // clamps to nearest stop
        assert_eq!(run.index_at_x(5.0), 1); // closer to 6.0 than 0.0
        assert_eq!(run.index_at_x(100.0), 2); // past the end → run end
    }

    #[test]
    fn text_run_serde_round_trips() {
        let run = StubShaper.shape(&text_key(11), "Hello");
        let json = serde_json::to_string(&run).expect("serialize run");
        let back: TextRun = serde_json::from_str(&json).expect("deserialize run");
        assert_eq!(run, back);
    }

    #[test]
    fn scene_text_store_resolves_and_serde_round_trips() {
        let mut scene = w002_scene();
        let run = StubShaper.shape(&text_key(12), "OK");
        let id = run.id;
        scene.upsert_text_run(run.clone());
        assert_eq!(scene.text_run(id), Some(&run));
        // Idempotent: re-inserting identical content does not grow the store.
        scene.upsert_text_run(StubShaper.shape(&text_key(12), "OK"));
        assert_eq!(scene.text.len(), 1);
        // A Scene carrying a text store round-trips (serde(default) keeps the field).
        let json = serde_json::to_string(&scene).expect("serialize scene");
        let back: Scene = serde_json::from_str(&json).expect("deserialize scene");
        assert_eq!(back.text_run(id), Some(&run));
    }

    #[test]
    fn frame_hash_ignores_the_text_store() {
        // Content-hash ids make a caption change move the DrawText prim's run id, so
        // the text store itself is deliberately excluded from frame_hash.
        let mut scene = w002_scene();
        scene.recompute_frame_hash();
        let before = scene.frame_hash;
        scene.upsert_text_run(StubShaper.shape(&text_key(12), "OK"));
        scene.recompute_frame_hash();
        assert_eq!(
            before, scene.frame_hash,
            "the text store must not affect frame_hash"
        );
    }

    #[test]
    fn render_damage_full_surface_equals_render_full() {
        let scene = w002_scene();
        let full = {
            let mut sink = HeadlessSink::new(scene.surface);
            render_full(&scene, &mut sink);
            sink.into_pixels()
        };
        let damaged = {
            let mut damage = DamageSet::default();
            damage.add(NodeId(0), RectF::new(0.0, 0.0, 4.0, 3.0));
            let mut sink = HeadlessSink::new(scene.surface);
            render_damage(&scene, &mut sink, &damage);
            sink.into_pixels()
        };
        assert_eq!(
            full, damaged,
            "render_damage over the whole surface equals render_full (invariant b)"
        );
    }

    #[test]
    fn scene_serde_round_trips() {
        let scene = w002_scene();
        let json = serde_json::to_string(&scene).expect("serialize scene");
        let back: Scene = serde_json::from_str(&json).expect("deserialize scene");
        assert_eq!(back.nodes.len(), scene.nodes.len());
        assert_eq!(back.surface, scene.surface);
        assert_eq!(
            render_headless_hash(&back),
            render_headless_hash(&scene),
            "a round-tripped scene renders identically"
        );
    }

    #[test]
    fn apply_patch_upsert_and_stale_base() {
        let mut scene = Scene::new(SurfaceSize::new(4, 3), dpi(), NodeId(0));
        let mut root = SceneNode::new(NodeId(0));
        root.bounds = RectF::new(0.0, 0.0, 4.0, 3.0);
        root.prims = vec![Prim::FillRect {
            rect: RectF::new(1.0, 1.0, 2.0, 1.0),
            paint: Paint::Solid(Color::rgba(0x10, 0x20, 0x30, 0xff)),
        }];

        let patch = ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: scene.frame_hash,
            surface: scene.surface,
            dpi: scene.dpi,
            edits: vec![NodeEdit::Upsert(root)],
        };
        let damage = scene.apply_patch(&patch).expect("apply on matching base");
        assert!(damage.dirty.contains(&NodeId(0)));
        assert_eq!(render_headless_hash(&scene), W002_FRAMEBUFFER_HASH);

        // A stale base_hash self-heals to StaleBase rather than corrupting.
        let stale = ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: scene.frame_hash.wrapping_add(1),
            surface: scene.surface,
            dpi: scene.dpi,
            edits: Vec::new(),
        };
        assert!(matches!(
            scene.apply_patch(&stale),
            Err(SceneError::StaleBase { .. })
        ));
    }

    #[test]
    fn content_equal_upsert_is_a_noop() {
        let mut scene = w002_scene();
        let resident = scene.get(NodeId(0)).expect("root").clone();
        let patch = ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: scene.frame_hash,
            surface: scene.surface,
            dpi: scene.dpi,
            edits: vec![NodeEdit::Upsert(resident)],
        };
        let damage = scene.apply_patch(&patch).expect("apply");
        assert!(
            damage.dirty.is_empty(),
            "re-upserting identical content produces no damage"
        );
    }

    /// Determinism invariant (c) for the incremental strategy (oxforms-rq5.2): a sequence of
    /// incremental patches that omits unchanged nodes (the kernel RETAINS them) reaches a
    /// resident scene byte-identical to a full rebuild of the same final state — both the
    /// frame hash and the framebuffer. Exercises show-hide and a paint-order shuffle, with
    /// NodeId stable throughout. This is what makes the VBA "Upsert only the invalidated
    /// controls" emission safe.
    #[test]
    fn incremental_show_hide_and_shuffle_reach_the_full_rebuild_scene() {
        let surf = SurfaceSize::new(20, 20);
        let red = Color::rgba(0xff, 0x00, 0x00, 0xff);
        let blue = Color::rgba(0x00, 0x00, 0xff, 0xff);
        let face = Color::rgba(0xf0, 0xf0, 0xf0, 0xff);
        let fill = |x: f32, y: f32, c: Color| Prim::FillRect {
            rect: RectF::new(x, y, 10.0, 10.0),
            paint: Paint::Solid(c),
        };
        let child = |id: u64, x: f32, y: f32, c: Color, visible: bool| {
            let mut n = SceneNode::new(NodeId(id));
            n.parent = Some(NodeId(0));
            n.bounds = RectF::new(x, y, 10.0, 10.0);
            n.visible = visible;
            n.prims = vec![fill(x, y, c)];
            n
        };
        let root = |children: Vec<NodeId>| {
            let mut r = SceneNode::new(NodeId(0));
            r.bounds = RectF::new(0.0, 0.0, 20.0, 20.0);
            r.children = children;
            r.prims = vec![fill(0.0, 0.0, face)];
            r
        };
        let patch = |base: u64, edits: Vec<NodeEdit>| ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: base,
            surface: surf,
            dpi: dpi(),
            edits,
        };
        // n1 and n2 overlap, so paint order (the root children list) changes the pixels.

        // Full rebuild of the FINAL state: children [2,1] (n1 on top), n2 hidden.
        let mut full = Scene::new(surf, dpi(), NodeId(0));
        full.apply_patch(&patch(
            full.frame_hash,
            vec![
                NodeEdit::Upsert(root(vec![NodeId(2), NodeId(1)])),
                NodeEdit::Upsert(child(1, 2.0, 2.0, red, true)),
                NodeEdit::Upsert(child(2, 5.0, 5.0, blue, false)),
            ],
        ))
        .expect("full rebuild");

        // Incremental path to the SAME final state, in three steps that each omit the
        // unchanged nodes (retained by the kernel):
        let mut incr = Scene::new(surf, dpi(), NodeId(0));
        // 1) initial: children [1,2], both visible.
        incr.apply_patch(&patch(
            incr.frame_hash,
            vec![
                NodeEdit::Upsert(root(vec![NodeId(1), NodeId(2)])),
                NodeEdit::Upsert(child(1, 2.0, 2.0, red, true)),
                NodeEdit::Upsert(child(2, 5.0, 5.0, blue, true)),
            ],
        ))
        .expect("initial");
        // 2) show-hide: re-emit ONLY n2 as hidden (root + n1 omitted → retained).
        incr.apply_patch(&patch(
            incr.frame_hash,
            vec![NodeEdit::Upsert(child(2, 5.0, 5.0, blue, false))],
        ))
        .expect("hide n2");
        // 3) shuffle: re-emit ONLY the root with reordered children (n1 + n2 omitted).
        incr.apply_patch(&patch(
            incr.frame_hash,
            vec![NodeEdit::Upsert(root(vec![NodeId(2), NodeId(1)]))],
        ))
        .expect("shuffle paint order");

        assert_eq!(
            incr.frame_hash, full.frame_hash,
            "incremental omit-and-retain reaches the full-rebuild resident frame hash"
        );
        assert_eq!(
            render_headless_hash(&incr),
            render_headless_hash(&full),
            "...and a byte-identical framebuffer"
        );
        assert_eq!(
            incr.nodes.len(),
            full.nodes.len(),
            "NodeId set is stable across show-hide + shuffle (no nodes added/lost)"
        );
    }

    #[test]
    fn pick_returns_topmost_by_z() {
        let hits = vec![
            HitNode {
                id: NodeId(1),
                bounds: RectF::new(0.0, 0.0, 10.0, 10.0),
                clip: None,
                transform: Affine::IDENTITY,
                z: 0,
                transparent: false,
            },
            HitNode {
                id: NodeId(2),
                bounds: RectF::new(2.0, 2.0, 4.0, 4.0),
                clip: None,
                transform: Affine::IDENTITY,
                z: 5,
                transparent: false,
            },
        ];
        assert_eq!(pick(&hits, PointF::new(3.0, 3.0)), Some(NodeId(2)));
        assert_eq!(pick(&hits, PointF::new(8.0, 8.0)), Some(NodeId(1)));
        assert_eq!(pick(&hits, PointF::new(20.0, 20.0)), None);
    }

    #[test]
    fn render_headless_report_counts_commands() {
        let report = render_headless_report(&w002_scene());
        assert_eq!(
            report.command_count, 1,
            "the W002 scene has one FillRect prim"
        );
        assert_eq!(report.width, 4);
        assert_eq!(report.height, 3);
        assert_eq!(report.framebuffer_hash, W002_FRAMEBUFFER_HASH);
    }

    #[test]
    fn node_edit_json_round_trips_every_variant() {
        // The wire path the VBA OxSceneBuilder drives: each NodeEdit shape must
        // survive a JSON round-trip, including the scalar-carrying Retain/Remove
        // that an internally tagged enum could not represent.
        let mut node = SceneNode::new(NodeId(7));
        node.parent = Some(NodeId(0));
        node.bounds = RectF::new(1.0, 2.0, 3.0, 4.0);
        node.prims = vec![
            Prim::FillRect {
                rect: RectF::new(0.0, 0.0, 3.0, 4.0),
                paint: Paint::Solid(Color::rgba(0xaa, 0xbb, 0xcc, 0xff)),
            },
            Prim::DrawEdge {
                rect: RectF::new(0.0, 0.0, 3.0, 4.0),
                effect: EdgeEffect::Sunken,
                border: EdgeBorder::ALL,
                light: Color::rgba(0xff, 0xff, 0xff, 0xff),
                shadow: Color::rgba(0x40, 0x40, 0x40, 0xff),
            },
        ];

        let edits = vec![
            NodeEdit::Upsert(node),
            NodeEdit::Retain(NodeId(7)),
            NodeEdit::Remove(NodeId(9)),
            NodeEdit::Reorder {
                id: NodeId(7),
                z: 3,
                parent: Some(NodeId(0)),
            },
        ];

        for edit in &edits {
            let json = serde_json::to_string(edit).expect("serialize NodeEdit");
            let back: NodeEdit = serde_json::from_str(&json).expect("deserialize NodeEdit");
            let reserialized = serde_json::to_string(&back).expect("reserialize NodeEdit");
            assert_eq!(json, reserialized, "NodeEdit JSON must round-trip stably");
        }

        // Spot-check the external tag shape the VBA encoder targets.
        assert_eq!(serde_json::to_string(&edits[1]).unwrap(), r#"{"retain":7}"#);
        assert_eq!(serde_json::to_string(&edits[2]).unwrap(), r#"{"remove":9}"#);
    }

    #[test]
    fn scene_patch_json_round_trips() {
        let scene = w002_scene();
        let node = scene.get(NodeId(0)).expect("root").clone();
        let patch = ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: 0,
            surface: scene.surface,
            dpi: scene.dpi,
            edits: vec![NodeEdit::Upsert(node), NodeEdit::Retain(NodeId(0))],
        };
        let json = serde_json::to_string(&patch).expect("serialize ScenePatch");
        let back: ScenePatch = serde_json::from_str(&json).expect("deserialize ScenePatch");
        assert_eq!(back.version, patch.version);
        assert_eq!(back.edits.len(), patch.edits.len());
        assert_eq!(
            serde_json::to_string(&back).unwrap(),
            json,
            "ScenePatch JSON must round-trip stably"
        );
    }

    /// A three-level tree (form, clipped frame, two controls) exercised through upserts, a
    /// remove and a reorder. Shared by the frozen reference-hash test and the equivalence
    /// tests for the cached hashes and subtree extents.
    fn nested_scene_and_edits() -> (Scene, Vec<Vec<NodeEdit>>) {
        let surf = SurfaceSize::new(200, 120);
        let fill = |x: f32, y: f32, w: f32, h: f32, g: u8| Prim::FillRect {
            rect: RectF::new(x, y, w, h),
            paint: Paint::Solid(Color::rgba(g, g, g, 0xff)),
        };
        let node = |id: u64, parent: Option<u64>, t: Affine, b: RectF, g: u8| {
            let mut n = SceneNode::new(NodeId(id));
            n.parent = parent.map(NodeId);
            n.transform = t;
            n.bounds = b;
            n.prims = vec![fill(b.x, b.y, b.w, b.h, g)];
            n
        };
        let mut root = node(
            0,
            None,
            Affine::IDENTITY,
            RectF::new(0.0, 0.0, 200.0, 120.0),
            0xf0,
        );
        root.children = vec![NodeId(1), NodeId(4)];
        let mut frame = node(
            1,
            Some(0),
            Affine::translate(10.0, 10.0),
            RectF::new(0.0, 0.0, 100.0, 60.0),
            0xe0,
        );
        frame.clip = Some(RectF::new(0.0, 0.0, 100.0, 60.0));
        frame.children = vec![NodeId(2), NodeId(3)];
        let a = node(
            2,
            Some(1),
            Affine::translate(5.0, 5.0),
            RectF::new(0.0, 0.0, 40.0, 20.0),
            0x40,
        );
        let b = node(
            3,
            Some(1),
            Affine::translate(60.0, 30.0),
            RectF::new(0.0, 0.0, 80.0, 40.0),
            0x80,
        );
        let c = node(
            4,
            Some(0),
            Affine {
                sx: 2.0,
                sy: 2.0,
                tx: 120.0,
                ty: 70.0,
            },
            RectF::new(0.0, 0.0, 30.0, 20.0),
            0x20,
        );
        let mut scene = Scene::new(surf, dpi(), NodeId(0));
        scene.nodes = vec![root.clone(), frame.clone(), a.clone(), b.clone(), c.clone()];
        scene.recompute_frame_hash();
        let mut a2 = a.clone();
        a2.prims = vec![fill(0.0, 0.0, 40.0, 20.0, 0x44)];
        let mut b2 = b.clone();
        b2.bounds = RectF::new(0.0, 0.0, 30.0, 40.0);
        let mut frame2 = frame.clone();
        frame2.transform = Affine::translate(20.0, 15.0);
        let edits = vec![
            vec![NodeEdit::Upsert(a2)],
            vec![NodeEdit::Upsert(b2)],
            vec![NodeEdit::Upsert(frame2)],
            vec![NodeEdit::Reorder {
                id: NodeId(3),
                z: 5,
                parent: Some(NodeId(1)),
            }],
            vec![NodeEdit::Remove(NodeId(4))],
        ];
        (scene, edits)
    }

    fn patch_of(scene: &Scene, edits: Vec<NodeEdit>) -> ScenePatch {
        ScenePatch {
            version: SCENE_PATCH_VERSION,
            base_hash: scene.frame_hash,
            surface: scene.surface,
            dpi: scene.dpi,
            edits,
        }
    }

    /// The frame hash is part of the patch protocol (a VBA-held token) and of the
    /// recorded references, so the cached roll-up must keep the original definition: these
    /// values were produced by the pre-cache implementation (every node rehashed on every
    /// patch) and must never change silently.
    #[test]
    fn frame_hash_reference_values_are_frozen() {
        let (mut scene, edits) = nested_scene_and_edits();
        let mut seen = vec![scene.frame_hash];
        let mut pixels = vec![render_headless_hash(&scene)];
        for e in edits {
            let p = patch_of(&scene, e);
            scene.apply_patch(&p).expect("patch");
            seen.push(scene.frame_hash);
            pixels.push(render_headless_hash(&scene));
        }
        assert_eq!(
            pixels,
            vec![
                7_316_733_686_325_339_941,
                11_111_204_120_509_294_885,
                11_111_204_120_509_294_885,
                17_114_001_911_948_414_245,
                17_114_001_911_948_414_245,
                4_214_390_393_762_385_189,
            ],
            "framebuffer hashes"
        );
        seen.push(w002_scene().frame_hash);
        assert_eq!(
            seen,
            vec![
                3_180_780_209_295_427_535,
                12_790_293_389_286_593_693,
                7_998_890_232_897_411_011,
                2_337_268_271_911_337_675,
                17_955_422_346_503_427_847,
                13_280_014_909_536_331_836,
                7_440_430_028_161_405_326,
            ],
            "frame hashes: start, after 5 patches, w002"
        );
    }

    /// The pre-cache damage walk, kept as the reference the optimized walk must equal:
    /// every node is visited and re-walks its ancestor chain.
    fn reference_render_damage(
        scene: &Scene,
        id: NodeId,
        sink: &mut dyn PrimSink,
        damage: &DamageSet,
    ) {
        let Some(node) = scene.get(id) else { return };
        if !node.visible {
            return;
        }
        sink.push_transform(node.transform);
        if let Some(clip) = node.clip {
            sink.push_clip(clip);
        }
        let abs = scene.absolute_transform(id).apply_rect(node.bounds);
        if node.bounds.is_empty() || damage.covers(abs) {
            for prim in &node.prims {
                sink.draw(prim);
            }
        }
        for child in &node.children {
            reference_render_damage(scene, *child, sink, damage);
        }
        if node.clip.is_some() {
            sink.pop_clip();
        }
        sink.pop_transform();
    }

    fn damage_of(rects: &[RectF]) -> DamageSet {
        let mut d = DamageSet::default();
        for (i, r) in rects.iter().enumerate() {
            d.add(NodeId(i as u64), *r);
        }
        d
    }

    /// Skipping subtrees by cached extent must not change a single pixel or draw command
    /// against the visit-everything walk, for damage anywhere over the nested scene before
    /// and after each kind of edit.
    #[test]
    fn extent_skipping_equals_the_visit_everything_walk() {
        let (mut scene, edits) = nested_scene_and_edits();
        let mut stages = vec![scene.clone()];
        for e in edits {
            let p = patch_of(&scene, e);
            scene.apply_patch(&p).expect("patch");
            stages.push(scene.clone());
        }
        let mut rects = Vec::new();
        for x in (0..200).step_by(29) {
            for y in (0..120).step_by(23) {
                for (w, h) in [(1.0, 1.0), (9.0, 7.0), (60.0, 40.0)] {
                    rects.push(RectF::new(x as f32, y as f32, w, h));
                }
            }
        }
        for (n, stage) in stages.iter().enumerate() {
            for r in &rects {
                let d = damage_of(&[*r]);
                let mut a = HeadlessSink::new(stage.surface);
                render_damage(stage, &mut a, &d);
                let mut b = HeadlessSink::new(stage.surface);
                reference_render_damage(stage, stage.root, &mut b, &d);
                // A draw the visit-everything walk issues only to have its sink clip discard
                // it (a child outside its frame's clip) is no longer issued, so the command
                // count may only go down; the pixels must be identical.
                assert!(
                    a.command_count() <= b.command_count(),
                    "stage {n} rect {r:?}"
                );
                // The headless sink repaints whole nodes with no per-rect device clip (the
                // raster backend adds one), so only the pixels inside the damage rect are
                // the contract.
                let (pa, pb) = (a.into_pixels(), b.into_pixels());
                let width = stage.surface.width as usize;
                let (x0, y0) = (r.x.floor() as usize, r.y.floor() as usize);
                let (x1, y1) = (
                    ((r.x + r.w).ceil() as usize).min(width),
                    ((r.y + r.h).ceil() as usize).min(stage.surface.height as usize),
                );
                for y in y0..y1 {
                    let (lo, hi) = ((y * width + x0) * 4, (y * width + x1) * 4);
                    assert_eq!(pa[lo..hi], pb[lo..hi], "stage {n} rect {r:?} row {y}");
                }
            }
        }
    }

    /// A subtree away from the damage is not visited at all: a counting sink sees no draw
    /// and no transform push for it.
    #[test]
    fn render_damage_does_not_visit_a_subtree_that_misses_the_damage() {
        #[derive(Default)]
        struct Counting {
            pushes: usize,
            draws: usize,
        }
        impl PrimSink for Counting {
            fn push_transform(&mut self, _t: Affine) {
                self.pushes += 1;
            }
            fn pop_transform(&mut self) {}
            fn push_clip(&mut self, _rect: RectF) {}
            fn pop_clip(&mut self) {}
            fn draw(&mut self, _prim: &Prim) {
                self.draws += 1;
            }
        }
        let (scene, _) = nested_scene_and_edits();
        // Damage in the empty bottom-right corner touches the root only.
        let mut c = Counting::default();
        render_damage(
            &scene,
            &mut c,
            &damage_of(&[RectF::new(190.0, 110.0, 5.0, 5.0)]),
        );
        assert_eq!(c.pushes, 1, "only the root is entered");
        // Damage inside control 2 enters root, frame, and control 2 (and the frame's other
        // child is visited because it shares the frame's extent, but draws nothing).
        let mut c = Counting::default();
        render_damage(
            &scene,
            &mut c,
            &damage_of(&[RectF::new(16.0, 16.0, 3.0, 3.0)]),
        );
        assert!(
            c.pushes <= 4 && c.draws >= 3,
            "pushes {} draws {}",
            c.pushes,
            c.draws
        );
    }

    /// The caches an incremental patch maintains must equal the ones a from-scratch rebuild
    /// produces, after every kind of edit (the stale-cache failure would be a missed repaint
    /// or a wrong stale-base answer).
    #[test]
    fn incremental_caches_equal_a_rebuild_after_every_edit() {
        let (mut scene, edits) = nested_scene_and_edits();
        for e in edits {
            let p = patch_of(&scene, e);
            scene.apply_patch(&p).expect("patch");
            let mut fresh = scene.clone();
            fresh.recompute_frame_hash();
            assert_eq!(scene.frame_hash, fresh.frame_hash);
            assert_eq!(scene.hash_cache, fresh.hash_cache);
            assert_eq!(scene.extent_cache, fresh.extent_cache);
        }
    }

    /// A node moved by a patch carries its subtree's extent with it, and damage reaches
    /// the new place.
    #[test]
    fn moving_a_container_updates_the_extents_of_its_ancestors() {
        let (mut scene, _) = nested_scene_and_edits();
        let before = scene.subtree_extent(NodeId(0)).expect("root extent");
        let mut frame = scene.get(NodeId(1)).expect("frame").clone();
        frame.transform = Affine::translate(150.0, 90.0);
        let p = patch_of(&scene, vec![NodeEdit::Upsert(frame)]);
        scene.apply_patch(&p).expect("patch");
        let after = scene.subtree_extent(NodeId(0)).expect("root extent");
        assert!(
            after.x + after.w >= before.x + before.w,
            "{before:?} -> {after:?}"
        );
        let mut fresh = scene.clone();
        fresh.recompute_frame_hash();
        assert_eq!(scene.extent_cache, fresh.extent_cache);
    }
}
