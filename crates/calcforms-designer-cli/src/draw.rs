use calcforms_designer::{Designer, Result};
use calcforms_designer_page::{client, Studio};
use calcforms_pal_win::{load_ui_font, render_scene_to_png, AbGlyphShaper, FontTable};
use std::{path::Path, sync::Arc};

fn draw_inner(d: &Designer, path: &Path, scale: f64) -> Result<()> {
    let (w, h) = client(d)?;
    let pixels = scale * 96. / 72.;
    if !(0.1..=8.).contains(&scale) || w * h * pixels * pixels > 32_000_000. {
        return Err("image too large or invalid scale".into());
    }
    let font = load_ui_font().map_err(|e| e.to_string())?;
    let id = calcforms_pal::scene::FontId(1);
    let mut fonts = FontTable::new();
    fonts.add(id, font.clone());
    let mut studio = Studio::new(Arc::new(AbGlyphShaper::new(id, font)))?;
    let scene = studio.draw(d)?;
    render_scene_to_png(
        &scene,
        (w * pixels).ceil() as u32,
        (h * pixels).ceil() as u32,
        &fonts,
        path,
    )
}

pub fn draw(d: &Designer, path: &Path, scale: f64) -> Result<()> {
    std::thread::scope(|scope| {
        std::thread::Builder::new()
            .stack_size(32 * 1024 * 1024)
            .spawn_scoped(scope, || draw_inner(d, path, scale))
            .map_err(|e| e.to_string())?
            .join()
            .map_err(|_| "drawing failed")?
    })
}
