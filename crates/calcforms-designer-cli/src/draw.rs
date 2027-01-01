use calcforms_designer::{Designer, Result};
use calcforms_designer_page::{client, Studio};
use calcforms_pal::scene::{FontFace, FontId, TextKey, TextRun, TextShaper};
use calcforms_pal_win::{load_ui_font, render_scene_to_png, AbGlyphShaper, FontTable};
use std::{path::Path, sync::Arc};

fn draw_inner(d: &Designer, path: &Path, scale: f64) -> Result<()> {
    let (w, h) = client(d)?;
    let pixels = scale * 96. / 72.;
    if !(0.1..=8.).contains(&scale) || w * h * pixels * pixels > 32_000_000. {
        return Err("image too large or invalid scale".into());
    }
    let (fonts, shaper) = fonts()?;
    let mut studio = Studio::new(shaper)?;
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

pub fn snapshot(d: Designer, path: &Path) -> Result<()> {
    std::thread::scope(|scope| {
        std::thread::Builder::new()
            .stack_size(32 * 1024 * 1024)
            .spawn_scoped(scope, move || {
                let (fonts, shaper) = fonts()?;
                let studio = Studio::new(shaper)?;
                let mut editor = calcforms_designer_page::editor::Editor::new(studio, d, false)?;
                editor.viewport(975., 638.)?;
                let scene = editor.scene(false)?;
                render_scene_to_png(&scene, 1300, 850, &fonts, path)
            })
            .map_err(|e| e.to_string())?
            .join()
            .map_err(|_| "designer failed")?
    })
}

#[derive(Debug)]
pub struct Faces(Vec<AbGlyphShaper>);
impl TextShaper for Faces {
    fn shape(&self, key: &TextKey, text: &str) -> TextRun {
        if let Some(face) = self.0.iter().find(|face| face.font_id() == key.font) {
            return face.shape(key, text);
        }
        let mut fallback = key.clone();
        fallback.font = FontId(1);
        self.0[0].shape(&fallback, text)
    }
}
pub fn fonts() -> Result<(FontTable, Arc<Faces>)> {
    let mut table = FontTable::new();
    let mut faces = vec![];
    let default = load_ui_font().map_err(|e| e.to_string())?;
    for family in [
        "Tahoma",
        "Segoe UI",
        "Arial",
        "Calibri",
        "Verdana",
        "Microsoft Sans Serif",
        "Times New Roman",
        "Courier New",
    ] {
        let font =
            calcforms_pal_win::load_ui_font_family(family).unwrap_or_else(|_| default.clone());
        for style in 0..16 {
            let id = FontFace::id(family, style);
            table.add(id, font.clone());
            faces.push(AbGlyphShaper::new(id, font.clone()));
        }
    }
    Ok((table, Arc::new(Faces(faces))))
}

#[cfg(test)]
mod tests {
    use super::*;
    use calcforms_designer::{blank, Result};
    use calcforms_designer_page::editor::Editor;
    use serde_json::json;

    fn input(e: &mut Editor, kind: &str, x: f64, y: f64, shift: i32, text: &str) -> Result<()> {
        let mode = e
            .input(kind, x * 0.75, y * 0.75, shift, text)
            .map_err(|err| format!("{kind} {x} {y} {text} : {err}"))?;
        if !mode.is_empty() {
            e.scene(mode == "overlay")?;
        }
        Ok(())
    }
    fn draw(e: &mut Editor, y: f64, a: f64, b: f64, c: f64, d: f64) -> Result<()> {
        input(e, "down", 55., y, 0, "")?;
        input(e, "up", 55., y, 0, "")?;
        input(e, "down", a, b, 0, "")?;
        input(e, "move", c, d, 0, "")?;
        input(e, "up", c, d, 0, "")
    }
    /// Drawing needs the fonts of Windows. Without them the tests say so; on Windows they fail.
    fn no_fonts() -> bool {
        match load_ui_font() {
            Err(error) if !cfg!(windows) => {
                eprintln!("SKIPPED: the designer draws with the fonts of Windows, and this machine has none ({error})");
                true
            }
            _ => false,
        }
    }
    fn exercise() -> Result<()> {
        let d = Designer::new(blank("TestForm", 410., 300.)?);
        let original = d.file.encode()?;
        let (_, shaper) = fonts()?;
        let mut e = Editor::new(Studio::new(shaper)?, d, false)?;
        e.viewport(975., 638.)?;
        e.scene(false)?;
        assert!(e.accessibility()?.as_array().unwrap().len() > 20);
        draw(&mut e, 389., 250., 180., 540., 380.)?;
        draw(&mut e, 320., 268., 215., 420., 242.)?;
        assert_eq!(e.document.show()?["controls"][1]["parent"], "Frame1");
        input(&mut e, "key", 0., 0., 0, "F2")?;
        input(&mut e, "text", 0., 0., 0, "Collect")?;
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        assert_eq!(e.document.show()?["controls"][1]["Name"], "Collect");
        input(&mut e, "key", 0., 0., 0, "F4")?;
        input(&mut e, "key", 0., 0., 0, "Escape")?;
        input(&mut e, "key", 0., 0., 0, "ArrowRight")?;
        // Creating a Frame allocates a new CFB storage with a current timestamp.
        // Compare the entire in-memory record tree on redo and the exact input bytes on undo.
        let after = e.document.file.clone();
        for _ in 0..4 {
            input(&mut e, "key", 0., 0., 2, "z")?
        }
        assert_eq!(e.document.file.encode()?, original);
        for _ in 0..4 {
            input(&mut e, "key", 0., 0., 2, "y")?
        }
        assert_eq!(e.document.file, after);
        let (frm, frx) = e.document.file.encode()?;
        let reopened = Designer::new(calcforms_formfile::FormFile::open(&frm, &frx, false)?);
        assert_eq!(reopened.show()?, e.document.show()?);
        e.host(&json!({"type":"select","names":["Collect"]}))?;
        input(&mut e, "key", 0., 0., 4, "v")?;
        input(&mut e, "key", 0., 0., 0, "ArrowDown")?;
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        assert!(e
            .accessibility()?
            .as_array()
            .unwrap()
            .iter()
            .any(|n| n["label"].as_str().unwrap_or("").starts_with("MoveUp")));
        input(&mut e, "key", 0., 0., 0, "Escape")?;
        input(&mut e, "key", 0., 0., 0, "F4")?;
        input(&mut e, "key", 0., 0., 0, "f")?;
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        assert!(e
            .accessibility()?
            .as_array()
            .unwrap()
            .iter()
            .any(|n| n["label"].as_str().unwrap_or("").starts_with("Family ")));
        input(&mut e, "key", 0., 0., 0, "Tab")?;
        input(&mut e, "text", 0., 0., 0, "12")?;
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        assert!(e.document.show()?["controls"][1]["Font"]
            .as_str()
            .unwrap()
            .starts_with("12 "));

        input(&mut e, "key", 0., 0., 0, "F4")?;
        input(&mut e, "key", 0., 0., 0, "b")?;
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        input(&mut e, "key", 0., 0., 0, "ArrowRight")?;
        input(&mut e, "key", 0., 0., 0, "ArrowRight")?;
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        assert_eq!(e.document.show()?["controls"][1]["BackColor"], 255);
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        let header = &e.document.file.header;
        let (_, line) = header
            .procedures()
            .find(|(name, _)| *name == "Collect_Click")
            .unwrap();
        assert_eq!(
            String::from_utf8(header.encode()?)
                .unwrap()
                .lines()
                .nth(line - 1),
            Some("Private Sub Collect_Click()")
        );
        input(&mut e, "close", 0., 0., 0, "")?;
        input(&mut e, "key", 0., 0., 0, "Enter")?;
        assert!(e.events.iter().any(|m| m["type"] == "write"));
        assert!(!e.events.iter().any(|m| m["type"] == "quit"));
        e.saved()?;
        assert!(e.events.iter().any(|m| m["type"] == "quit"));
        Ok(())
    }
    #[test]
    fn vba_editor_accepts_desktop_input() {
        if no_fonts() {
            return;
        }
        std::thread::Builder::new()
            .stack_size(32 * 1024 * 1024)
            .spawn(exercise)
            .unwrap()
            .join()
            .unwrap()
            .unwrap();
    }

    #[test]
    fn live_and_reopened_pixels_match() {
        if no_fonts() {
            return;
        }
        std::thread::Builder::new()
            .stack_size(32 * 1024 * 1024)
            .spawn(compare_pixels)
            .unwrap()
            .join()
            .unwrap()
            .unwrap();
    }
    fn compare_pixels() -> Result<()> {
        use calcforms_formfile::FormFile;
        use calcforms_pal_win::render_scene_to_rgba;
        let mut d = Designer::new(FormFile::open(
            include_bytes!("../../calcforms-formfile/templates/Samples.frm"),
            include_bytes!("../../calcforms-formfile/templates/Samples.frx"),
            false,
        )?);
        let (table, shaper) = fonts()?;
        let mut live = Studio::new(shaper.clone())?;
        let before = live.draw(&d)?;
        d.file.header.code.push_str("\r\nPrivate Sub UserForm_Initialize()\r\nLabel1.Caption = \"Do not execute\"\r\nEnd Sub\r\n");
        d.command(&json!([
            {"op":"move","name":"Label1","left":24,"top":24},
            {"op":"set","name":"Label1","property":"Caption","value":"New label"},
            {"op":"move","name":"CommandButton1","left":120,"top":96},
            {"op":"set","name":"CommandButton1","property":"BackColor","value":255}
        ]))?;
        let edited = live.draw(&d)?;
        let (frm, frx) = d.file.encode()?;
        let reopened =
            Studio::new(shaper)?.draw(&Designer::new(FormFile::open(&frm, &frx, false)?))?;
        let (w, h) = client(&d)?;
        for scale in [1., 1.5] {
            let pixels = |scene: &_| {
                render_scene_to_rgba(
                    scene,
                    (w * scale * 4. / 3.).ceil() as u32,
                    (h * scale * 4. / 3.).ceil() as u32,
                    &table,
                )
            };
            let image = pixels(&edited);
            assert!(image != pixels(&before), "unchanged display at {scale}");
            assert!(
                image == pixels(&reopened),
                "different pixels after reopening at {scale}"
            );
        }
        Ok(())
    }
}
