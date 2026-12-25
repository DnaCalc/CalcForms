//! Desktop transport for the same VBA project as the embedded surface.
use crate::Pair;
use calcforms_designer::{Designer, Result};
use calcforms_designer_page::{editor::Editor, Studio};
use calcforms_pal::{scene::Scene, *};
use calcforms_pal_win::{run_scene_window, WindowOptions, WindowSignal};
use std::{sync::mpsc, time::Instant};

fn mods(m: KeyboardModifiers) -> i32 {
    i32::from(m.shift) + 2 * i32::from(m.control || m.meta) + 4 * i32::from(m.alt)
}
fn key(k: &KeyCode) -> String {
    match k {
        KeyCode::Function(v) => format!("F{v}"),
        KeyCode::Character(t) => t.to_owned(),
        _ => format!("{k:?}"),
    }
}
struct Desktop {
    editor: Editor,
    pair: Pair,
    scale: f64,
    previous: Option<(Instant, f64, f64)>,
    clipboard: String,
    quit: bool,
}
impl Desktop {
    fn dispatch(&mut self, event: &UiEvent) -> Result<Option<Scene>> {
        let e = &mut self.editor;
        let update = match &event.kind {
            UiEventKind::MouseWheel(m) => {
                let Some(p) = m.coordinates.client_pixels else {
                    return Ok(None);
                };
                let distance = match m.delta_unit {
                    WheelDeltaUnit::Pixels => m.delta_y / self.scale,
                    _ => m.delta_y * 36.,
                };
                e.input(
                    "wheel",
                    p.x / self.scale,
                    p.y / self.scale,
                    mods(m.modifiers),
                    &(-distance).to_string(),
                )?
            }
            UiEventKind::MouseMove(m) => {
                let Some(p) = m.coordinates.client_pixels else {
                    return Ok(None);
                };
                if !m.buttons_down.left {
                    return Ok(None);
                }
                e.input(
                    "move",
                    p.x / self.scale,
                    p.y / self.scale,
                    mods(m.modifiers),
                    "",
                )?
            }
            UiEventKind::MouseDown(m) | UiEventKind::MouseUp(m) => {
                let Some(p) = m.coordinates.client_pixels else {
                    return Ok(None);
                };
                let (x, y) = (p.x / self.scale, p.y / self.scale);
                let mut what = "up";
                if matches!(event.kind, UiEventKind::MouseDown(_)) {
                    let twice = self.previous.is_some_and(|(time, a, b)| {
                        time.elapsed().as_millis() < 450 && (x - a).abs() + (y - b).abs() < 4.
                    });
                    self.previous = if twice {
                        None
                    } else {
                        Some((Instant::now(), x, y))
                    };
                    what = if m.button == MouseButton::Right {
                        "context"
                    } else if twice {
                        "double"
                    } else {
                        "down"
                    };
                }
                e.input(what, x, y, mods(m.modifiers), "")?
            }
            UiEventKind::Resize(r) => {
                let Some(p) = r.client_size else {
                    return Ok(None);
                };
                if p.width < 1. || p.height < 1. {
                    return Ok(None);
                }
                self.scale = r.dpi.map_or(96., |d| d.dpi_x) / 72.;
                let w = (p.width / self.scale).max(520.);
                let h = (p.height / self.scale).max(270.);
                self.scale = (p.width / w).min(p.height / h);
                e.viewport(w, h)?;
                "all".into()
            }
            UiEventKind::KeyDown(k) => e.input("key", 0., 0., mods(k.modifiers), &key(&k.key))?,
            UiEventKind::CharacterInput(c) => {
                e.input("text", 0., 0., mods(c.modifiers), &c.text)?
            }
            UiEventKind::CloseRequest(_) => e.input("close", 0., 0., 0, "")?,
            _ => return Ok(None),
        };
        let mut quit = false;
        while !e.events.is_empty() {
            for message in std::mem::take(&mut e.events) {
                match message["type"].as_str().unwrap_or("") {
                    "quit" => quit = true,
                    "write" => {
                        self.pair.save(&mut e.document)?;
                        e.saved()?;
                        e.notice(&format!("Saved {}", self.pair.paths[0].display()))?;
                    }
                    "picture" => {
                        #[cfg(windows)]
                        if let Some(file) = rfd::FileDialog::new()
                            .add_filter("Picture", &["bmp", "gif", "jpg", "jpeg", "ico", "png"])
                            .pick_file()
                        {
                            let meta = file.metadata().map_err(|e| e.to_string())?;
                            if !meta.is_file() || meta.len() > 16_000_000 {
                                return Err("Choose an image up to 16 MB".into());
                            }
                            e.picture(std::fs::read(file).map_err(|e| e.to_string())?)?;
                        }
                        #[cfg(not(windows))]
                        e.notice("Picture picker currently requires Windows or an embedded host")?;
                    }
                    "copy" => {
                        self.clipboard = message["text"].as_str().unwrap_or("").into();
                        #[cfg(windows)]
                        clipboard_win::set_clipboard_string(&self.clipboard)
                            .map_err(|err| err.to_string())?;
                    }
                    "paste" => {
                        let text = calcforms_pal_win::read_clipboard_text()
                            .unwrap_or_else(|| self.clipboard.clone());
                        e.input("paste", 0., 0., 0, &text)?;
                    }
                    _ => {}
                }
            }
        }
        if quit {
            self.quit = true;
            return Ok(None);
        }
        if update.is_empty() {
            return Ok(None);
        }
        e.scene(update == "overlay").map(Some)
    }
}
pub fn open(pair: Pair, d: Designer) -> Result<()> {
    let title = format!("{}  -  CalcForms Designer", pair.paths[0].display());
    let (fonts, shaper) = crate::draw::fonts()?;
    // winit owns the main thread. Keep the interpreter and the document together
    // on a thread with space for nested VBA calls.
    let (tx, rx) = mpsc::sync_channel::<UiEvent>(0);
    let (reply, output) = mpsc::sync_channel::<Result<Option<Scene>>>(0);
    let worker = std::thread::Builder::new()
        .stack_size(32 * 1024 * 1024)
        .spawn(move || {
            let start = || -> Result<Desktop> {
                let studio = Studio::new(shaper)?;
                let mut editor = Editor::new(studio, d, false)?;
                editor.export_name(&pair.paths[0].display().to_string())?;
                if let Some(reason) = pair.read_only.as_deref() {
                    editor.read_only(reason)?;
                }
                editor.viewport(960., 600.)?;
                Ok(Desktop {
                    editor,
                    pair,
                    scale: 4. / 3.,
                    previous: None,
                    quit: false,
                    clipboard: String::new(),
                })
            };
            let mut app = match start() {
                Ok(a) => a,
                Err(e) => {
                    let _ = reply.send(Err(e));
                    return;
                }
            };
            if reply.send(app.editor.scene(false).map(Some)).is_err() {
                return;
            }
            for event in rx {
                let res = app.dispatch(&event).or_else(|err| {
                    app.editor.error(&err)?;
                    app.editor.scene(false).map(Some)
                });
                if app.quit {
                    break;
                }
                if reply.send(res).is_err() {
                    break;
                }
            }
        })
        .map_err(|e| e.to_string())?;
    let first = output
        .recv()
        .map_err(|e| e.to_string())??
        .ok_or("missing initial scene")?;
    let mut failure = None;
    let result = run_scene_window(
        WindowOptions::new(title, 1280., 800.),
        first,
        fonts,
        |ev, scene| {
            if tx.send(ev.clone()).is_err() {
                failure = Some("VBA thread stopped".into());
                return WindowSignal::Close;
            }
            match output.recv() {
                Ok(Ok(Some(next))) => {
                    *scene = next;
                    WindowSignal::Redraw
                }
                Ok(Ok(None)) => WindowSignal::Ignore,
                Ok(Err(e)) => {
                    failure = Some(e);
                    WindowSignal::Close
                }
                Err(_) => WindowSignal::Close,
            }
        },
    );
    drop(tx);
    worker.join().map_err(|_| "VBA thread failed")?;
    if let Some(e) = failure {
        return Err(e);
    }
    result.map_err(|e| format!("{e:?}"))
}
