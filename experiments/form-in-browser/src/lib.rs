//! Trial: a UserForm of a real workbook on a page. The macro waits at `Show`, and at a message of
//! one of the form's handlers, until the person answers.

use calcforms_calcvba_adapter::office::WorkbookForm;
use calcforms_calcvba_adapter::session::{FormInput, FormSession, Prompt, Reply, Step};
use calcforms_pal_web::{paint, CanvasShaper};
use calcvba_symbol::manifest::{ModuleAttributes, ModuleKind, ModuleUnit};
use serde_json::json;
use std::sync::Arc;
use wasm_bindgen::prelude::*;
use web_sys::CanvasRenderingContext2d as Canvas;

/// A workbook with one of its forms, and a module of the page's own whose macro shows the form.
#[wasm_bindgen]
pub struct Workbook {
    session: FormSession,
    canvas: Canvas,
}

/// The step as the page reads it.
fn told(step: Result<Step, String>) -> Result<String, String> {
    let step = match step? {
        Step::Returned(value) => json!({
            "returned": value.as_bstr().map(|text| text.to_string()),
        }),
        Step::Form(form) => json!({
            "form": form.name, "caption": form.caption, "width": form.width, "height": form.height,
        }),
        Step::Prompt(Prompt::MsgBox {
            text,
            title,
            buttons,
        }) => json!({ "message": text, "title": title, "buttons": buttons }),
        Step::Prompt(Prompt::InputBox {
            text,
            title,
            default,
        }) => json!({ "ask": text, "title": title, "default": default }),
    };
    Ok(step.to_string())
}

#[wasm_bindgen]
impl Workbook {
    #[wasm_bindgen(constructor)]
    /// Without `own_code` only the form's controls are used: this page has no workbook for macros
    /// that need one.
    pub fn new(
        canvas: Canvas,
        file: &[u8],
        form: &str,
        own_code: bool,
        code: &str,
    ) -> Result<Workbook, String> {
        std::panic::set_hook(Box::new(|info| wasm_bindgen::throw_str(&info.to_string())));
        let mut form = WorkbookForm::read(file, form)?;
        if !own_code {
            form.original_source.clear();
            form.project_modules.clear();
        }
        form.project_modules.push(ModuleUnit {
            module_name: "PageMacro".into(),
            module_kind: ModuleKind::Procedural,
            attributes: ModuleAttributes::named("PageMacro"),
            source: code.into(),
        });
        let session = FormSession::new(&form, Arc::new(CanvasShaper::new(canvas.clone())))?;
        Ok(Self { session, canvas })
    }
    pub fn run(&self, macro_name: &str) -> Result<String, String> {
        told(self.session.start("PageMacro", macro_name))
    }
    pub fn key(&self, kind: &str, code: i16, shift: i16) -> Result<String, String> {
        told(self.session.input(FormInput::Key { kind, code, shift }))
    }
    pub fn text(&self, text: &str) -> Result<String, String> {
        told(self.session.input(FormInput::Text(text)))
    }
    pub fn mouse(
        &self,
        kind: &str,
        x: f64,
        y: f64,
        button: i16,
        shift: i16,
    ) -> Result<String, String> {
        told(self.session.input(FormInput::Mouse {
            kind,
            x: x as i32,
            y: y as i32,
            button,
            shift,
        }))
    }
    pub fn close(&self) -> Result<String, String> {
        told(self.session.input(FormInput::Close))
    }
    pub fn answer_button(&self, button: i32) -> Result<String, String> {
        told(self.session.answer(Reply::Button(button)))
    }
    pub fn answer_text(&self, text: String) -> Result<String, String> {
        told(self.session.answer(Reply::Text(text)))
    }
    pub fn focus(&self) -> Result<String, String> {
        self.session.focus()
    }
    pub fn accessibility(&self) -> Result<String, String> {
        self.session.accessibility()
    }
    /// The result of a public method of the open form.
    pub fn call(&self, member: &str) -> Result<String, String> {
        self.session.call(member, None)
    }
    /// Draws the open form at `scale` device pixels to a point.
    pub fn paint(&self, scale: f64) -> Result<(), String> {
        let scene = self.session.surface().snapshot()?.scene;
        paint(
            &self.canvas,
            &scene.ok_or("the form has drawn nothing")?,
            scale,
        );
        Ok(())
    }
}
