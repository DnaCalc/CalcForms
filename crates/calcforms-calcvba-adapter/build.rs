//! Compiles the VBA libraries, so that a program that shows forms does not do it again at every start.

#[path = "src/library.rs"]
mod library;

use calcvba_host::{portability::Mode, Module};
use calcvba_symbol::manifest::SymbolProjectManifest;
use std::{env, fs, path::Path};

fn main() {
    println!("cargo:rerun-if-changed=../../vba/calcforms");
    println!("cargo:rerun-if-changed=../../vba/extra");
    println!("cargo:rerun-if-changed=../../vba/refedit");
    println!("cargo:rerun-if-changed=src/library.rs");
    println!("cargo:rerun-if-changed=build.rs");
    compile("library", &library::project());
    compile("extra", &library::extra_project());
    compile("refedit", &library::refedit_project());
}

/// Writes `<name>.image`, the compiled project, and `<name>.txt`, its declarations.
fn compile(name: &str, project: &SymbolProjectManifest) {
    let image = Module::load_project_with_portability(
        project,
        &calcvba_symbol::CatalogTypeLibResolver,
        Mode::WindowsFaithful,
    )
    .and_then(|module| module.to_image())
    .unwrap_or_else(|error| panic!("{} does not compile: {error}", project.project_name));
    let out = env::var_os("OUT_DIR").expect("cargo sets OUT_DIR");
    let out = Path::new(&out);
    fs::write(out.join(format!("{name}.image")), image).expect("write the compiled library");
    let declarations: Vec<String> = project
        .modules
        .iter()
        .map(|module| declarations(&module.source))
        .collect();
    fs::write(out.join(format!("{name}.txt")), declarations.join("\0"))
        .expect("write the library's declarations");
}

/// `source` without comments, private procedures and the code of the others. The library writes
/// each procedure's first line, its code and its `End` on lines of their own.
fn declarations(source: &str) -> String {
    let mut out = String::new();
    // In a procedure: whether another project can see it, and whether its first line goes on.
    let mut procedure: Option<(bool, bool)> = None;
    for line in source.lines() {
        let words: Vec<String> = line
            .split_whitespace()
            .map(str::to_ascii_lowercase)
            .collect();
        let word = |at: usize| words.get(at).map_or("", String::as_str);
        let goes_on = line.trim_end().ends_with(" _");
        let keep = match procedure {
            Some((visible, true)) => {
                procedure = Some((visible, goes_on));
                visible
            }
            Some((visible, false)) => {
                let end = word(0) == "end" && matches!(word(1), "sub" | "function" | "property");
                if end {
                    procedure = None;
                }
                visible && (end || word(0) == "attribute")
            }
            None => {
                let scope = words
                    .iter()
                    .take_while(|word| {
                        matches!(word.as_str(), "public" | "private" | "friend" | "static")
                    })
                    .count();
                if matches!(word(scope), "sub" | "function" | "property") {
                    let visible = !words[..scope]
                        .iter()
                        .any(|word| word == "private" || word == "friend");
                    procedure = Some((visible, goes_on));
                    visible
                } else {
                    !words.is_empty() && !word(0).starts_with('\'')
                }
            }
        };
        if keep {
            out.push_str(line);
            out.push('\n');
        }
    }
    out
}
