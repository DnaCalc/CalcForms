mod draw;
mod files;
mod native;
mod server;
use calcforms_designer::{blank, Designer, Result};
use files::Pair;
use serde_json::{json, Value};
use std::path::Path;

fn run(args: &[String]) -> Result<()> {
    let usage="calcforms-designer new|open|serve|snapshot|draw|show|check|apply Form.frm [edits.json] [--out Other.frm] [--size 240x180] [--utf8]";
    let [op, name, rest @ ..] = args else {
        return Err(usage.into());
    };
    let path = Path::new(name);
    let flag = |key: &str| rest.windows(2).find(|a| a[0] == key).map(|a| a[1].as_str());
    let dir = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let project = rest.iter().any(|v| v == "--utf8")
        || dir.read_dir().is_ok_and(|mut entries| {
            entries.any(|item| {
                item.is_ok_and(|entry| {
                    entry
                        .path()
                        .extension()
                        .is_some_and(|e| e.eq_ignore_ascii_case("basproj"))
                })
            })
        });
    if op == "new" {
        let (w, h) = flag("--size")
            .unwrap_or("240x180")
            .split_once('x')
            .ok_or("use WIDTHxHEIGHT")?;
        let form = blank(
            path.file_stem()
                .and_then(|s| s.to_str())
                .ok_or("invalid name")?,
            w.parse().map_err(|_| "invalid width")?,
            h.parse().map_err(|_| "invalid height")?,
        )?;
        return Pair::new(path, project)?.save(&mut Designer::new(form));
    }
    let (mut pair, mut d) = Pair::load(path, project)?;
    match op.as_str() {
        "open" => native::open(pair, d)?,
        "serve" => server::serve(pair, d, rest.iter().any(|v| v == "--host"))?,
        "snapshot" => draw::snapshot(d, Path::new(rest.first().ok_or(usage)?))?,
        "show" => println!(
            "{}",
            serde_json::to_string_pretty(&d.show()?).map_err(|e| e.to_string())?
        ),
        "check" => {
            d.show()?;
            println!("[]")
        }
        "draw" => draw::draw(
            &d,
            Path::new(rest.first().ok_or(usage)?),
            flag("--scale")
                .unwrap_or("1")
                .parse()
                .map_err(|_| "invalid scale")?,
        )?,
        "apply" => {
            let bytes = std::fs::read(rest.first().ok_or(usage)?).map_err(|e| e.to_string())?;
            let commands: Value = serde_json::from_slice(&bytes).map_err(|e| e.to_string())?;
            if let Some(out) = flag("--out") {
                pair = Pair::new(Path::new(out), project)?
            }
            for cmd in commands
                .as_array()
                .ok_or("expected a JSON array of commands")?
            {
                d.command(cmd)?
            }
            pair.save(&mut d)?;
        }
        _ => return Err(usage.into()),
    }
    Ok(())
}
fn main() {
    let args: Vec<_> = std::env::args().skip(1).collect();
    if let Err(e) = run(&args) {
        if args.first().is_some_and(|s| s == "check") {
            println!("{}", json!([{"error":e}]))
        } else {
            eprintln!("{e}")
        }
        std::process::exit(1)
    }
}
