//! A loopback-only endpoint for one pair. Never derive paths from a request.
use crate::files::Pair;
use calcforms_designer::{Designer, Result};
use serde_json::{json, Value};
use std::{
    io::{self, BufRead, Write},
    net::{TcpListener, TcpStream},
    sync::{mpsc, Arc, Mutex},
    thread,
    time::Duration,
};
use tungstenite::{Error, Message};

struct Session {
    pair: Pair,
    editor: Designer,
    revision: u64,
    hosted: bool,
}
impl Session {
    fn handle(&mut self, m: &Value) -> Result<Value> {
        match m["type"].as_str() {
            Some("load") => {
                let (frm, frx) = self.editor.file.encode()?;
                Ok(
                    json!({"type":"loaded","reason":self.pair.read_only,"frm":frm,"frx":frx,"revision":self.revision,"project":self.pair.project}),
                )
            }
            Some("write") => {
                if let Some(reason) = &self.pair.read_only {
                    return Err(reason.clone());
                }
                if m["revision"] != self.revision {
                    return Err("another editor saved changes. Reopen the file.".into());
                }
                let mut d = self.editor.clone();
                for cmd in m["commands"].as_array().ok_or("expected commands")? {
                    if self.hosted && calcforms_designer_page::editor::has_code(cmd) {
                        return Err("The host owns the code".into());
                    }
                    d.command(cmd)?
                }
                self.pair.save(&mut d)?;
                self.editor = d;
                self.revision += 1;
                Ok(json!({"type":"saved","files":self.pair.paths,"revision":self.revision}))
            }
            _ => Err("unknown file request".into()),
        }
    }
}
struct Server {
    address: String,
    base: String,
    host: bool,
    session: Mutex<Session>,
    messages: Mutex<mpsc::Receiver<String>>,
    wasm: Vec<u8>,
    glue: Vec<u8>,
}
fn response(stream: &mut TcpStream, status: &str, kind: &str, data: &[u8]) -> io::Result<()> {
    write!(stream,"HTTP/1.1 {status}\r\nContent-Type: {kind}\r\nContent-Length: {}\r\nConnection: close\r\nCache-Control: no-store\r\nReferrer-Policy: no-referrer\r\nX-Content-Type-Options: nosniff\r\nContent-Security-Policy: default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self'; connect-src 'self'; img-src 'self' blob: data:; frame-src 'self'; frame-ancestors 'self'; base-uri 'none'\r\n\r\n",data.len())?;
    stream.write_all(data)
}
impl Server {
    fn connect(&self, mut stream: TcpStream) -> io::Result<()> {
        stream.set_read_timeout(Some(Duration::from_secs(4)))?;
        stream.set_write_timeout(Some(Duration::from_secs(8)))?;
        let mut buf = [0; 8192];
        let start = std::time::Instant::now();
        let header = loop {
            let len = stream.peek(&mut buf)?;
            if let Some(i) = buf[..len].windows(4).position(|w| w == b"\r\n\r\n") {
                break std::str::from_utf8(&buf[..i]).unwrap_or_default();
            }
            if len == 0 || len == buf.len() || start.elapsed() > Duration::from_secs(4) {
                return Ok(());
            }
            thread::sleep(Duration::from_millis(5));
        };
        let field = |key: &str| {
            header
                .lines()
                .skip(1)
                .filter_map(|l| l.split_once(':'))
                .find(|(k, _)| k.eq_ignore_ascii_case(key))
                .map(|(_, v)| v.trim())
        };
        let origin = format!("http://{}", self.address);
        let route = header
            .lines()
            .next()
            .and_then(|l| l.strip_prefix("GET "))
            .and_then(|s| s.strip_suffix(" HTTP/1.1"))
            .and_then(|s| s.strip_prefix(&self.base));
        if field("Host") != Some(&self.address)
            || field("Origin").is_some_and(|o| o != origin)
            || (route == Some("session") && field("Origin") != Some(&origin))
            || route.is_none()
        {
            std::io::Read::read_exact(&mut stream, &mut vec![0; header.len() + 4])?;
            return response(&mut stream, "403 Forbidden", "text/plain", b"Forbidden");
        }
        if route != Some("session") {
            std::io::Read::read_exact(&mut stream, &mut vec![0; header.len() + 4])?;
        }
        match route.unwrap() {
            "session" if field("Origin") == Some(&origin) => {
                let Ok(mut ws) = tungstenite::accept(stream) else {
                    return Ok(());
                };
                ws.get_mut()
                    .set_read_timeout(Some(Duration::from_millis(60)))?;
                ws.get_mut().set_nodelay(true)?;
                let mut ready = false;
                loop {
                    if ready && self.host {
                        while let Ok(line) = self.messages.lock().unwrap().try_recv() {
                            if ws.send(Message::text(line)).is_err() {
                                return Ok(());
                            }
                        }
                    }
                    let message = match ws.read() {
                        Ok(Message::Text(s)) => s,
                        Ok(Message::Close(_)) => break,
                        Ok(_) => continue,
                        Err(Error::Io(e))
                            if matches!(
                                e.kind(),
                                io::ErrorKind::TimedOut | io::ErrorKind::WouldBlock
                            ) =>
                        {
                            continue
                        }
                        Err(_) => break,
                    };
                    let Ok(m) = serde_json::from_str::<Value>(&message) else {
                        continue;
                    };
                    if m["version"] != 1 {
                        continue;
                    }
                    let mut reply = if matches!(m["type"].as_str(), Some("load" | "write")) {
                        self.session
                            .lock()
                            .unwrap()
                            .handle(&m)
                            .unwrap_or_else(|e| json!({"type":"error","error":e}))
                    } else {
                        if m["type"] == "ready" {
                            ready = true
                        }
                        if self.host {
                            println!("{m}")
                        }
                        continue;
                    };
                    reply["version"] = 1.into();
                    reply["host"] = self.host.into();
                    if ws.send(Message::text(reply.to_string())).is_err() {
                        break;
                    }
                }
                Ok(())
            }
            "" => response(
                &mut stream,
                "200 OK",
                "text/html; charset=utf-8",
                include_bytes!("../web/index.html"),
            ),
            "host.html" if self.host => response(
                &mut stream,
                "200 OK",
                "text/html; charset=utf-8",
                include_bytes!("../../../experiments/designer-host/host.html"),
            ),
            "host.js" if self.host => response(
                &mut stream,
                "200 OK",
                "text/javascript",
                include_bytes!("../../../experiments/designer-host/host.js"),
            ),
            "host.css" if self.host => response(
                &mut stream,
                "200 OK",
                "text/css",
                include_bytes!("../../../experiments/designer-host/host.css"),
            ),
            "designer.css" => response(
                &mut stream,
                "200 OK",
                "text/css",
                include_bytes!("../web/designer.css"),
            ),
            "designer.js" => response(
                &mut stream,
                "200 OK",
                "text/javascript",
                include_bytes!("../web/designer.js"),
            ),
            "calcforms_designer_page.js" => {
                response(&mut stream, "200 OK", "text/javascript", &self.glue)
            }
            "calcforms_designer_page_bg.wasm" => {
                response(&mut stream, "200 OK", "application/wasm", &self.wasm)
            }
            _ => response(&mut stream, "403 Forbidden", "text/plain", b"Forbidden"),
        }
    }
}
pub fn serve(pair: Pair, editor: Designer, host: bool) -> Result<()> {
    let assets = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../target/designer-web");
    let load = |file: &str| {
        std::fs::read(assets.join(file))
            .map_err(|_| "Build the designer page first with tools/Build-Designer.ps1".to_string())
    };
    let wasm = load("calcforms_designer_page_bg.wasm")?;
    let glue = load("calcforms_designer_page.js")?;
    let listener = TcpListener::bind(("127.0.0.1", 0)).map_err(|e| e.to_string())?;
    let address = listener
        .local_addr()
        .map_err(|e| e.to_string())?
        .to_string();
    let mut bytes = [0u8; 24];
    getrandom::fill(&mut bytes).map_err(|e| e.to_string())?;
    let token: String = bytes.iter().map(|b| format!("{b:02x}")).collect();
    let base = format!("/{token}/");
    let url = format!("http://{address}{base}");
    let (tx, rx) = mpsc::channel();
    let server = Arc::new(Server {
        address,
        base,
        host,
        wasm,
        glue,
        session: Mutex::new(Session {
            pair,
            editor,
            revision: 0,
            hosted: host,
        }),
        messages: Mutex::new(rx),
    });
    println!("{}", json!({"version":1,"type":"serving","address":url}));
    io::stdout().flush().map_err(|e| e.to_string())?;
    if host {
        thread::spawn(move || {
            for line in io::stdin()
                .lock()
                .lines()
                .map_while(std::result::Result::ok)
            {
                if tx.send(line).is_err() {
                    break;
                }
            }
        });
    }
    for stream in listener.incoming().flatten() {
        let server = server.clone();
        thread::spawn(move || {
            let _ = server.connect(stream);
        });
    }
    Ok(())
}
