use super::{valid_name, Result};
use encoding_rs::WINDOWS_1252;

const CLASS: &str = "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ";

#[derive(Clone, Debug, PartialEq)]
pub struct Header {
    pub name: String,
    pub code: String,
    lines: Vec<String>,
    utf8: bool,
}

fn property(line: &str) -> Option<(&str, &str)> {
    let (key, value) = line.split_once('=')?;
    Some((key.trim(), value.trim()))
}

impl Header {
    pub fn parse(data: &[u8], project: bool) -> Result<Self> {
        let utf8 = project || (!data.is_ascii() && std::str::from_utf8(data).is_ok());
        let text = if utf8 {
            std::str::from_utf8(data).map_err(|e| e.to_string())?.into()
        } else {
            WINDOWS_1252.decode_without_bom_handling(data).0
        };
        let mut iter = text.split_inclusive('\n');
        let version = iter.next().ok_or("empty form")?;
        let begin = iter.next().ok_or("missing Begin")?;
        if version.trim_start_matches('\u{feff}').trim() != "VERSION 5.00" {
            return Err("expected VERSION 5.00".into());
        }
        let name = begin
            .trim_start()
            .strip_prefix(CLASS)
            .ok_or("expected an exported VBA UserForm")?
            .trim();
        if !valid_name(name) {
            return Err("invalid UserForm name".into());
        }
        let mut lines = vec![version.into(), begin.into()];
        let mut ended = false;
        let mut offset = version.len() + begin.len();
        for line in iter {
            let s = line.trim();
            if ended && !s.starts_with("Attribute ") {
                break;
            }
            if !ended && s.starts_with("Begin ") {
                return Err("nested Begin blocks are unsupported".into());
            }
            ended |= s == "End";
            lines.push(line.into());
            offset += line.len();
        }
        if !ended {
            return Err("missing End".into());
        }
        let this = Self {
            name: name.into(),
            lines,
            code: text[offset..].into(),
            utf8,
        };
        if !this
            .get("OleObjectBlob")
            .is_some_and(|value| value.starts_with('"') && value.ends_with("\":0000"))
        {
            return Err("expected OleObjectBlob at offset 0000".into());
        }
        if this.get("Attribute VB_Name") != Some(format!("\"{name}\"").as_str()) {
            return Err("missing or inconsistent VB_Name".into());
        }
        Ok(this)
    }
    pub fn get(&self, key: &str) -> Option<&str> {
        self.lines
            .iter()
            .filter_map(|s| property(s))
            .find(|(k, _)| k.eq_ignore_ascii_case(key))
            .map(|(_, value)| value)
    }
    pub fn newline(&self) -> &'static str {
        if self.lines[0].ends_with("\r\n") {
            "\r\n"
        } else {
            "\n"
        }
    }
    pub fn rename(&mut self, name: &str) -> Result<()> {
        if !valid_name(name) {
            return Err("invalid form name".into());
        }
        self.lines[1] = self.lines[1].replacen(
            &format!("{CLASS}{}", self.name),
            &format!("{CLASS}{name}"),
            1,
        );
        self.name = name.into();
        self.set("Attribute VB_Name", &format!("\"{name}\""))
    }
    pub fn set(&mut self, key: &str, value: &str) -> Result<()> {
        if value.contains(['\r', '\n', '\0']) || key.contains(['\r', '\n', '\0', '=']) {
            return Err("invalid header value".into());
        }
        for line in &mut self.lines {
            if let Some((k, old)) = property(line) {
                if k.eq_ignore_ascii_case(key) {
                    let end = line.trim_end().len();
                    line.replace_range(end - old.len()..end, value);
                    return Ok(());
                }
            }
        }
        let end = self
            .lines
            .iter()
            .position(|l| l.trim() == "End")
            .ok_or("missing End")?;
        self.lines
            .insert(end, format!("   {key:<16}=   {value}{}", self.newline()));
        Ok(())
    }
    /// Procedure names and one-based lines in the exported file. This is
    /// a declaration scan, so no code from the component needs to run.
    pub fn procedures(&self) -> impl Iterator<Item = (&str, usize)> {
        self.code.lines().enumerate().filter_map(|(i, line)| {
            let mut words = line.split_whitespace();
            let mut keyword = words.next()?;
            while ["private", "public", "friend", "static"]
                .iter()
                .any(|k| keyword.eq_ignore_ascii_case(k))
            {
                keyword = words.next()?;
            }
            if !keyword.eq_ignore_ascii_case("sub") {
                return None;
            }
            let name = words.next()?.split('(').next()?;
            Some((name, self.lines.len() + i + 1))
        })
    }
    /// The file as text, whatever letters it has.
    pub fn text(&self) -> String {
        self.lines.concat() + &self.code
    }
    pub fn encode(&self) -> Result<Vec<u8>> {
        let text = self.text();
        if self.utf8 {
            return Ok(text.into_bytes());
        }
        let (bytes, _, loss) = WINDOWS_1252.encode(&text);
        if loss {
            return Err("text cannot be saved in Windows-1252".into());
        }
        Ok(bytes.into_owned())
    }
}
