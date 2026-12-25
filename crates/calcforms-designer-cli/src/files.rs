use calcforms_designer::{Designer, Result};
use calcforms_formfile::{FormFile, Header};
use std::{
    fs,
    io::Write,
    path::{Path, PathBuf},
};

fn io(e: std::io::Error) -> String {
    e.to_string()
}
fn paths(path: &Path) -> Result<[PathBuf; 2]> {
    if !path
        .extension()
        .is_some_and(|e| e.eq_ignore_ascii_case("frm"))
    {
        return Err("expected a .frm file".into());
    }
    Ok([path.to_owned(), path.with_extension("frx")])
}
fn read(path: &Path) -> Result<Vec<u8>> {
    let meta = fs::symlink_metadata(path).map_err(|e| format!("{}: {e}", path.display()))?;
    if !meta.is_file() || meta.len() > 64 * 1024 * 1024 {
        return Err("expected a regular file up to 64 MB".into());
    }
    fs::read(path).map_err(io)
}
pub struct Pair {
    pub(crate) paths: [PathBuf; 2],
    original: Option<[Vec<u8>; 2]>,
    pub(crate) project: bool,
    pub read_only: Option<String>,
}
impl Pair {
    pub fn new(path: &Path, project: bool) -> Result<Self> {
        let paths = paths(path)?;
        if paths.iter().any(|p| p.exists()) {
            return Err("destination exists".into());
        }
        Ok(Self {
            paths,
            original: None,
            read_only: None,
            project,
        })
    }
    pub fn load(path: &Path, project: bool) -> Result<(Self, Designer)> {
        let paths = paths(path)?;
        let original = [read(&paths[0])?, read(&paths[1])?];
        let file = FormFile::open(&original[0], &original[1], project)?;
        let blob = file.header.get("OleObjectBlob").ok_or("missing resource")?;
        if !blob.eq_ignore_ascii_case(&format!(
            "\"{}\":0000",
            paths[1].file_name().unwrap().to_string_lossy()
        )) {
            return Err("OleObjectBlob must name the matching .frx".into());
        }
        Ok((
            Self {
                paths,
                original: Some(original),
                read_only: None,
                project,
            },
            Designer::new(file),
        ))
    }
    pub fn for_editor(path: &Path, project: bool) -> Result<(Self, Designer)> {
        let original = Self::load(path, project);
        let Err(reason) = original else {
            return original;
        };
        // No fallback for a missing path. Unsupported inputs are shown in
        // an inert diagnostics view, with no writable file model.
        let paths = paths(path)?;
        if !paths[0].is_file() {
            return Err(reason);
        }
        let view = Designer::new(calcforms_designer::blank("UnreadableForm", 240., 180.)?);
        Ok((
            Self {
                paths,
                project,
                original: None,
                read_only: Some(reason),
            },
            view,
        ))
    }
    pub fn save(&mut self, d: &mut Designer) -> Result<()> {
        if let Some(reason) = &self.read_only {
            return Err(reason.clone());
        }
        let mut file = d.file.clone();
        if let Some(old) = &self.original {
            let current = read(&self.paths[0])?;
            let mut previous = Header::parse(&old[0], self.project)?;
            let latest = Header::parse(&current, self.project)?;
            previous.code.clone_from(&latest.code);
            if previous != latest || read(&self.paths[1])? != old[1] {
                return Err("form design changed on disk. Reopen before saving.".into());
            }
            let before = Header::parse(&old[0], self.project)?;
            if let Some(suffix) = file.header.code.strip_prefix(&before.code) {
                file.header.code = latest.code + suffix
            } else if current != old[0] {
                return Err("code also changed on disk".into());
            }
        } else {
            let blob = self.paths[1]
                .file_name()
                .and_then(|p| p.to_str())
                .ok_or("invalid export name")?;
            if blob.contains(['"', '\r', '\n']) {
                return Err("invalid filename".into());
            }
            file.header
                .set("OleObjectBlob", &format!("\"{blob}\":0000"))?;
        }
        let (frm, frx) = file.encode()?;
        FormFile::open(&frm, &frx, self.project)?;
        let data = [frm, frx];
        if self.original.as_ref() != Some(&data) {
            self.replace(&data, false)?;
        }
        self.original = Some(data);
        d.file = file;
        d.saved();
        Ok(())
    }
    fn replace(&self, data: &[Vec<u8>; 2], interrupt: bool) -> Result<()> {
        let temp = self
            .paths
            .each_ref()
            .map(|p| PathBuf::from(format!("{}.new", p.display())));
        let backups = self
            .paths
            .each_ref()
            .map(|p| PathBuf::from(format!("{}.bak", p.display())));
        for p in temp.iter().chain(&backups) {
            if p.exists() {
                return Err(format!("Check recovery file {} before saving", p.display()));
            }
        }
        for (p, bytes) in temp.iter().zip(data) {
            let mut out = fs::File::create_new(p).map_err(io)?;
            out.write_all(bytes).map_err(io)?;
            out.sync_all().map_err(io)?;
        }
        if self.original.is_some() {
            for (p, bak) in self.paths.iter().zip(&backups) {
                fs::hard_link(p, bak).map_err(io)?;
            }
        }
        for (i, (p, t)) in self.paths.iter().zip(&temp).enumerate() {
            if self.original.is_some() {
                fs::rename(t, p).map_err(io)?
            } else {
                fs::hard_link(t, p).map_err(io)?;
                fs::remove_file(t).map_err(io)?
            }
            if interrupt && i == 0 {
                return Err("simulated interruption".into());
            }
        }
        if self.original.is_some() {
            for b in backups {
                fs::remove_file(b).map_err(io)?
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use calcforms_designer::blank;
    use serde_json::json;

    #[test]
    fn keep_code_and_detect_conflicts() {
        let dir = Path::new("../../target").join(format!(
            "w012-save-{}",
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        fs::create_dir_all(&dir).unwrap();
        let path = dir.join("Sample.frm");
        let mut pair = Pair::new(&path, false).unwrap();
        let mut d = Designer::new(blank("Sample", 240., 180.).unwrap());
        pair.save(&mut d).unwrap();
        let mut text = fs::read_to_string(&path).unwrap();
        text.push_str("Option Explicit\r\n");
        fs::write(&path, text).unwrap();
        d.command(&json!({"op":"add","kind":"Label"})).unwrap();
        pair.save(&mut d).unwrap();
        assert!(fs::read_to_string(&path)
            .unwrap()
            .ends_with("Option Explicit\r\n"));
        d.command(&json!({"op":"undo"})).unwrap();
        pair.save(&mut d).unwrap();
        assert!(fs::read_to_string(&path)
            .unwrap()
            .ends_with("Option Explicit\r\n"));
        let before = pair.original.clone().unwrap();
        fs::write(&path, b"changed design").unwrap();
        assert!(pair.save(&mut d).is_err());
        let (mut blocked, mut view) = Pair::for_editor(&path, false).unwrap();
        assert!(blocked.read_only.is_some());
        assert!(blocked.save(&mut view).is_err());
        assert_eq!(fs::read(&path).unwrap(), b"changed design");
        fs::write(&path, &before[0]).unwrap();
        assert!(pair.replace(&[vec![1], vec![2]], true).is_err());
        assert_eq!(fs::read(dir.join("Sample.frm.bak")).unwrap(), before[0]);
        assert_eq!(fs::read(dir.join("Sample.frx.bak")).unwrap(), before[1]);
    }
}
