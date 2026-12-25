//! Extract Excel's all-controls fixture without loading its code.
use calcvba_office::{OfficeFile, ReadLimits};
use std::{fs, path::PathBuf};
fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = PathBuf::from(
        std::env::args_os()
            .nth(1)
            .ok_or("provide an output folder")?,
    );
    let office = OfficeFile::read(
        include_bytes!("../../../fixtures/workbooks/designer/all-controls.xlsm"),
        &ReadLimits::default(),
    )?;
    let (frm, frx) = office.project.form_files("Ev")?;
    fs::create_dir_all(&path)?;
    if path.join("Ev.frm").exists() || path.join("Ev.frx").exists() {
        return Err("destination exists".into());
    }
    fs::write(path.join("Ev.frm"), frm)?;
    fs::write(path.join("Ev.frx"), frx)?;
    Ok(())
}
