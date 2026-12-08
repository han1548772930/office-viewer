//! Export a persisted canonical workbook for independent Office interoperability checks.
use std::{env, fs, process};

fn main() {
    if let Err(error) = run() {
        eprintln!("{error}");
        process::exit(1);
    }
}

fn run() -> Result<(), Box<dyn std::error::Error>> {
    let arguments: Vec<_> = env::args().skip(1).collect();
    if arguments.len() != 2 {
        return Err("usage: export_workbook <canonical-model.json> <output.xlsx>".into());
    }
    let snapshot = fs::read_to_string(&arguments[0])?;
    let (bytes, warnings) =
        office_writer::export_xlsx_bytes(&snapshot).map_err(|error| format!("{error:?}"))?;
    fs::write(&arguments[1], bytes)?;
    for warning in warnings {
        eprintln!("{warning:?}");
    }
    Ok(())
}
