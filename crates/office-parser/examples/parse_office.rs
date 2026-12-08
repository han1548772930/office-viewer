//! Inspect the production parser DTO without starting a browser or a second parser.
use std::{env, fs, path::PathBuf};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = env::args_os().skip(1);
    let input = PathBuf::from(
        arguments
            .next()
            .ok_or("usage: parse_office input output.json")?,
    );
    let output = PathBuf::from(arguments.next().ok_or("missing output JSON path")?);
    let bytes = fs::read(&input)?;
    let name = input
        .file_name()
        .and_then(|name| name.to_str())
        .ok_or("invalid file name")?;
    let envelope =
        office_parser::parse_office_bytes(&bytes, name).map_err(|error| format!("{error:?}"))?;
    fs::write(output, serde_json::to_vec(&envelope)?)?;
    Ok(())
}
