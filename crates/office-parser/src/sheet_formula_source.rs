//! Stream native array formula sources through their actual worksheet parts.
//! Current f text is authoritative; no project copy can override an Office edit.
use std::{collections::BTreeMap, io::{BufRead, BufReader, Cursor, Read}};

use quick_xml::{NsReader, XmlVersion, events::{BytesStart, Event}};
use zip::ZipArchive;
use crate::{model::{CellPayload, NativeCellFormulaPayload, SheetPayload}, xlsx_parts};

const MAX_SHEET_BYTES: u64 = 512 * 1024 * 1024;
const MAX_FORMULA_BYTES: usize = 32_768;
const MAX_SOURCE_BYTES: usize = 64 * 1024 * 1024;

#[derive(Default)]
pub(crate) struct SheetFormulaSource {
    sheets: BTreeMap<String, BTreeMap<(u32, u16), NativeCellFormulaPayload>>,
}
impl SheetFormulaSource {
    pub(crate) fn read(bytes: &[u8]) -> Result<Self, String> {
        let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
        let mut result = Self::default(); let mut source_bytes = 0;
        for part in xlsx_parts::worksheet_parts(&mut archive)? {
            let entry = archive.by_name(&part.path).map_err(|error| error.to_string())?;
            if entry.size() > MAX_SHEET_BYTES { return Err("ARRAY_SOURCE_LIMIT: worksheet XML exceeds 512 MiB".into()); }
            let formulas = read_sheet(BufReader::new(entry.take(MAX_SHEET_BYTES + 1)), &mut source_bytes)?;
            if !formulas.is_empty() { result.sheets.insert(part.name, formulas); }
        }
        Ok(result)
    }
    pub(crate) fn restore(&mut self, sheet: &mut SheetPayload) {
        let Some(mut sources) = self.sheets.remove(&sheet.name) else { return; };
        for cell in &mut sheet.cells {
            if let Some(source) = sources.remove(&(cell.row, cell.col)) {
                cell.formula = Some(source.formula.clone()); cell.native_formula = Some(source);
            }
        }
        for ((row, col), source) in sources {
            sheet.cells.push(CellPayload { row, col, value: serde_json::Value::Null, data_type: "formula".into(), cached_data_type: None,
                image: None, metadata: None,
                display: String::new(), formula: Some(source.formula.clone()), native_formula: Some(source), style: None,
                rich_text: Vec::new(), hyperlink: None, hyperlink_tooltip: None, sparkline: None, direct_style_properties: None, authored_style: None });
        }
    }
}
fn attrs<R: BufRead>(reader: &NsReader<R>, element: &BytesStart<'_>, strict: bool) -> Result<BTreeMap<String, String>, String> {
    let mut result = BTreeMap::new();
    for attr in element.attributes() {
        let attr = attr.map_err(|error| error.to_string())?;
        if attr.key.as_ref().as_bytes() == b"xmlns" || attr.key.as_ref().as_bytes().starts_with(b"xmlns:") { continue; }
        let (namespace, local) = reader.resolver().resolve_attribute(attr.key);
        if !matches!(namespace, quick_xml::name::ResolveResult::Unbound) {
            if strict { return Err("ARRAY_SOURCE_UNMAPPED: namespaced array formula attributes need their source adapter".into()); }
            continue;
        }
        let name = local.as_ref().to_owned();
        let value = attr.normalized_value(XmlVersion::Implicit1_0).map_err(|error| error.to_string())?.into_owned();
        if result.insert(name, value).is_some() { return Err("duplicate native formula attribute".into()); }
    }
    Ok(result)
}
struct Capture { point: (u32, u16), source: NativeCellFormulaPayload }
fn append(capture: &mut Option<Capture>, value: &str) -> Result<(), String> {
    if let Some(capture) = capture {
        if capture.source.formula.len().saturating_add(value.len()) > MAX_FORMULA_BYTES { return Err("ARRAY_SOURCE_LIMIT: formula exceeds 32768 bytes".into()); }
        capture.source.formula.push_str(value);
    }
    Ok(())
}
fn read_sheet<R: BufRead>(input: R, source_bytes: &mut usize) -> Result<BTreeMap<(u32, u16), NativeCellFormulaPayload>, String> {
    let mut reader = NsReader::from_reader(input); let mut buffer = Vec::new();
    let mut path: Vec<(String, bool)> = Vec::new(); let mut cell = None; let mut capture: Option<Capture> = None;
    let mut result = BTreeMap::new();
    let is_path = |path: &[(String, bool)], expected: &[&str]| path.len() == expected.len() && path.iter().zip(expected).all(|((name, native), expected)| *native && name.as_str() == *expected);
    loop {
        let event = reader.read_event_into(&mut buffer).map_err(|error| error.to_string())?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let name = element.local_name().as_ref().to_owned();
                let native = xlsx_parts::spreadsheet_namespace(reader.resolver().resolve_element(element.name()).0);
                let empty = matches!(&event, Event::Empty(_));
                if capture.is_some() { return Err("ARRAY_SOURCE_UNMAPPED: nested markup inside native formula".into()); }
                if native && name == "c" && is_path(&path, &["worksheet", "sheetData", "row"]) {
                    let attributes = attrs(&reader, element, false)?;
                    cell = attributes.get("r").and_then(|value| office_io_common::sheet_table_source::range(value))
                        .filter(|bounds| bounds[0] == bounds[2] && bounds[1] == bounds[3]).map(|bounds| (bounds[0], bounds[1] as u16));
                }
                if native && name == "f" && is_path(&path, &["worksheet", "sheetData", "row", "c"]) {
                    let mut attributes = attrs(&reader, element, false)?;
                    if attributes.get("t").map(String::as_str) == Some("array") {
                        attributes = attrs(&reader, element, true)?;
                        let point = cell.ok_or("ARRAY_SOURCE_INVALID: array formula has no valid cell address")?;
                        let reference = attributes.get("ref").filter(|value| office_io_common::sheet_table_source::range(value)
                            .is_some_and(|bounds| bounds[0] == point.0 && bounds[1] == u32::from(point.1))).cloned()
                            .ok_or("ARRAY_SOURCE_INVALID: array formula has no valid reference")?;
                        if empty { return Err("ARRAY_SOURCE_INVALID: array formula anchor has no expression".into()); }
                        capture = Some(Capture { point, source: NativeCellFormulaPayload { formula_type: "array".into(), reference, formula: String::new(), attributes } });
                    }
                }
                if !empty { path.push((name, native)); }
                else if native && name == "c" { cell = None; }
            }
            Event::Text(value) => append(&mut capture, &value.xml_content(XmlVersion::Implicit1_0))?,
            Event::CData(value) => append(&mut capture, &value.xml_content(XmlVersion::Implicit1_0))?,
            Event::GeneralRef(value) => {
                let text = if let Some(character) = value.resolve_char_ref().map_err(|error| error.to_string())? { character.to_string() }
                    else { quick_xml::escape::resolve_xml_entity(value.as_ref()).ok_or("unknown native formula XML entity")?.to_owned() };
                append(&mut capture, &text)?;
            }
            Event::End(_) => {
                if is_path(&path, &["worksheet", "sheetData", "row", "c", "f"]) {
                    if let Some(mut current) = capture.take() {
                        if current.source.formula.trim().is_empty() { return Err("ARRAY_SOURCE_INVALID: array formula has no expression".into()); }
                        if !current.source.formula.starts_with('=') { current.source.formula.insert(0, '='); }
                        if current.source.formula.len() > MAX_FORMULA_BYTES { return Err("ARRAY_SOURCE_LIMIT: formula exceeds 32768 bytes".into()); }
                        *source_bytes = source_bytes.saturating_add(current.source.formula.len() + current.source.reference.len()
                            + current.source.attributes.iter().map(|(key, value)| key.len() + value.len()).sum::<usize>());
                        if *source_bytes > MAX_SOURCE_BYTES { return Err("ARRAY_SOURCE_LIMIT: array formula sources exceed 64 MiB".into()); }
                        if result.insert(current.point, current.source).is_some() { return Err("duplicate native array formula anchor".into()); }
                    }
                }
                if is_path(&path, &["worksheet", "sheetData", "row", "c"]) { cell = None; }
                path.pop();
            }
            Event::DocType(_) => return Err("native formula worksheet DTDs are unsupported".into()),
            Event::Eof => break,
            _ => {},
        }
        if path.len() > 128 || reader.buffer_position() > MAX_SHEET_BYTES { return Err("ARRAY_SOURCE_LIMIT: worksheet exceeds stream budget".into()); }
        buffer.clear();
    }
    if !path.is_empty() || capture.is_some() { return Err("incomplete native formula worksheet".into()); }
    Ok(result)
}
