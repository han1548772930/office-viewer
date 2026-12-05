//! Stream native array formula sources through their actual worksheet parts.
//! Current f text is authoritative; no project copy can override an Office edit.
use std::{
    collections::BTreeMap,
    io::{BufRead, BufReader, Cursor, Read},
};

use crate::{
    model::{CellPayload, NativeCellFormulaPayload, SheetPayload},
    xlsx_parts,
};
use office_io_common::dynamic_array_metadata::{self, DynamicArrayProperties};
use quick_xml::{
    NsReader, XmlVersion,
    events::{BytesStart, Event},
};
use zip::ZipArchive;

const MAX_SHEET_BYTES: u64 = 512 * 1024 * 1024;
const MAX_FORMULA_BYTES: usize = 32_768;
const MAX_SOURCE_BYTES: usize = 64 * 1024 * 1024;
const MAX_ROW: u32 = 1_048_575;
const MAX_COLUMN: u16 = 16_383;
type CellPoint = (u32, u16);

#[derive(Default)]
struct WorksheetFormulas {
    arrays: BTreeMap<CellPoint, NativeCellFormulaPayload>,
    // Sparse physical formula records, including empty shared followers.
    // Never enumerate the coordinates covered by an array's rectangle.
    formula_points: Vec<CellPoint>,
}

#[derive(Default)]
pub(crate) struct SheetFormulaSource {
    sheets: BTreeMap<String, WorksheetFormulas>,
    pub(crate) metadata_warning: Option<String>,
}
impl SheetFormulaSource {
    pub(crate) fn read(bytes: &[u8]) -> Result<Self, String> {
        let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
        let mut result = Self::default();
        let mut source_bytes = 0;
        let parts = xlsx_parts::workbook_parts(&mut archive)?;
        let dynamic = match read_dynamic(&mut archive, &parts.workbook_path) {
            Ok(metadata) => metadata,
            Err(reason) => {
                result.metadata_warning = Some(format!(
                    "ARRAY_SOURCE_UNMAPPED: {reason}; unclassified formula metadata was left unresolved"
                ));
                BTreeMap::new()
            }
        };
        let mut unresolved = false;
        for part in parts.sheets {
            let entry = archive
                .by_name(&part.path)
                .map_err(|error| error.to_string())?;
            if entry.size() > MAX_SHEET_BYTES {
                return Err("ARRAY_SOURCE_LIMIT: worksheet XML exceeds 512 MiB".into());
            }
            let mut formulas = read_sheet(
                BufReader::new(entry.take(MAX_SHEET_BYTES + 1)),
                &mut source_bytes,
            )?;
            for formula in formulas.arrays.values_mut() {
                if let Some(index) = formula.cell_metadata_index {
                    formula.dynamic_array = dynamic.get(&index).copied();
                    unresolved |= formula.dynamic_array.is_none();
                }
            }
            if !formulas.arrays.is_empty() {
                result.sheets.insert(part.name, formulas);
            }
        }
        if unresolved && result.metadata_warning.is_none() {
            result.metadata_warning = Some("ARRAY_SOURCE_UNMAPPED: XLSX contains an array formula with unclassified cell metadata".into());
        }
        Ok(result)
    }
    pub(crate) fn restore(&mut self, sheet: &mut SheetPayload) {
        let Some(WorksheetFormulas {
            mut arrays,
            formula_points,
        }) = self.sheets.remove(&sheet.name)
        else {
            return;
        };
        for cell in &mut sheet.cells {
            let point = (cell.row, cell.col);
            if let Some(source) = arrays.remove(&point) {
                cell.formula = Some(source.formula.clone());
                cell.native_formula = Some(source);
            } else if cell.formula.is_some() && formula_points.binary_search(&point).is_err() {
                // rxls attaches the anchor expression to cache-only children.
                // It is not an authored formula on those cells.
                cell.formula = None;
                cell.data_type = cell
                    .cached_data_type
                    .take()
                    .unwrap_or_else(|| "blank".into());
            }
        }
        for ((row, col), source) in arrays {
            sheet.cells.push(CellPayload {
                row,
                col,
                value: serde_json::Value::Null,
                data_type: "formula".into(),
                cached_data_type: None,
                image: None,
                metadata: None,
                display: String::new(),
                formula: Some(source.formula.clone()),
                native_formula: Some(source),
                style: None,
                rich_text: Vec::new(),
                hyperlink: None,
                hyperlink_tooltip: None,
                sparkline: None,
                direct_style_properties: None,
                authored_style: None,
            });
        }
    }
}
fn read_dynamic(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    workbook: &str,
) -> Result<BTreeMap<u32, DynamicArrayProperties>, String> {
    let relationships = crate::sheet_shapes::relations(archive, workbook)?;
    let mut candidates = relationships
        .iter()
        .filter(|rel| rel.kind == "sheetMetadata");
    let Some(rel) = candidates.next() else {
        return Ok(BTreeMap::new());
    };
    if rel.external || candidates.next().is_some() {
        return Err("Invalid XLSX sheetMetadata relationship".into());
    }
    let path = xlsx_parts::resolve_target(workbook, &rel.target)
        .ok_or("Invalid XLSX sheetMetadata target")?;
    let source = xlsx_parts::required_xml_part_bounded(archive, &path, 4 * 1024 * 1024)?;
    dynamic_array_metadata::recognized_cells(&source)
}

fn attrs<R: BufRead>(
    reader: &NsReader<R>,
    element: &BytesStart<'_>,
    strict: bool,
) -> Result<BTreeMap<String, String>, String> {
    let mut result = BTreeMap::new();
    for attr in element.attributes() {
        let attr = attr.map_err(|error| error.to_string())?;
        if attr.key.as_ref().as_bytes() == b"xmlns"
            || attr.key.as_ref().as_bytes().starts_with(b"xmlns:")
        {
            continue;
        }
        let (namespace, local) = reader.resolver().resolve_attribute(attr.key);
        if !matches!(namespace, quick_xml::name::ResolveResult::Unbound) {
            if strict {
                return Err("ARRAY_SOURCE_UNMAPPED: namespaced array formula attributes need their source adapter".into());
            }
            continue;
        }
        let name = local.as_ref().to_owned();
        let value = attr
            .normalized_value(XmlVersion::Implicit1_0)
            .map_err(|error| error.to_string())?
            .into_owned();
        if result.insert(name, value).is_some() {
            return Err("duplicate native formula attribute".into());
        }
    }
    Ok(result)
}
struct Capture {
    point: CellPoint,
    source: NativeCellFormulaPayload,
}
fn append(capture: &mut Option<Capture>, value: &str) -> Result<(), String> {
    if let Some(capture) = capture {
        if capture.source.formula.len().saturating_add(value.len()) > MAX_FORMULA_BYTES {
            return Err("ARRAY_SOURCE_LIMIT: formula exceeds 32768 bytes".into());
        }
        capture.source.formula.push_str(value);
    }
    Ok(())
}
fn read_sheet<R: BufRead>(input: R, source_bytes: &mut usize) -> Result<WorksheetFormulas, String> {
    let mut reader = NsReader::from_reader(input);
    let mut buffer = Vec::new();
    let mut path: Vec<(String, bool)> = Vec::new();
    let mut last_row = None::<Option<u32>>;
    let mut next_col = None::<u16>;
    let mut cell = None;
    let mut capture: Option<Capture> = None;
    let mut result = WorksheetFormulas::default();
    let is_path = |path: &[(String, bool)], expected: &[&str]| {
        path.len() == expected.len()
            && path
                .iter()
                .zip(expected)
                .all(|((name, native), expected)| *native && name.as_str() == *expected)
    };
    loop {
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| error.to_string())?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let name = element.local_name().as_ref().to_owned();
                let native = xlsx_parts::spreadsheet_namespace(
                    reader.resolver().resolve_element(element.name()).0,
                );
                let empty = matches!(&event, Event::Empty(_));
                if capture.is_some() {
                    return Err("ARRAY_SOURCE_UNMAPPED: nested markup inside native formula".into());
                }
                if native && name == "row" && is_path(&path, &["worksheet", "sheetData"]) {
                    let attributes = attrs(&reader, element, false)?;
                    let row = match attributes.get("r") {
                        Some(reference) => reference
                            .parse::<u32>()
                            .ok()
                            .and_then(|row| row.checked_sub(1)),
                        None => match last_row {
                            None => Some(0),
                            Some(previous) => previous.and_then(|row| row.checked_add(1)),
                        },
                    };
                    last_row = Some(row.filter(|&row| row <= MAX_ROW));
                    next_col = Some(0);
                }
                if native && name == "c" && is_path(&path, &["worksheet", "sheetData", "row"]) {
                    let attributes = attrs(&reader, element, false)?;
                    let point = last_row
                        .flatten()
                        .and_then(|row| match attributes.get("r") {
                            Some(reference) => {
                                office_io_common::sheet_table_source::range(reference)
                                    .filter(|bounds| {
                                        bounds[0] == bounds[2] && bounds[1] == bounds[3]
                                    })
                                    .map(|bounds| (bounds[0], bounds[1] as u16))
                            }
                            None => next_col.map(|col| (row, col)),
                        });
                    next_col = point
                        .and_then(|(_, col)| col.checked_add(1))
                        .filter(|&col| col <= MAX_COLUMN);
                    let metadata_index = attributes
                        .get("cm")
                        .map(|value| {
                            value
                                .trim()
                                .parse::<u32>()
                                .map_err(|_| "ARRAY_SOURCE_INVALID: invalid cell metadata index")
                        })
                        .transpose()?;
                    cell = point.map(|point| (point, metadata_index.filter(|&index| index != 0)));
                }
                if native && name == "f" && is_path(&path, &["worksheet", "sheetData", "row", "c"])
                {
                    if let Some((point, _)) = cell {
                        if result.formula_points.len() == MAX_SOURCE_BYTES / size_of::<CellPoint>()
                        {
                            return Err(
                                "ARRAY_SOURCE_LIMIT: too many native formula coordinates".into()
                            );
                        }
                        result.formula_points.push(point);
                    }
                    let mut attributes = attrs(&reader, element, false)?;
                    if attributes.get("t").map(String::as_str) == Some("array") {
                        attributes = attrs(&reader, element, true)?;
                        let (point, cell_metadata_index) = cell.ok_or(
                            "ARRAY_SOURCE_INVALID: array formula has no valid cell address",
                        )?;
                        let reference = attributes
                            .get("ref")
                            .filter(|value| {
                                office_io_common::sheet_table_source::range(value).is_some_and(
                                    |bounds| {
                                        bounds[0] == point.0 && bounds[1] == u32::from(point.1)
                                    },
                                )
                            })
                            .cloned()
                            .ok_or("ARRAY_SOURCE_INVALID: array formula has no valid reference")?;
                        if empty {
                            return Err(
                                "ARRAY_SOURCE_INVALID: array formula anchor has no expression"
                                    .into(),
                            );
                        }
                        capture = Some(Capture {
                            point,
                            source: NativeCellFormulaPayload {
                                formula_type: "array".into(),
                                reference,
                                formula: String::new(),
                                attributes,
                                cell_metadata_index,
                                dynamic_array: None,
                            },
                        });
                    }
                }
                if !empty {
                    path.push((name, native));
                } else if native && name == "c" {
                    cell = None;
                }
            }
            Event::Text(value) => {
                append(&mut capture, &value.xml_content(XmlVersion::Implicit1_0))?
            }
            Event::CData(value) => {
                append(&mut capture, &value.xml_content(XmlVersion::Implicit1_0))?
            }
            Event::GeneralRef(value) => {
                let text = if let Some(character) = value
                    .resolve_char_ref()
                    .map_err(|error| error.to_string())?
                {
                    character.to_string()
                } else {
                    quick_xml::escape::resolve_xml_entity(value.as_ref())
                        .ok_or("unknown native formula XML entity")?
                        .to_owned()
                };
                append(&mut capture, &text)?;
            }
            Event::End(_) => {
                if is_path(&path, &["worksheet", "sheetData", "row", "c", "f"]) {
                    if let Some(mut current) = capture.take() {
                        if current.source.formula.trim().is_empty() {
                            return Err(
                                "ARRAY_SOURCE_INVALID: array formula has no expression".into()
                            );
                        }
                        if !current.source.formula.starts_with('=') {
                            current.source.formula.insert(0, '=');
                        }
                        if current.source.formula.len() > MAX_FORMULA_BYTES {
                            return Err("ARRAY_SOURCE_LIMIT: formula exceeds 32768 bytes".into());
                        }
                        *source_bytes = source_bytes.saturating_add(
                            current.source.formula.len()
                                + current.source.reference.len()
                                + current
                                    .source
                                    .attributes
                                    .iter()
                                    .map(|(key, value)| key.len() + value.len())
                                    .sum::<usize>(),
                        );
                        if *source_bytes > MAX_SOURCE_BYTES {
                            return Err(
                                "ARRAY_SOURCE_LIMIT: array formula sources exceed 64 MiB".into()
                            );
                        }
                        if result
                            .arrays
                            .insert(current.point, current.source)
                            .is_some()
                        {
                            return Err("duplicate native array formula anchor".into());
                        }
                    }
                }
                if is_path(&path, &["worksheet", "sheetData", "row", "c"]) {
                    cell = None;
                }
                path.pop();
            }
            Event::DocType(_) => return Err("native formula worksheet DTDs are unsupported".into()),
            Event::Eof => break,
            _ => {}
        }
        if path.len() > 128 || reader.buffer_position() > MAX_SHEET_BYTES {
            return Err("ARRAY_SOURCE_LIMIT: worksheet exceeds stream budget".into());
        }
        buffer.clear();
    }
    if !path.is_empty() || capture.is_some() {
        return Err("incomplete native formula worksheet".into());
    }
    if result.arrays.is_empty() {
        result.formula_points = Vec::new();
    } else {
        result.formula_points.sort_unstable();
        result.formula_points.dedup();
        *source_bytes =
            source_bytes.saturating_add(result.formula_points.capacity() * size_of::<CellPoint>());
        if *source_bytes > MAX_SOURCE_BYTES {
            return Err("ARRAY_SOURCE_LIMIT: array formula sources exceed 64 MiB".into());
        }
    }
    Ok(result)
}
