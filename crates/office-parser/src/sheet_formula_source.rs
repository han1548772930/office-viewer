//! Stream native array formula sources through their actual worksheet parts.
//! Current f text is authoritative; no project copy can override an Office edit.
//! Relevant worksheet nesting and cell attributes follow ONLYOFFICE x2t
//! 17bd0351dd86be42e98382086938e18969a4e7ab, Worksheets/SheetData.cpp.
use std::{
    borrow::Cow,
    collections::BTreeMap,
    io::{BufRead, BufReader, Cursor, Read},
};

use crate::{
    model::{CellPayload, NativeCellFormulaPayload, SheetPayload},
    xlsx_parts,
};
use office_io_common::dynamic_array_metadata;
use office_io_common::native_cell_metadata::{self, CellMetadataBinding, CellMetadataCatalog, CellMetadataSource};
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
    metadata: BTreeMap<CellPoint, (Option<u32>, Option<u32>)>,
    // Sparse physical formula records, including empty shared followers.
    // Never enumerate the coordinates covered by an array's rectangle.
    formula_points: Vec<CellPoint>,
}

#[derive(Default)]
pub(crate) struct SheetFormulaSource {
    sheets: BTreeMap<String, WorksheetFormulas>,
    pub(crate) native_cell_metadata: Option<CellMetadataCatalog>,
    pub(crate) metadata_warning: Option<String>,
}
impl SheetFormulaSource {
    pub(crate) fn read(bytes: &[u8]) -> Result<Self, String> {
        let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
        let mut result = Self::default();
        let mut source_bytes = 0;
        let parts = xlsx_parts::workbook_parts(&mut archive)?;
        let dynamic = match read_metadata(&mut archive, &parts.workbook_path) {
            Ok(Some(source)) => {
                let dynamic = dynamic_array_metadata::recognized_cells(&source.xml).unwrap_or_else(|reason| {
                    result.metadata_warning = Some(format!("ARRAY_SOURCE_UNMAPPED: {reason}; native records were retained without guessing array intent"));
                    BTreeMap::new()
                });
                result.native_cell_metadata = Some(CellMetadataCatalog::new(source));
                dynamic
            },
            Ok(None) => BTreeMap::new(),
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
            if !formulas.arrays.is_empty() || !formulas.metadata.is_empty() {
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
            mut metadata,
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
        let source_id = self.native_cell_metadata.as_ref().and_then(|catalog| catalog.sources.first())
            .map(|source| source.id.as_str());
        for cell in &mut sheet.cells {
            if let Some((cell_index, value_index)) = metadata.remove(&(cell.row, cell.col)) {
                attach_metadata(cell, source_id, cell_index, value_index);
            }
        }
        for ((row, col), (cell_index, value_index)) in metadata {
            let mut cell = CellPayload { row, col, value: serde_json::Value::Null,
                data_type: "empty".into(), ..CellPayload::default() };
            attach_metadata(&mut cell, source_id, cell_index, value_index);
            sheet.cells.push(cell);
        }
    }
}

fn attach_metadata(cell: &mut CellPayload, source_id: Option<&str>, cell_index: Option<u32>, value_index: Option<u32>) {
    let binding = if let Some(source_id) = source_id {
        serde_json::to_value(CellMetadataBinding::new(source_id.to_owned(), cell_index, value_index))
            .expect("native cell metadata binding consists only of serializable fields")
    } else { serde_json::json!({"version":1,"sourceId":"unmapped", "cellIndex":cell_index,"valueIndex":value_index}) };
    let metadata = cell.metadata.get_or_insert_with(|| serde_json::json!({}));
    metadata["nativeCellMetadata"] = binding;
}

fn read_metadata(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    workbook: &str,
) -> Result<Option<CellMetadataSource>, String> {
    let relationships = crate::sheet_shapes::relations(archive, workbook)?;
    let mut candidates = relationships
        .iter()
        .filter(|rel| rel.kind == "sheetMetadata");
    let Some(rel) = candidates.next() else {
        return Ok(None);
    };
    if rel.external || candidates.next().is_some() {
        return Err("Invalid XLSX sheetMetadata relationship".into());
    }
    let path = xlsx_parts::resolve_target(workbook, &rel.target)
        .ok_or("Invalid XLSX sheetMetadata target")?;
    let source = xlsx_parts::required_xml_part_bounded(archive, &path, native_cell_metadata::MAX_SOURCE_BYTES as u64)?;
    let types = crate::sheet_shapes::content_types(archive)?;
    let metadata_roots = crate::sheet_shapes::relations(archive, &path)?;
    let package = capture_metadata_package(archive, &path, &metadata_roots, &types)?;
    let workbook_roots = relationships.into_iter().filter(|rel| {
        let kind = rel.kind.to_ascii_lowercase();
        kind.contains("richvalue") || kind.starts_with("rd") || kind == "connections"
    }).collect::<Vec<_>>();
    let workbook_package = capture_metadata_package(archive, workbook, &workbook_roots, &types)?;
    Ok(Some(CellMetadataSource::new(source, package, workbook_package)?))
}

fn capture_metadata_package(archive: &mut ZipArchive<Cursor<&[u8]>>, owner: &str,
    roots: &[xlsx_parts::Relationship], types: &(BTreeMap<String, String>, BTreeMap<String, String>))
    -> Result<Option<office_io_common::document_drawing_package::Package>, String> {
    use office_io_common::document_drawing_package::{self as native, Relationship};
    if roots.is_empty() { return Ok(None) }
    let native_relations = |relationships: Vec<xlsx_parts::Relationship>| relationships.into_iter().map(|rel| {
        Relationship { id: rel.id, kind: rel.type_uri, target: rel.target, external: rel.external }
    }).collect::<Vec<_>>();
    let roots = roots.iter().map(|rel| Relationship { id: rel.id.clone(), kind: rel.type_uri.clone(),
        target: rel.target.clone(), external: rel.external }).collect();
    native::capture_relationships(owner, roots, |path| {
        let extension = path.rsplit('.').next().unwrap_or("").to_ascii_lowercase();
        let kind = types.1.get(&path.to_ascii_lowercase()).or_else(|| types.0.get(&extension))
            .ok_or("CELL_METADATA_INVALID: metadata dependency has no content type")?.clone();
        let file = archive.by_name(path).map_err(|error| error.to_string())?;
        if file.size() > native::MAX_PART_BYTES as u64 { return Err("CELL_METADATA_LIMIT: dependency exceeds 16 MiB".into()) }
        let mut bytes = Vec::new();
        file.take(native::MAX_PART_BYTES as u64 + 1).read_to_end(&mut bytes).map_err(|error| error.to_string())?;
        let relationships = native_relations(crate::sheet_shapes::relations(archive, path)?);
        Ok((kind, bytes, relationships))
    }).map(Some)
}

fn attrs<R: BufRead>(
    reader: &NsReader<R>,
    element: &BytesStart<'_>,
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
            return Err("ARRAY_SOURCE_UNMAPPED: namespaced array formula attributes need their source adapter".into());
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

#[cfg(test)]
mod tests {
    use std::io::Cursor;

    use super::read_sheet;

    #[test]
    fn streams_borrowed_coordinates_and_decodes_only_native_formula_content() {
        let xml = br#"<ss:worksheet xmlns:ss="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:vendor="urn:vendor">
          <ss:sheetData><ss:row r="2"><ss:c r="B2" s="7" vendor:cm="123"><ss:v>8</ss:v></ss:c>
            <ss:c cm="&#49;"><ss:f ref="C2:D2" t="array">N(&quot;&amp;&quot;)+<![CDATA[{1,2}]]></ss:f></ss:c>
            <ss:c><vendor:f ref="D2" t="array">bad()</vendor:f><ss:v>2</ss:v></ss:c>
          </ss:row><ss:row><ss:c><ss:f>A2</ss:f></ss:c></ss:row></ss:sheetData></ss:worksheet>"#;
        let result = read_sheet(Cursor::new(xml), &mut 0).expect("worksheet array source parses");
        assert_eq!(result.formula_points, [(1, 2), (2, 0)]);
        let source = &result.arrays[&(1, 2)];
        assert_eq!(source.formula, r#"=N("&")+{1,2}"#);
        assert_eq!(source.reference, "C2:D2");
        assert_eq!(source.cell_metadata_index, Some(1));
    }

    #[test]
    fn malformed_coordinates_still_reject_an_unusable_array_anchor() {
        let xml = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData><row><c r="BAD0"><f t="array" ref="A1">1</f></c></row></sheetData></worksheet>"#;
        assert_eq!(
            read_sheet(Cursor::new(xml), &mut 0).err().as_deref(),
            Some("ARRAY_SOURCE_INVALID: array formula has no valid cell address")
        );
    }
}

fn unqualified_attrs<'input, const COUNT: usize>(
    element: &'input BytesStart<'_>,
    names: [&str; COUNT],
) -> Result<[Option<Cow<'input, str>>; COUNT], String> {
    let mut values = [const { None }; COUNT];
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| error.to_string())?;
        let name = attribute.key.as_ref();
        if let Some(index) = names.iter().position(|&target| name == target) {
            values[index] = Some(
                attribute
                    .normalized_value(XmlVersion::Implicit1_0)
                    .map_err(|error| error.to_string())?,
            );
        } else if attribute.value.contains('&') && name != "xmlns" && !name.contains(':') {
            // Preserve validation of unqualified XML entities on other attributes.
            attribute
                .normalized_value(XmlVersion::Implicit1_0)
                .map_err(|error| error.to_string())?;
        }
    }
    Ok(values)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum WorksheetElement {
    Worksheet,
    SheetData,
    Row,
    Cell,
    Formula,
    Other,
}

impl WorksheetElement {
    fn read<R: BufRead>(
        parent: Option<Self>,
        element: &BytesStart<'_>,
        reader: &NsReader<R>,
    ) -> Self {
        let kind = match (parent, element.local_name().as_ref()) {
            (None, "worksheet") => Self::Worksheet,
            (Some(Self::Worksheet), "sheetData") => Self::SheetData,
            (Some(Self::SheetData), "row") => Self::Row,
            (Some(Self::Row), "c") => Self::Cell,
            (Some(Self::Cell), "f") => Self::Formula,
            _ => return Self::Other,
        };
        if xlsx_parts::spreadsheet_namespace(reader.resolver().resolve_element(element.name()).0) {
            kind
        } else {
            Self::Other
        }
    }
}

struct Capture {
    point: CellPoint,
    source: NativeCellFormulaPayload,
}
fn append(capture: &mut Capture, value: &str) -> Result<(), String> {
    if capture.source.formula.len().saturating_add(value.len()) > MAX_FORMULA_BYTES {
        return Err("ARRAY_SOURCE_LIMIT: formula exceeds 32768 bytes".into());
    }
    capture.source.formula.push_str(value);
    Ok(())
}
fn read_sheet<R: BufRead>(input: R, source_bytes: &mut usize) -> Result<WorksheetFormulas, String> {
    let mut reader = NsReader::from_reader(input);
    let mut buffer = Vec::new();
    let mut path = Vec::<WorksheetElement>::new();
    let mut last_row = None::<Option<u32>>;
    let mut next_col = None::<u16>;
    let mut cell = None;
    let mut capture: Option<Capture> = None;
    let mut result = WorksheetFormulas::default();
    loop {
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| error.to_string())?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let kind = WorksheetElement::read(path.last().copied(), element, &reader);
                let empty = matches!(&event, Event::Empty(_));
                if capture.is_some() {
                    return Err("ARRAY_SOURCE_UNMAPPED: nested markup inside native formula".into());
                }
                if kind == WorksheetElement::Row {
                    let [reference] = unqualified_attrs(element, ["r"])?;
                    let row = match reference {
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
                if kind == WorksheetElement::Cell {
                    let [reference, metadata_index, value_metadata_index] = unqualified_attrs(element, ["r", "cm", "vm"])?;
                    let point = last_row
                        .flatten()
                        .and_then(|row| match reference.as_deref() {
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
                    let parse_index = |metadata_index: Option<Cow<'_, str>>| metadata_index
                        .map(|value| {
                            value
                                .trim()
                                .parse::<u32>()
                                .map_err(|_| "ARRAY_SOURCE_INVALID: invalid cell metadata index")
                        })
                        .transpose();
                    let metadata_index = parse_index(metadata_index)?.filter(|&index| index != 0);
                    let value_metadata_index = parse_index(value_metadata_index)?.filter(|&index| index != 0);
                    if let Some(point) = point {
                        if metadata_index.is_some() || value_metadata_index.is_some() {
                            *source_bytes = source_bytes.saturating_add(64);
                            if *source_bytes > MAX_SOURCE_BYTES { return Err("ARRAY_SOURCE_LIMIT: native metadata cell bindings exceed 64 MiB".into()) }
                            result.metadata.insert(point, (metadata_index, value_metadata_index));
                        }
                    }
                    cell = point.map(|point| (point, metadata_index));
                }
                if kind == WorksheetElement::Formula {
                    if let Some((point, _)) = cell {
                        if result.formula_points.len() == MAX_SOURCE_BYTES / size_of::<CellPoint>()
                        {
                            return Err(
                                "ARRAY_SOURCE_LIMIT: too many native formula coordinates".into()
                            );
                        }
                        result.formula_points.push(point);
                    }
                    let [formula_type] = unqualified_attrs(element, ["t"])?;
                    if formula_type.as_deref() == Some("array") {
                        let attributes = attrs(&reader, element)?;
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
                    path.push(kind);
                } else if kind == WorksheetElement::Cell {
                    cell = None;
                }
            }
            Event::Text(value) => {
                if let Some(capture) = capture.as_mut() {
                    append(capture, &value.xml_content(XmlVersion::Implicit1_0))?;
                }
            }
            Event::CData(value) => {
                if let Some(capture) = capture.as_mut() {
                    append(capture, &value.xml_content(XmlVersion::Implicit1_0))?;
                }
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
                if let Some(capture) = capture.as_mut() {
                    append(capture, &text)?;
                }
            }
            Event::End(_) => {
                let kind = path.pop();
                if kind == Some(WorksheetElement::Formula) {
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
                if kind == Some(WorksheetElement::Cell) {
                    cell = None;
                }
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
