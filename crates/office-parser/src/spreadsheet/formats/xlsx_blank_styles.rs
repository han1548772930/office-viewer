//! Preserve sparse XLSX format-only cells dropped by rxls 0.1.4.
//!
//! Behavior reference: ONLYOFFICE core, OOXML/XlsxFormat/Worksheets/SheetData.cpp,
//! CCell::fromXML reads attributes before the empty-node return. Inspected in
//! cryptpad/onlyoffice-x2t-wasm at 17bd0351dd86be42e98382086938e18969a4e7ab.
//! Independent adapter; XFs are resolved by the existing rxls style engine.

use std::collections::{BTreeMap, BTreeSet};
use std::io::{BufReader, Cursor};

use quick_xml::NsReader;
use quick_xml::events::Event;
use zip::ZipArchive;

use crate::model::{CellPayload, DimensionPayload, SheetPayload};
use crate::{parser, workbook_style_catalog, xlsx_parts};

pub(crate) fn restore(bytes: &[u8], sheets: &mut [SheetPayload]) -> Result<(), String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let mut missing = Vec::new();
    let mut ids = BTreeSet::new();
    let mut total = 0usize;
    for part in &parts.sheets {
        let Some(sheet_index) = sheets.iter().position(|sheet| sheet.name == part.name) else {
            continue;
        };
        let known: BTreeSet<_> = sheets[sheet_index]
            .cells
            .iter()
            .map(|cell| (cell.row, cell.col))
            .collect();
        let entry = archive
            .by_name(&part.path)
            .map_err(|error| error.to_string())?;
        let mut reader = NsReader::from_reader(BufReader::new(entry));
        let mut buffer = Vec::new();
        let mut path = Vec::new();
        let mut positions = BTreeMap::new();
        loop {
            let event = reader
                .read_event_into(&mut buffer)
                .map_err(|error| error.to_string())?;
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(node) | Event::Empty(node) => {
                    let (namespace, local) = reader.resolver().resolve_element(node.name());
                    let standard = xlsx_parts::spreadsheet_namespace(namespace);
                    let name = local.as_ref().to_owned();
                    if standard && name == "c" && path == ["worksheet", "sheetData", "row"] {
                        let attrs = xlsx_parts::unqualified_attributes(&reader, &node)?;
                        if let Some(position) = attrs
                            .get("r")
                            .and_then(|value| parser::parse_cell_address(value))
                        {
                            // Duplicate coordinates follow the last authored style, including a
                            // final cell without an explicit style. Never overwrite live values.
                            positions.remove(&position);
                            if !known.contains(&position)
                                && let Some(index) = attrs.get("s")
                            {
                                let id = index
                                    .parse::<u16>()
                                    .map_err(|_| "XLSX_BLANK_STYLE_INVALID: invalid XF index")?;
                                positions.insert(position, id);
                                if positions.len() + total > 1_048_576 {
                                    return Err(
                                        "XLSX_BLANK_STYLE_LIMIT: sparse style budget exceeded"
                                            .into(),
                                    );
                                }
                            }
                        }
                    }
                    if !empty {
                        path.push(if standard { name } else { String::new() });
                    }
                }
                Event::End(_) => {
                    path.pop();
                }
                Event::DocType(_) => {
                    return Err("XLSX_BLANK_STYLE_INVALID: DTD is unsupported".into());
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        total += positions.len();
        ids.extend(positions.values().copied());
        missing.push((sheet_index, positions));
    }
    if ids.is_empty() {
        return Ok(());
    }
    let read_resource = |archive: &mut ZipArchive<Cursor<&[u8]>>,
                         kind: &str|
     -> Result<Option<String>, String> {
        let relationships: Vec<_> = parts
            .relationships
            .values()
            .filter(|rel| rel.kind == kind)
            .collect();
        if relationships.len() > 1 || relationships.first().is_some_and(|rel| rel.external) {
            return Err(format!(
                "XLSX_BLANK_STYLE_INVALID: ambiguous or external {kind}"
            ));
        }
        relationships
            .first()
            .map(|rel| {
                let target = xlsx_parts::resolve_target(&parts.workbook_path, &rel.target)
                    .ok_or_else(|| format!("XLSX_BLANK_STYLE_INVALID: invalid {kind} target"))?;
                xlsx_parts::required_xml_part(archive, &target)
            })
            .transpose()
    };
    let Some(styles) = read_resource(&mut archive, "styles")? else {
        return Ok(());
    };
    let theme = read_resource(&mut archive, "theme")?;
    let projection = workbook_style_catalog::style_package(&styles, theme.as_deref(), &ids)
        .map_err(|error| error.to_string())?;
    let catalog =
        crate::workbook_reader::open(&projection).map_err(|error| format!("{error:?}"))?;
    let source = catalog
        .sheets
        .first()
        .ok_or("XLSX_BLANK_STYLE_INVALID: no style projection")?;
    let mut resolved = BTreeMap::new();
    for (row, id) in ids.into_iter().enumerate() {
        let style = source
            .resolved_cell_style(row as u32, 0)
            .ok_or("XLSX_BLANK_STYLE_INVALID: missing resolved XF")?;
        resolved.insert(id, style);
    }
    for (sheet_index, positions) in missing {
        let sheet = &mut sheets[sheet_index];
        for ((row, col), id) in positions {
            let style = resolved
                .get(&id)
                .ok_or("XLSX_BLANK_STYLE_INVALID: unresolved XF")?;
            sheet.cells.push(CellPayload {
                row,
                col,
                value: serde_json::Value::Null,
                data_type: "blank".into(),
                cached_data_type: None,
                image: None,
                metadata: None,
                display: String::new(),
                formula: None,
                native_formula: None,
                style: Some(parser::style_payload(style)),
                rich_text: Vec::new(),
                hyperlink: None,
                hyperlink_tooltip: None,
                sparkline: None,
                direct_style_properties: None,
                authored_style: None,
            });
            if let Some(dimensions) = &mut sheet.dimensions {
                dimensions.first_row = dimensions.first_row.min(row);
                dimensions.first_col = dimensions.first_col.min(col);
                dimensions.last_row = dimensions.last_row.max(row);
                dimensions.last_col = dimensions.last_col.max(col);
            } else {
                sheet.dimensions = Some(DimensionPayload {
                    first_row: row,
                    first_col: col,
                    last_row: row,
                    last_col: col,
                });
            }
        }
        sheet.cells.sort_by_key(|cell| (cell.row, cell.col));
    }
    Ok(())
}
