//! Native named ranges for choices that Excel cannot preserve in a list literal.

use std::collections::BTreeSet;

use office_io_common::sheet_validation_source as source;
use serde_json::{Map, Value, json};

use crate::{ExportError, ExportWarning};

use super::super::{SheetInput, WorkbookInput, column_name};

const MAX_ROWS: usize = 1_048_576;
const MAX_COLUMNS: usize = 16_384;
const MAX_CELL_TEXT: usize = 32_767;

/// Allocate actual Excel text cells and bind their ranges through hidden names.
pub(in super::super) fn prepare_list_sources(
    workbook: &mut WorkbookInput,
    warnings: &mut Vec<ExportWarning>,
) -> Result<(), ExportError> {
    let sheet_name = (1usize..)
        .map(|ordinal| format!("{}_{ordinal}", source::NATIVE_LIST_SHEET_PREFIX))
        .find(|name| {
            workbook
                .sheets
                .iter()
                .all(|sheet| !sheet.name.eq_ignore_ascii_case(name) && sheet.id != helper_id(name))
        })
        .ok_or_else(|| ExportError::invalid("Could not reserve an XLSX validation source sheet"))?;
    let mut used_names = BTreeSet::new();
    let metadata = workbook
        .sheets
        .iter()
        .filter_map(|sheet| sheet.metadata.as_ref())
        .chain(workbook.metadata.iter());
    for metadata in metadata {
        for key in ["definedNames", "localDefinedNames"] {
            if let Some(names) = metadata.get(key).and_then(Value::as_array) {
                for name in names {
                    if let Some(name) = name.get("name").and_then(Value::as_str) {
                        used_names.insert(name.to_ascii_lowercase());
                    }
                }
            }
        }
    }
    let mut cells = Map::new();
    let mut names = Vec::new();
    let mut row = 1usize;
    let mut column = 0usize;
    let mut ordinal = 1usize;
    let mut remaining_cells = source::WORKBOOK_ELEMENT_LIMIT;
    for sheet in &mut workbook.sheets {
        for rule in &mut sheet.data_validations {
            let multiple = rule.validation_type == "listMultiple";
            if !multiple && rule.validation_type != "list" {
                continue;
            }
            let Some(labels) = rule.formula1.as_deref().and_then(inline_choices) else {
                continue;
            };
            if labels.is_empty() {
                continue;
            }
            if labels.len() >= MAX_ROWS || labels.iter().any(|label| !representable(label)) {
                return Err(ExportError::unsupported(format!(
                    "Worksheet {:?} list validation {:?} exceeds the XLSX range or text limit",
                    sheet.name, rule.id
                )));
            }
            if !multiple && !requires_range(&labels) {
                continue;
            }
            remaining_cells = remaining_cells.checked_sub(labels.len()).ok_or_else(|| {
                ExportError::unsupported(
                    "The workbook exceeds the XLSX validation source cell budget",
                )
            })?;
            if row + labels.len() > MAX_ROWS {
                column += 1;
                row = 1;
            }
            if column >= MAX_COLUMNS || names.len() >= source::RANGE_LIMIT {
                return Err(ExportError::unsupported(
                    "The workbook exceeds the XLSX validation source range limit",
                ));
            }
            let fingerprint = source::native_list_fingerprint(labels.iter().map(String::as_str));
            let kind = if multiple { 'M' } else { 'S' };
            let alias = loop {
                let candidate = format!(
                    "{}{kind}_{ordinal}_{fingerprint}",
                    source::NATIVE_LIST_NAME_PREFIX
                );
                ordinal += 1;
                if used_names.insert(candidate.to_ascii_lowercase()) {
                    break candidate;
                }
            };
            let letter = column_name(column as u32);
            let first = row + 1;
            let end = row + labels.len();
            let reference = format!("='{sheet_name}'!${letter}${first}:${letter}${end}");
            names.push(json!({ "name": alias, "refersTo": reference, "hidden": true }));
            for label in labels {
                cells.insert(
                    format!("{row}:{column}"),
                    json!({ "value": label, "dataType": "text" }),
                );
                row += 1;
            }
            rule.native_list_alias = Some(alias);
        }
    }
    if names.is_empty() {
        return Ok(());
    }
    let metadata = workbook
        .metadata
        .get_or_insert_with(|| json!({}))
        .as_object_mut()
        .ok_or_else(|| ExportError::invalid("Workbook metadata must be an object"))?;
    let defined_names = metadata
        .entry("definedNames")
        .or_insert_with(|| json!([]))
        .as_array_mut()
        .ok_or_else(|| ExportError::invalid("Workbook defined names must be an array"))?;
    let count = names.len();
    defined_names.extend(names);
    cells.insert(
        "0:0".into(),
        json!({ "value": source::NATIVE_LIST_MARKER, "dataType": "text" }),
    );
    workbook.sheets.push(SheetInput {
        id: helper_id(&sheet_name),
        name: sheet_name,
        visible: false,
        validation_source: true,
        default_column_width: Some(112.0),
        cells,
        metadata: Some(json!({ "hiddenState": "veryHidden" })),
        ..SheetInput::default()
    });
    warnings.push(ExportWarning::new(
        "XLSX_VALIDATION_SOURCE_RANGES",
        format!("Wrote {count} data validation lists as native Excel ranges."),
    ));
    Ok(())
}

fn helper_id(name: &str) -> String {
    format!("office-validation-lists:{name}")
}

fn representable(label: &str) -> bool {
    label.encode_utf16().count() <= MAX_CELL_TEXT
        && label.chars().all(|character| {
            matches!(character, '\t' | '\n' | '\r' | ' '..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')
        })
}

fn requires_range(labels: &[String]) -> bool {
    let units = labels.iter().map(|label| {
        label.encode_utf16().count() + label.bytes().filter(|byte| *byte == b'"').count()
    });
    units.sum::<usize>() + labels.len() + 1 > 255
        || labels
            .iter()
            .any(|label| label.contains([',', '\t', '\r', '\n']) || label.trim() != label)
}

fn inline_choices(formula: &str) -> Option<Vec<String>> {
    let text = formula.trim();
    if text.starts_with('[') {
        return serde_json::from_str::<Vec<String>>(text)
            .ok()
            .map(|labels| {
                labels
                    .into_iter()
                    .filter(|label| !label.is_empty())
                    .collect()
            });
    }
    let content = text.strip_prefix('"')?.strip_suffix('"')?;
    let mut labels = Vec::new();
    let mut label = String::new();
    let mut quoted = false;
    let mut characters = content.chars().peekable();
    while let Some(character) = characters.next() {
        if character == '"' && characters.peek() == Some(&'"') && (quoted || !label.is_empty()) {
            label.push('"');
            characters.next();
        } else if character == '"' && (quoted || label.is_empty()) {
            quoted = !quoted;
        } else if character == ',' && !quoted {
            if !label.trim().is_empty() {
                labels.push(label.trim().to_owned());
            }
            label.clear();
        } else {
            label.push(character);
        }
    }
    if !label.trim().is_empty() {
        labels.push(label.trim().to_owned());
    }
    Some(labels)
}
