//! Write native CSE anchors, including fixed worksheet regions and table per-cell intent.
//! ONLYOFFICE core 17bd0351dd: Worksheets/SheetData.cpp pairs the array expression
//! with its own result reference; ordinary child caches do not get independent formulas.
use super::{CellInput, WorkbookInput, cell_from_entry, cell_ref, esc};
use crate::{ExportError, ExportWarning};
use serde_json::{Value, json};
use std::collections::BTreeMap;

fn attributes(value: Option<&Value>) -> Result<BTreeMap<String, String>, ExportError> {
    let Some(value) = value else {
        return Ok(BTreeMap::new());
    };
    let object = value.as_object().ok_or_else(|| {
        ExportError::invalid("ARRAY_FORMULA_INVALID: native attributes must be an object")
    })?;
    object
        .iter()
        .map(|(key, value)| {
            if key.is_empty()
                || !key.bytes().enumerate().all(|(index, byte)| {
                    byte.is_ascii_alphabetic()
                        || byte == b'_'
                        || index > 0 && (byte.is_ascii_digit() || matches!(byte, b'.' | b'-'))
                })
                || matches!(key.as_str(), "xmlns" | "t" | "ref")
            {
                return Err(ExportError::invalid(
                    "ARRAY_FORMULA_INVALID: invalid or managed native formula attribute",
                ));
            }
            let value = value.as_str().ok_or_else(|| {
                ExportError::invalid("ARRAY_FORMULA_INVALID: native attributes must be strings")
            })?;
            if value.chars().any(|character| {
                character < ' ' && !matches!(character, '\t' | '\r' | '\n')
                    || matches!(character, '\u{fffe}' | '\u{ffff}')
            }) {
                return Err(ExportError::invalid(
                    "ARRAY_FORMULA_INVALID: native attribute contains invalid XML text",
                ));
            }
            Ok((key.clone(), value.to_owned()))
        })
        .collect()
}
fn fixed_end(marker: &Value, cell: &CellInput) -> Result<Option<(u32, u32)>, ExportError> {
    let Some(size) = marker.get("fixed") else {
        return Ok(None);
    };
    let invalid = || {
        ExportError::invalid(
            "ARRAY_FORMULA_INVALID: fixed array dimensions exceed the worksheet or have no valid anchor",
        )
    };
    let dimension = |name| {
        size.get(name)
            .and_then(Value::as_u64)
            .and_then(|value| u32::try_from(value).ok())
            .filter(|&value| value != 0)
    };
    let rows = dimension("rows").ok_or_else(invalid)?;
    let columns = dimension("columns").ok_or_else(invalid)?;
    let end_row = cell
        .row
        .and_then(|row| row.checked_add(rows - 1))
        .filter(|&row| row < 1_048_576)
        .ok_or_else(invalid)?;
    let end_col = cell
        .col
        .and_then(|col| col.checked_add(columns - 1))
        .filter(|&col| col < 16_384)
        .ok_or_else(invalid)?;
    Ok(Some((end_row, end_col)))
}

pub(super) fn prepare(
    workbook: &mut WorkbookInput,
    warnings: &mut Vec<ExportWarning>,
) -> Result<(), ExportError> {
    let tables = &workbook.tables;
    for sheet in &mut workbook.sheets {
        for (key, value) in &mut sheet.cells {
            let Some(cell) = cell_from_entry(key, value) else {
                continue;
            };
            let Some(metadata) = cell.metadata.as_ref().and_then(Value::as_object) else {
                continue;
            };
            let unresolved = metadata.get("unresolvedNativeFormula");
            if unresolved.is_some_and(|source| {
                source.get("formula").and_then(Value::as_str) == cell.formula.as_deref()
            }) {
                return Err(ExportError::unsupported(
                    "ARRAY_FORMULA_UNMAPPED: the imported array references unclassified cell metadata; writing it as a fixed array could change its semantics",
                ));
            }
            let native = metadata.get("nativeFormula");
            let generated = metadata.get("tableCalculatedColumn");
            let Some(formula) = cell
                .formula
                .as_deref()
                .filter(|formula| !formula.is_empty())
            else {
                continue;
            };
            let native_valid = native.is_some_and(|source| {
                source.get("type").and_then(Value::as_str) == Some("array")
                    && source.get("formula").and_then(Value::as_str) == Some(formula)
            });
            let generated_valid = generated.is_some_and(|source| {
                source.get("formulaIsArray").and_then(Value::as_bool) == Some(true)
                    && source.get("formula").and_then(Value::as_str) == Some(formula)
                    && tables.iter().any(|table| {
                        Some(table.id.as_str()) == source.get("tableId").and_then(Value::as_str)
                            && table.sheet_id == sheet.id
                            && table
                                .range
                                .start_row
                                .zip(table.range.end_row)
                                .zip(table.range.start_col)
                                .is_some_and(|((first, last), col)| {
                                    cell.row.is_some_and(|row| {
                                        row >= first + u32::from(table.show_header_row)
                                            && last
                                                .checked_sub(u32::from(table.show_totals_row))
                                                .is_some_and(|last| row <= last)
                                    }) && cell
                                        .col
                                        .and_then(|column| column.checked_sub(col))
                                        .and_then(|column| table.columns.get(column as usize))
                                        .is_some_and(|column| {
                                            Some(column.id.as_str())
                                                == source.get("columnId").and_then(Value::as_str)
                                        })
                                })
                    })
            });
            if !native_valid && !generated_valid {
                if native.is_some()
                    || generated.is_some_and(|source| {
                        source.get("formulaIsArray").and_then(Value::as_bool) == Some(true)
                    })
                {
                    warnings.push(ExportWarning::new("ARRAY_FORMULA_PROVENANCE_STALE", format!("{}!{}: current formula no longer matches retained CSE intent; stale metadata did not replace the authored formula", sheet.name, cell_ref(cell.row.unwrap_or(0), cell.col.unwrap_or(0)))));
                }
                continue;
            }
            let attrs = if native_valid {
                attributes(native.and_then(|source| source.get("attributes")))?
            } else {
                BTreeMap::new()
            };
            let mut marker = json!({ "type": "array", "formula": formula, "attributes": attrs });
            if let Some(native) = native.filter(|_| native_valid) {
                if fixed_end(native, &cell)?.is_some() {
                    marker["fixed"] = native["fixed"].clone();
                }
            }
            let root = value.as_object_mut().ok_or_else(|| {
                ExportError::invalid("ARRAY_FORMULA_INVALID: source cell must be an object")
            })?;
            let metadata = root
                .entry("metadata")
                .or_insert_with(|| json!({}))
                .as_object_mut()
                .ok_or_else(|| {
                    ExportError::invalid("ARRAY_FORMULA_INVALID: metadata must be an object")
                })?;
            metadata.insert("nativeFormula".into(), marker);
        }
    }
    Ok(())
}
pub(super) fn xml_attributes(cell: &CellInput, reference: &str) -> String {
    let Some(marker) = cell
        .metadata
        .as_ref()
        .and_then(|metadata| metadata.get("nativeFormula"))
    else {
        return String::new();
    };
    if marker.get("type").and_then(Value::as_str) != Some("array")
        || marker.get("formula").and_then(Value::as_str) != cell.formula.as_deref()
    {
        return String::new();
    }
    // `prepare` validated the marker, including the current anchor coordinates.
    let reference = match fixed_end(marker, cell) {
        Ok(Some((row, col))) => format!("{reference}:{}", cell_ref(row, col)),
        _ => reference.to_owned(),
    };
    let mut result = format!(" t=\"array\" ref=\"{reference}\"");
    if let Some(attributes) = marker.get("attributes").and_then(Value::as_object) {
        for (key, value) in attributes {
            if let Some(value) = value.as_str() {
                result.push_str(&format!(" {key}=\"{}\"", esc(value)));
            }
        }
    }
    result
}

pub(super) fn set_formula(cell: &mut Value, formula: String) -> Result<(), ExportError> {
    let root = cell.as_object_mut().ok_or_else(|| {
        ExportError::invalid("ARRAY_FORMULA_INVALID: formula owner is not an object")
    })?;
    let previous = root.get("formula").cloned();
    if let Some(metadata) = root.get_mut("metadata").and_then(Value::as_object_mut) {
        for key in [
            "nativeFormula",
            "tableCalculatedColumn",
            "unresolvedNativeFormula",
        ] {
            if let Some(source) = metadata.get_mut(key).and_then(Value::as_object_mut) {
                if source.get("formula") == previous.as_ref() {
                    source.insert("formula".into(), Value::String(formula.clone()));
                }
            }
        }
    }
    root.insert("formula".into(), Value::String(formula));
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn controlled_formula_rewrites_cannot_clear_unmapped_multi_cell_array_protection() {
        let mut cell = json!({ "row": 1, "col": 1, "formula": "=SUM(A2:A2)", "metadata": {
            "unresolvedNativeFormula": { "type": "array", "reference": "B2:C3", "formula": "=SUM(A2:A2)" }
        } });
        set_formula(&mut cell, "=SUM(A3:A3)".into()).unwrap();
        assert_eq!(
            cell["metadata"]["unresolvedNativeFormula"]["formula"],
            "=SUM(A3:A3)"
        );
        let mut workbook: WorkbookInput = serde_json::from_value(
            json!({ "sheets": [{ "id": "data", "name": "Data", "cells": { "1:1": cell } }] }),
        )
        .unwrap();
        assert!(prepare(&mut workbook, &mut Vec::new()).is_err());
    }
}
