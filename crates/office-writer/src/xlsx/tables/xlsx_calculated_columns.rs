//! Write native fixed and dynamic array anchors and table per-cell array intent.
//! ONLYOFFICE core 17bd0351dd: Worksheets/SheetData.cpp pairs the array expression
//! with its own result reference; ordinary child caches do not get independent formulas.
//! ONLYOFFICE SDK 9.4 Cb.prototype.q7i assigns XLDAPR to a dynamic formula anchor
//! and does not require a multi-cell result to register that metadata record.
use super::{CellInput, WorkbookInput, cell_from_entry, cell_metadata, cell_ref, esc};
use crate::{ExportError, ExportWarning};
use office_io_common::dynamic_array_metadata::DynamicArrayProperties;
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
fn footprint_end(
    size: Option<&Value>,
    cell: &CellInput,
) -> Result<Option<(u32, u32)>, ExportError> {
    let Some(size) = size else {
        return Ok(None);
    };
    let invalid = || {
        ExportError::invalid(
            "ARRAY_FORMULA_INVALID: array dimensions exceed the worksheet or have no valid anchor",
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
) -> Result<bool, ExportError> {
    let mut has_dynamic = false;
    let source = cell_metadata::catalog(workbook)?;
    let part = office_io_common::native_cell_metadata::MetadataPart::new(source.as_ref())
        .map_err(ExportError::invalid)?;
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
            let unresolved_valid = unresolved.is_some_and(|source| {
                source.get("formula").and_then(Value::as_str) == cell.formula.as_deref()
            });
            if let Some(source) = unresolved.filter(|_| unresolved_valid) {
                cell_metadata::preserve_unresolved(&cell, source, &part)?;
            }
            let native = metadata
                .get("nativeFormula")
                .or_else(|| unresolved.filter(|_| unresolved_valid));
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
            let imported_dynamic = native
                .filter(|_| native_valid)
                .and_then(|marker| marker.get("dynamic"));
            let spill = metadata
                .get("formulaSpill")
                .filter(|spill| spill.get("version").and_then(Value::as_u64) == Some(1));
            let blocked = metadata.get("formulaSpillBlocked").and_then(Value::as_str)
                == Some(formula)
                && metadata.get("formulaError").and_then(Value::as_str) == Some("#SPILL!");
            let dynamic = if let Some(properties) = imported_dynamic {
                if native.is_some_and(|marker| marker.get("fixed").is_some()) {
                    return Err(ExportError::invalid(
                        "ARRAY_FORMULA_INVALID: array cannot be both dynamic and fixed",
                    ));
                }
                Some(DynamicArrayProperties::new(
                    properties
                        .get("collapsed")
                        .and_then(Value::as_bool)
                        .ok_or_else(|| {
                            ExportError::invalid(
                                "ARRAY_FORMULA_INVALID: dynamic array properties are invalid",
                            )
                        })?,
                ))
            } else if !native_valid && !generated_valid && (spill.is_some() || blocked) {
                Some(DynamicArrayProperties::new(false))
            } else {
                None
            };
            if !native_valid && !generated_valid && dynamic.is_none() {
                if native.is_some()
                    || generated.is_some_and(|source| {
                        source.get("formulaIsArray").and_then(Value::as_bool) == Some(true)
                    })
                {
                    warnings.push(ExportWarning::new("ARRAY_FORMULA_PROVENANCE_STALE", format!("{}!{}: current formula no longer matches retained CSE intent; stale metadata did not replace the authored formula", sheet.name, cell_ref(cell.row.unwrap_or(0), cell.col.unwrap_or(0)))));
                }
                continue;
            }
            let attrs = if unresolved_valid {
                let mut attrs = native
                    .and_then(|source| source.get("attributes"))
                    .cloned()
                    .unwrap_or_else(|| json!({}));
                if let Some(attrs) = attrs.as_object_mut() {
                    attrs.remove("t");
                    attrs.remove("ref");
                }
                attributes(Some(&attrs))?
            } else if native_valid {
                attributes(native.and_then(|source| source.get("attributes")))?
            } else {
                BTreeMap::new()
            };
            let mut marker = json!({ "type": "array", "formula": formula, "attributes": attrs });
            if let Some(dynamic) = dynamic {
                if footprint_end(spill, &cell)?.is_some() {
                    marker["dynamic"]["footprint"] = spill.cloned().unwrap_or(Value::Null);
                }
                marker["dynamic"]["collapsed"] = json!(dynamic.collapsed);
                has_dynamic = true;
            } else if let Some(native) = native.filter(|_| native_valid) {
                if unresolved_valid {
                    let footprint = native.get("footprint").cloned().or_else(|| {
                        let range = native.get("reference").and_then(Value::as_str)
                            .and_then(office_io_common::sheet_table_source::range)?;
                        Some(json!({"rows": range[2] - range[0] + 1, "columns": range[3] - range[1] + 1}))
                    }).ok_or_else(|| ExportError::invalid("ARRAY_FORMULA_UNMAPPED: retained array has no valid footprint"))?;
                    footprint_end(Some(&footprint), &cell)?;
                    marker["retained"] = footprint;
                } else if footprint_end(native.get("fixed"), &cell)?.is_some() {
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
    Ok(has_dynamic)
}

pub(super) fn array_marker(cell: &CellInput) -> Option<&Value> {
    let marker = cell
        .metadata
        .as_ref()
        .and_then(|metadata| metadata.get("nativeFormula"))?;
    (marker.get("type").and_then(Value::as_str) == Some("array")
        && cell.formula.as_ref().is_some()
        && marker.get("formula").and_then(Value::as_str) == cell.formula.as_deref())
    .then_some(marker)
}

pub(super) fn array_end(
    marker: &Value,
    cell: &CellInput,
) -> Result<Option<(u32, u32)>, ExportError> {
    let size = marker
        .get("dynamic")
        .and_then(|properties| properties.get("footprint"))
        .or_else(|| marker.get("fixed"))
        .or_else(|| marker.get("retained"));
    footprint_end(size, cell)
}

pub(super) fn xml_attributes(cell: &CellInput, reference: &str) -> String {
    let Some(marker) = array_marker(cell) else {
        return String::new();
    };
    // `prepare` validated the marker, including the current anchor coordinates.
    let reference = match array_end(marker, cell) {
        Ok(Some((row, col))) if cell.row != Some(row) || cell.col != Some(col) => {
            format!("{reference}:{}", cell_ref(row, col))
        }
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
        if metadata
            .get("formulaSpillBlocked")
            .is_some_and(|value| Some(value) == previous.as_ref())
        {
            metadata.insert("formulaSpillBlocked".into(), Value::String(formula.clone()));
        }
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
