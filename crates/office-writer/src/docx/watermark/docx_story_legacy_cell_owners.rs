//! Recover old snapshot cell addresses from retained parser DTO identities.
//! Current row positions never stand in for original source row positions.
use std::collections::BTreeMap;

use serde_json::Value;

use super::super::ExportError;
use super::{CellKey, block_paths, get, table_writer};

pub(super) fn infer(
    blocks: &[Value],
    part: &str,
    result: &mut BTreeMap<(String, usize, usize), CellKey>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(ExportError::invalid("旧原生单元格来源超过结构深度预算。"));
    }
    for block in blocks {
        if get(block, "type").as_str() != Some("table") {
            if let Some(children) = get(block, "children").as_array() {
                infer(children, part, result, depth + 1)?;
            }
            continue;
        }
        let Some(id) = get(block, "id").as_str() else {
            continue;
        };
        let metadata = get(block, "metadata");
        let original = get(metadata, "source");
        let details = get(original, "details");
        let authored = get(details, "officeTable");
        let original_rows = get(get(authored, "data"), "rows").as_array();
        let current_rows = get(get(metadata, "table"), "rows").as_array();
        let mut source_cells = Vec::new();
        for child in get(original, "children").as_array().into_iter().flatten() {
            match get(child, "type").as_str() {
                Some("table_head") => {
                    source_cells.extend(get(child, "children").as_array().into_iter().flatten())
                }
                Some("table_cell") => source_cells.push(child),
                _ => {}
            }
        }
        for path in block_paths(block, part)? {
            for (index, cell) in source_cells.iter().enumerate() {
                let address = get(cell, "details");
                if get(get(address, "style"), "vMergeContinuation").as_bool() == Some(true) {
                    continue;
                }
                let (Some(row), Some(column)) = (
                    get(address, "rowIndex").as_u64(),
                    get(address, "columnIndex").as_u64(),
                ) else {
                    continue;
                };
                let span = get(address, "rowSpan").as_u64().unwrap_or(1);
                if row >= 1_000_000
                    || column >= 512
                    || span == 0
                    || span > 10_000
                    || row + span > 1_000_000
                {
                    return Err(ExportError::invalid("旧原生单元格来源坐标超过预算。"));
                }
                let saved_cell = if get(authored, "topologyMatches").as_bool() == Some(true) {
                    original_rows
                        .and_then(|rows| rows.get(row as usize))
                        .and_then(|row| get(row, "cells").as_array())
                        .and_then(|cells| {
                            cells
                                .iter()
                                .find(|cell| get(cell, "columnIndex").as_u64() == Some(column))
                        })
                } else {
                    None
                };
                let cell_id = saved_cell
                    .and_then(|cell| get(cell, "id").as_str())
                    .or_else(|| get(cell, "id").as_str())
                    .map(str::to_owned)
                    .unwrap_or_else(|| format!("{id}-cell-{index}"));
                let current_row = current_rows
                    .and_then(|rows| {
                        rows.iter().find(|row| {
                            get(row, "cells").as_array().is_some_and(|cells| {
                                cells
                                    .iter()
                                    .any(|cell| get(cell, "id").as_str() == Some(cell_id.as_str()))
                            })
                        })
                    })
                    .and_then(|row| get(row, "id").as_str());
                for offset in 0..span {
                    let source_row = row + offset;
                    let row_id = if offset == 0 {
                        current_row.map(str::to_owned)
                    } else {
                        None
                    }
                    .or_else(|| {
                        original_rows
                            .and_then(|rows| rows.get(source_row as usize))
                            .and_then(|row| get(row, "id").as_str())
                            .map(str::to_owned)
                    })
                    .unwrap_or_else(|| format!("{id}-row-{source_row}"));
                    let key = (path.clone(), source_row as usize, column as usize);
                    let value = (id.to_owned(), row_id, cell_id.clone());
                    if result.len() >= 1_000_000 && !result.contains_key(&key) {
                        return Err(ExportError::invalid("旧原生单元格来源数量超过预算。"));
                    }
                    if result
                        .insert(key, value.clone())
                        .is_some_and(|previous| previous != value)
                    {
                        return Err(ExportError::invalid("旧原生单元格来源存在冲突身份。"));
                    }
                }
            }
        }
        for group in table_writer::content_groups(get(metadata, "table"))? {
            infer(group.blocks, part, result, depth + 1)?;
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use serde_json::{Value, json};

    const PART: &str = "word/header1.xml";

    fn table(rows: Vec<Value>, source_cells: Vec<Value>) -> Value {
        json!({ "id": "table", "type": "table", "metadata": {
            "sourceRefs": [{ "partName": PART, "nodeId": "source/word/header1.xml/story/tbl[0]" }],
            "table": { "rows": rows },
            "source": { "type": "table", "children": source_cells, "details": { "officeTable": {
                "topologyMatches": true, "data": { "rows": [
                    { "id": "row-a", "cells": [{ "id": "empty", "columnIndex": 0 }] },
                    { "id": "row-b", "cells": [{ "id": "second", "columnIndex": 0 }] }
                ] }
            } } }
        } })
    }

    fn source_cell(row: usize, span: usize) -> Value {
        json!({ "type": "table_cell", "children": [], "details": {
            "rowIndex": row, "columnIndex": 0, "rowSpan": span
        } })
    }

    fn row(id: &str, cell: &str, span: usize) -> Value {
        json!({ "id": id, "cells": [{ "id": cell, "columnIndex": 0,
            "rowSpan": span, "colSpan": 1, "blocks": [] }] })
    }

    #[test]
    fn inserting_a_row_never_reassigns_an_original_empty_cell_to_the_new_position() {
        let block = table(
            vec![
                row("new", "new-empty", 1),
                row("row-a", "empty", 1),
                row("row-b", "second", 1),
            ],
            vec![source_cell(0, 1), source_cell(1, 1)],
        );
        let mut owners = BTreeMap::new();
        super::infer(&[block], PART, &mut owners, 0).expect("valid original empty cells");
        assert_eq!(
            owners.get(&("tbl[0]".into(), 0, 0)),
            Some(&("table".into(), "row-a".into(), "empty".into()))
        );
        assert_eq!(
            owners.get(&("tbl[0]".into(), 1, 0)),
            Some(&("table".into(), "row-b".into(), "second".into()))
        );
    }

    #[test]
    fn empty_vertical_continuations_keep_their_original_physical_row_owner() {
        let continuation = json!({ "type": "table_cell", "children": [], "details": {
            "rowIndex": 1, "columnIndex": 0, "style": { "vMergeContinuation": true }
        } });
        let block = table(
            vec![
                row("new", "new-empty", 1),
                row("row-a", "empty", 2),
                json!({ "id": "row-b", "cells": [] }),
            ],
            vec![source_cell(0, 2), continuation],
        );
        let mut owners = BTreeMap::new();
        super::infer(&[block], PART, &mut owners, 0).expect("valid merged continuation");
        assert_eq!(
            owners.get(&("tbl[0]".into(), 1, 0)),
            Some(&("table".into(), "row-b".into(), "empty".into()))
        );
        assert_eq!(owners.len(), 2);
    }

    #[test]
    fn moved_and_deleted_source_cells_never_borrow_a_different_current_cell_identity() {
        let block = table(
            vec![row("row-b", "second", 1), row("new", "replacement", 1)],
            vec![source_cell(0, 1), source_cell(1, 1)],
        );
        let mut owners = BTreeMap::new();
        super::infer(&[block], PART, &mut owners, 0).expect("source identity survives deletion");
        assert_eq!(
            owners.get(&("tbl[0]".into(), 0, 0)),
            Some(&("table".into(), "row-a".into(), "empty".into()))
        );
        assert_eq!(
            owners.get(&("tbl[0]".into(), 1, 0)),
            Some(&("table".into(), "row-b".into(), "second".into()))
        );
    }

    #[test]
    fn conflicting_original_identities_and_out_of_budget_addresses_are_rejected() {
        let mut conflicting = table(vec![row("row-a", "empty", 1)], vec![source_cell(0, 1)]);
        let mut second = conflicting.clone();
        second["id"] = json!("different-table");
        let mut owners = BTreeMap::new();
        assert!(
            super::infer(&[conflicting.clone(), second], PART, &mut owners, 0).is_err(),
            "one source cell cannot have two current owners"
        );
        conflicting["metadata"]["source"]["children"][0]["details"]["rowIndex"] = json!(1_000_000);
        assert!(
            super::infer(&[conflicting], PART, &mut BTreeMap::new(), 0).is_err(),
            "source coordinates must remain within the bounded mapping"
        );
    }
}
