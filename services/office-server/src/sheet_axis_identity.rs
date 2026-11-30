//! Locate a grid coordinate by its stable row and column origin intervals.

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::mutations;
use crate::protocol::{Path, Segment};

const ROWS: usize = 1_048_576;
const COLUMNS: usize = 16_384;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct CellOrigin {
    row: AxisOrigin,
    column: AxisOrigin,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AxisOrigin {
    origin: String,
    index: usize,
}

pub(crate) fn coordinates(path: &[Segment]) -> Option<(usize, usize)> {
    let [
        Segment::Key(sheets),
        Segment::Id(_),
        Segment::Key(cells),
        Segment::Key(address),
    ] = path
    else {
        return None;
    };
    if sheets != "sheets" || cells != "cells" {
        return None;
    }
    let (row, column) = address.split_once(':')?;
    let (row, column) = (row.parse::<usize>().ok()?, column.parse::<usize>().ok()?);
    (row < ROWS && column < COLUMNS && address == &format!("{row}:{column}"))
        .then_some((row, column))
}

struct Run<'a> {
    origin: &'a str,
    first: usize,
    length: usize,
}

impl<'a> Run<'a> {
    fn read(value: &'a Value, limit: usize) -> Option<Self> {
        let origin = value
            .get("origin")?
            .as_str()
            .filter(|origin| !origin.is_empty())?;
        let first = usize::try_from(value.get("first")?.as_u64()?).ok()?;
        let length = usize::try_from(value.get("length")?.as_u64()?).ok()?;
        (length > 0 && first.checked_add(length)? <= limit).then_some(Self {
            origin,
            first,
            length,
        })
    }
}

fn first_origin(runs: Option<&Value>, coordinate: usize, limit: usize) -> Option<(&str, usize)> {
    let Some(runs) = runs else {
        return Some(("original", coordinate));
    };
    let mut position = 0usize;
    for value in runs.as_array()? {
        let run = Run::read(value, limit)?;
        let end = position.checked_add(run.length)?;
        if end > limit {
            return None;
        }
        if coordinate < end {
            return Some((run.origin, run.first + coordinate - position));
        }
        position = end;
    }
    None
}

fn find_origin(runs: Option<&Value>, origin: &str, index: usize, limit: usize) -> Option<usize> {
    let Some(runs) = runs else {
        return (origin == "original").then_some(index);
    };
    let mut coordinate = None;
    let mut position = 0usize;
    for value in runs.as_array()? {
        let run = Run::read(value, limit)?;
        if run.origin == origin && index >= run.first && index < run.first + run.length {
            if coordinate.is_some() {
                return None;
            }
            coordinate = Some(position + index - run.first);
        }
        position = position.checked_add(run.length)?;
        if position > limit {
            return None;
        }
    }
    (position == limit).then_some(coordinate).flatten()
}

fn axis_runs<'a>(sheet: &'a Value, axis: &str) -> Option<&'a Value> {
    sheet
        .pointer("/metadata/officeAxisIdentity")
        .and_then(|state| state.get(axis))
}

pub(crate) fn origin(
    model: &Value,
    path: &[Segment],
    row: usize,
    column: usize,
) -> Option<CellOrigin> {
    let sheet = mutations::read(model, &path[..2]).ok()?;
    let (row_id, row_index) = first_origin(axis_runs(sheet, "row"), row, ROWS)?;
    let (column_id, column_index) = first_origin(axis_runs(sheet, "column"), column, COLUMNS)?;
    Some(CellOrigin {
        row: AxisOrigin {
            origin: row_id.to_owned(),
            index: row_index,
        },
        column: AxisOrigin {
            origin: column_id.to_owned(),
            index: column_index,
        },
    })
}

pub(crate) fn locate(model: &Value, path: &mut Path, cell: &CellOrigin) -> bool {
    let Ok(sheet) = mutations::read(model, &path[..2]) else {
        return false;
    };
    let (Some(row), Some(column)) = (
        find_origin(
            axis_runs(sheet, "row"),
            &cell.row.origin,
            cell.row.index,
            ROWS,
        ),
        find_origin(
            axis_runs(sheet, "column"),
            &cell.column.origin,
            cell.column.index,
            COLUMNS,
        ),
    ) else {
        return false;
    };
    path[3] = Segment::Key(format!("{row}:{column}"));
    true
}

pub(crate) fn same_axes(before: &Value, after: &Value, path: &[Segment]) -> bool {
    let Ok(old) = mutations::read(before, &path[..2]) else {
        return false;
    };
    let Ok(new) = mutations::read(after, &path[..2]) else {
        return false;
    };
    old.pointer("/metadata/officeAxisIdentity") == new.pointer("/metadata/officeAxisIdentity")
}
