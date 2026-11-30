//! Rebase scalar cell edits across confirmed row and column edits.

use serde_json::Value;

use crate::error::{ApiError, Result};
use crate::mutations;
use crate::protocol::{Mutation, Segment};
use crate::sheet_axis_identity;

fn ordinary_fields() -> [&'static str; 13] {
    [
        "id",
        "row",
        "col",
        "value",
        "display",
        "dataType",
        "cachedDataType",
        "style",
        "styleMaterialized",
        "authoredStyle",
        "authoredStyleReference",
        "clearedStyleProperties",
        "themeStyle",
    ]
}

fn literal(value: Option<&Value>) -> bool {
    let Some(value) = value else { return true };
    value.as_object().is_some_and(|cell| {
        cell.keys().all(|field| {
            ordinary_fields().contains(&field.as_str())
                || matches!(field.as_str(), "formula" | "hyperlink") && cell[field].is_null()
                || field == "metadata"
                    && cell[field]
                        .as_object()
                        .is_some_and(|metadata| metadata.is_empty())
        })
    })
}

fn same_author(old: Option<&Value>, new: Option<&Value>) -> bool {
    let (Some(old), Some(new)) = (old, new) else {
        return old.is_none() && new.is_none();
    };
    let fields = ordinary_fields();
    fields[3..]
        .iter()
        .all(|field| old.get(*field) == new.get(*field))
}

fn conflict() -> ApiError {
    ApiError::conflict("A row or column edit overlapped an unavailable or changed cell author.")
}

/// Retarget an entire literal-cell transaction only when both revisions
/// identify the same unchanged authors. More complex edits stay recoverable.
pub(crate) fn rebase(
    before: &Value,
    after: &Value,
    incoming: &[Mutation],
) -> Result<Option<Vec<Mutation>>> {
    let crosses_axes = incoming.iter().any(|mutation| {
        let path = mutations::path(mutation);
        path.get(..4).is_some_and(|cell| {
            sheet_axis_identity::coordinates(cell).is_some()
                && !sheet_axis_identity::same_axes(before, after, cell)
        })
    });
    if !crosses_axes {
        return Ok(None);
    }

    let mut mapped = Vec::with_capacity(incoming.len());
    for mutation in incoming {
        let path = mutations::path(mutation);
        let old_cell = path.get(..4).ok_or_else(conflict)?;
        let (row, column) = sheet_axis_identity::coordinates(old_cell).ok_or_else(conflict)?;
        if let Some(field) = path.get(4) {
            if !matches!(field, Segment::Key(field) if ordinary_fields()[3..].contains(&field.as_str()))
            {
                return Err(conflict());
            }
        }
        let mut next_cell = old_cell.to_vec();
        let origin =
            sheet_axis_identity::origin(before, old_cell, row, column).ok_or_else(conflict)?;
        if !sheet_axis_identity::locate(after, &mut next_cell, &origin)
            || mutations::read(after, &next_cell[..3]).is_err()
        {
            return Err(conflict());
        }
        let old = mutations::read(before, old_cell).ok();
        let new = mutations::read(after, &next_cell).ok();
        if !literal(old) || !literal(new) || !same_author(old, new) {
            return Err(conflict());
        }
        let (row, column) = sheet_axis_identity::coordinates(&next_cell).ok_or_else(conflict)?;
        let mut next_path = next_cell;
        next_path.extend_from_slice(&path[4..]);
        let next = match mutation {
            Mutation::Set { value, .. } => {
                let mut value = value.clone();
                if path.len() == 4 {
                    if !literal(Some(&value)) {
                        return Err(conflict());
                    }
                    let cell = value.as_object_mut().ok_or_else(conflict)?;
                    cell.insert("row".into(), row.into());
                    cell.insert("col".into(), column.into());
                    if cell.contains_key("id") {
                        cell.insert("id".into(), format!("{row}:{column}").into());
                    }
                }
                Mutation::Set {
                    path: next_path,
                    value,
                }
            }
            Mutation::Remove { next_id, .. } => Mutation::Remove {
                path: next_path,
                next_id: next_id.clone(),
            },
            Mutation::Text {
                offset,
                delete,
                insert,
                ..
            } if path.len() > 4 => Mutation::Text {
                path: next_path,
                offset: *offset,
                delete: *delete,
                insert: insert.clone(),
            },
            _ => return Err(conflict()),
        };
        mapped.push(next);
    }
    Ok(Some(mapped))
}
