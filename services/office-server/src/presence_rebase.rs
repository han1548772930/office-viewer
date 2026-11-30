//! Keep transient selections aligned with confirmed grid and text edits.

use serde_json::{Value, json};

use crate::comment_anchors::{self, CommentAnchor};
use crate::protocol::{Changeset, Mutation, Path, Segment};
use crate::sheet_axis_identity;

fn corner(position: &Value, row: &str, column: &str) -> Option<(usize, usize)> {
    let range = position.get("range")?;
    let row = usize::try_from(range.get(row)?.as_u64()?).ok()?;
    let column = usize::try_from(range.get(column)?.as_u64()?).ok()?;
    Some((row, column))
}

fn map_corner(
    before: &Value,
    after: &Value,
    sheet_id: &str,
    at: (usize, usize),
) -> Option<(usize, usize)> {
    let mut path: Path = vec![
        Segment::Key("sheets".into()),
        Segment::Id(sheet_id.into()),
        Segment::Key("cells".into()),
        Segment::Key(format!("{}:{}", at.0, at.1)),
    ];
    sheet_axis_identity::coordinates(&path)?;
    if sheet_axis_identity::same_axes(before, after, &path) {
        return Some(at);
    }
    let origin = sheet_axis_identity::origin(before, &path, at.0, at.1)?;
    if !sheet_axis_identity::locate(after, &mut path, &origin) {
        return None;
    }
    sheet_axis_identity::coordinates(&path)
}

fn map_sheet_position(before: &Value, after: &Value, position: &Value) -> Option<Value> {
    let sheet = position.get("sheetId")?.as_str()?;
    let first = corner(position, "startRow", "startCol")?;
    let last = corner(position, "endRow", "endCol")?;
    if first.0 > last.0 || first.1 > last.1 {
        return None;
    }
    let (start_row, start_col) = map_corner(before, after, sheet, first)?;
    let (end_row, end_col) = if last == first {
        (start_row, start_col)
    } else {
        map_corner(before, after, sheet, last)?
    };
    if end_row < start_row || end_col < start_col {
        return None;
    }
    Some(json!({
        "kind": "sheet", "sheetId": sheet,
        "range": { "startRow": start_row, "startCol": start_col, "endRow": end_row, "endCol": end_col },
    }))
}

fn map_document_point(
    point: &Value,
    before: &Value,
    after: &Value,
    mutations: &[Mutation],
) -> Option<Value> {
    let block = point.get("blockId")?.as_str()?;
    let offset = usize::try_from(point.get("offset")?.as_u64()?).ok()?;
    let mut anchor = CommentAnchor {
        path: vec![
            Segment::Key("blocks".into()),
            Segment::Id(block.into()),
            Segment::Key("runs".into()),
        ],
        start: Some(offset),
        end: Some(offset),
        additional_ranges: Vec::new(),
        orphaned: false,
        displaced_cell: None,
    };
    comment_anchors::validate(before, &anchor).ok()?;
    comment_anchors::transform(&mut anchor, before, after, mutations);
    if anchor.orphaned
        || anchor.path.len() != 3
        || !matches!(anchor.path.first(), Some(Segment::Key(root)) if root == "blocks")
    {
        return None;
    }
    let mut mapped = point.as_object()?.clone();
    mapped.insert("offset".into(), anchor.start?.into());
    Some(Value::Object(mapped))
}

fn map_document_position(
    location: &Value,
    before: &Value,
    after: &Value,
    mutations: &[Mutation],
) -> Option<Value> {
    let selection = location.get("selection")?;
    let anchor = map_document_point(selection.get("anchor")?, before, after, mutations)?;
    let focus = map_document_point(selection.get("focus")?, before, after, mutations)?;
    Some(json!({"kind": "document", "location": {
        "kind": "body", "selection": {"anchor": anchor, "focus": focus}
    }}))
}

fn document_body(position: &Value) -> Option<&Value> {
    let location = position.get("location")?;
    if location.get("kind")?.as_str()? != "body" || location.get("host").is_some() {
        return None;
    }
    let selection = location.get("selection")?;
    for point in [selection.get("anchor")?, selection.get("focus")?] {
        if ["row", "col", "cellBlockId"]
            .iter()
            .any(|key| point.get(*key).is_some())
        {
            return None;
        }
    }
    Some(location)
}

/// Advance supported transient ranges without extending the member's lease.
pub(crate) fn advance(value: &mut Value, change: &Changeset, before: &Value, after: &Value) {
    let Some(value) = value.as_object_mut() else {
        return;
    };
    if value.get("version").and_then(Value::as_u64) != Some(1)
        || value.get("revision").and_then(Value::as_u64) != Some(change.base_server_revision)
    {
        return;
    }
    let Some(position) = value.get("position") else {
        return;
    };
    let translated = match position.get("kind").and_then(Value::as_str) {
        Some("sheet") => map_sheet_position(before, after, position),
        Some("document") => {
            let Some(location) = document_body(position) else {
                return;
            };
            map_document_position(location, before, after, &change.mutations)
        }
        _ => return,
    };
    value.insert("revision".into(), change.server_revision.into());
    if let Some(position) = translated {
        value.insert("position".into(), position);
    } else {
        value.remove("position");
    }
}
