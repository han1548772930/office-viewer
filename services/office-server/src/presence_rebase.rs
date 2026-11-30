//! Keep transient selections aligned with confirmed grid and text edits.

use serde_json::{Value, json};

use crate::comment_anchors::{self, CommentAnchor};
use crate::document_presence_author;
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
    root: &[Segment],
    before: &Value,
    after: &Value,
    mutations: &[Mutation],
) -> Option<Value> {
    let offset = usize::try_from(point.get("offset")?.as_u64()?).ok()?;
    let paragraph = document_presence_author::resolve(before, root, point)?;
    let owner = point
        .get("cellBlockId")
        .or_else(|| point.get("blockId"))?
        .as_str()?;
    let mut anchor = CommentAnchor {
        path: paragraph.path,
        start: Some(offset),
        end: Some(offset),
        additional_ranges: Vec::new(),
        orphaned: false,
        displaced_cell: None,
    };
    comment_anchors::validate(before, &anchor).ok()?;
    comment_anchors::transform(&mut anchor, before, after, mutations);
    if anchor.orphaned || !anchor.path.starts_with(root) {
        return None;
    }
    let current = document_presence_author::find(after, root, owner)?;
    if current.path != anchor.path {
        return None;
    }
    let mut mapped = current.point.as_object()?.clone();
    if let Some(affinity) = point.get("bidiAffinity") {
        mapped.insert("bidiAffinity".into(), affinity.clone());
    }
    mapped.insert("offset".into(), anchor.start?.into());
    Some(Value::Object(mapped))
}

fn map_document_position(
    location: &Value,
    root: &[Segment],
    before: &Value,
    after: &Value,
    mutations: &[Mutation],
) -> Option<Value> {
    let selection = location.get("selection")?;
    let anchor = map_document_point(selection.get("anchor")?, root, before, after, mutations)?;
    let focus = map_document_point(selection.get("focus")?, root, before, after, mutations)?;
    let mut location = location.as_object()?.clone();
    location.insert(
        "selection".into(),
        json!({"anchor": anchor, "focus": focus}),
    );
    Some(json!({"kind": "document", "location": location}))
}

fn document_block_root(location: &Value) -> Option<Path> {
    let Some(host) = location.get("host") else {
        return Some(vec![Segment::Key("blocks".into())]);
    };
    let fields = match host.get("kind")?.as_str()? {
        "story" => vec![
            "sectionHeaderFooters",
            host.get("sectionId")?.as_str()?,
            "storyContent",
            host.get("story")?.as_str()?,
            "blocks",
        ],
        "note" => {
            let notes = match host.get("noteKind")?.as_str()? {
                "footnote" => "footnotes",
                "endnote" => "endnotes",
                _ => return None,
            };
            vec![notes, host.get("noteId")?.as_str()?, "content", "blocks"]
        }
        "noteDecoration" if host.get("dormantIndex").is_none() => {
            vec![
                "noteSettings",
                host.get("noteKind")?.as_str()?,
                host.get("decoration")?.as_str()?,
                "blocks",
            ]
        }
        _ => return None,
    };
    Some(
        fields
            .into_iter()
            .map(|field| Segment::Key(field.into()))
            .collect(),
    )
}

fn document_body(position: &Value) -> Option<(&Value, Path)> {
    let location = position.get("location")?;
    if location.get("kind")?.as_str()? != "body" {
        return None;
    }
    Some((location, document_block_root(location)?))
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
            let Some((location, root)) = document_body(position) else {
                return;
            };
            map_document_position(location, &root, before, after, &change.mutations)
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

#[cfg(test)]
#[path = "presence_rebase_tests.rs"]
mod tests;
