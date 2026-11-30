//! Stable worksheet coordinates and UTF-16 ranges in document authors.

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::error::{ApiError, Result};
use crate::mutations;
use crate::protocol::{Mutation, Path, Segment};
use crate::sheet_axis_identity;
use crate::structural_mutations;

/// A range of text in one independently addressable document author.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct CommentRange {
    pub path: Path,
    pub start: usize,
    pub end: usize,
}

/// A cell, a text range, or an existing non-text author. Older comments have
/// just the primary path and, for text, the two offsets.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct CommentAnchor {
    pub path: Path,
    #[serde(default)]
    pub start: Option<usize>,
    #[serde(default)]
    pub end: Option<usize>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub additional_ranges: Vec<CommentRange>,
    #[serde(default)]
    pub orphaned: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub(crate) displaced_cell: Option<sheet_axis_identity::CellOrigin>,
}

impl CommentAnchor {
    pub(crate) fn paths(&self) -> impl Iterator<Item = &Path> {
        std::iter::once(&self.path).chain(self.additional_ranges.iter().map(|range| &range.path))
    }
}

fn paragraph_path(path: &[Segment]) -> bool {
    matches!(path.last(), Some(Segment::Key(key)) if key == "runs")
        && matches!(path.first(), Some(Segment::Key(key)) if matches!(
            key.as_str(), "blocks" | "sectionHeaderFooters" | "footnotes" | "endnotes" | "noteSettings"
        ))
}

fn anchor_text(model: &Value, path: &[Segment]) -> Option<String> {
    let value = mutations::read(model, path).ok()?;
    if paragraph_path(path) {
        let mut text = String::new();
        for run in value.as_array()? {
            text.push_str(run.get("text")?.as_str()?);
        }
        return Some(text);
    }
    value.as_str().map(str::to_owned)
}

fn validate_path(
    model: &Value,
    path: &[Segment],
    start: Option<usize>,
    end: Option<usize>,
) -> Result<()> {
    if path.is_empty()
        || path.len() > 128
        || path.iter().any(|part| matches!(part, Segment::Index(_)))
    {
        return Err(ApiError::invalid(
            "A comment needs a bounded, stable author path.",
        ));
    }
    if start.is_none() && end.is_none() {
        let target = if sheet_axis_identity::coordinates(path).is_some() {
            &path[..path.len() - 1]
        } else {
            path
        };
        mutations::read(model, target)?;
        return Ok(());
    }
    if let (Some(start), Some(end), Some(text)) = (start, end, anchor_text(model, path))
        && start <= end
    {
        let mut units = 0;
        let mut start_seen = start == 0;
        for ch in text.chars() {
            if units == end {
                break;
            }
            units += ch.len_utf16();
            start_seen |= units == start;
        }
        if units == end && start_seen {
            return Ok(());
        }
    }
    Err(ApiError::invalid(
        "Comment offsets must be UTF-16 scalar boundaries in the author.",
    ))
}

pub(crate) fn validate(model: &Value, anchor: &CommentAnchor) -> Result<()> {
    if anchor.orphaned
        || anchor.displaced_cell.is_some()
        || anchor.additional_ranges.len() > 255
        || !anchor.additional_ranges.is_empty()
            && (!paragraph_path(&anchor.path) || anchor.start.is_none() || anchor.end.is_none())
    {
        return Err(ApiError::invalid(
            "A new comment needs a bounded live author anchor.",
        ));
    }
    validate_path(model, &anchor.path, anchor.start, anchor.end)?;
    let mut paths = vec![&anchor.path];
    for range in &anchor.additional_ranges {
        if !paragraph_path(&range.path) || paths.contains(&&range.path) {
            return Err(ApiError::invalid(
                "A comment range must identify a distinct paragraph.",
            ));
        }
        validate_path(model, &range.path, Some(range.start), Some(range.end))?;
        paths.push(&range.path);
    }
    Ok(())
}

fn map_point(point: usize, offset: usize, deleted: usize, added: usize, after: bool) -> usize {
    if point < offset {
        point
    } else if point > offset + deleted {
        point - deleted + added
    } else if point == offset && !after {
        offset
    } else {
        offset + added
    }
}

fn map_paragraph(start: &mut usize, end: &mut usize, before: &str, after: &str) {
    if before == after {
        return;
    }
    let prefix = before
        .chars()
        .zip(after.chars())
        .take_while(|(a, b)| a == b)
        .map(|(ch, _)| ch.len_utf8())
        .sum::<usize>();
    let suffix = before[prefix..]
        .chars()
        .rev()
        .zip(after[prefix..].chars().rev())
        .take_while(|(a, b)| a == b)
        .map(|(ch, _)| ch.len_utf8())
        .sum::<usize>();
    let offset = before[..prefix].encode_utf16().count();
    let deleted = before[prefix..before.len() - suffix].encode_utf16().count();
    let added = after[prefix..after.len() - suffix].encode_utf16().count();
    let collapsed = start == end;
    *start = map_point(*start, offset, deleted, added, collapsed);
    *end = map_point(*end, offset, deleted, added, true);
}

fn update_range(
    before: &Value,
    after: &Value,
    changes: &[Mutation],
    path: &mut Path,
    start: &mut Option<usize>,
    end: &mut Option<usize>,
) -> bool {
    let paragraph = paragraph_path(path);
    let original_text = paragraph.then(|| anchor_text(before, path)).flatten();
    let mut removed = false;
    for mutation in changes {
        match mutation {
            Mutation::Move { .. } => *path = structural_mutations::relocate(path, mutation),
            Mutation::Remove {
                path: removed_path, ..
            } if mutations::prefix(removed_path, path) => {
                removed = true;
            }
            Mutation::Text {
                path: text_path,
                offset,
                delete,
                insert,
            } if !paragraph && path.as_slice() == text_path.as_slice() => {
                if let (Some(start), Some(end)) = (start.as_mut(), end.as_mut()) {
                    let added = insert.encode_utf16().count();
                    *start = map_point(*start, *offset, *delete, added, false);
                    *end = map_point(*end, *offset, *delete, added, true);
                }
            }
            _ => {}
        }
    }
    if removed || mutations::read(after, path).is_err() {
        return false;
    }
    if paragraph {
        let (Some(original), Some(current), Some(start), Some(end)) = (
            original_text,
            anchor_text(after, path),
            start.as_mut(),
            end.as_mut(),
        ) else {
            return false;
        };
        map_paragraph(start, end, &original, &current);
    }
    validate_path(after, path, *start, *end).is_ok()
}

pub(crate) fn transform(
    anchor: &mut CommentAnchor,
    before: &Value,
    after: &Value,
    changes: &[Mutation],
) {
    if let Some((row, column)) = sheet_axis_identity::coordinates(&anchor.path) {
        if let Some(origin) = &anchor.displaced_cell {
            if sheet_axis_identity::locate(after, &mut anchor.path, origin) {
                anchor.displaced_cell = None;
                anchor.orphaned = false;
            }
        } else if !anchor.orphaned && !sheet_axis_identity::same_axes(before, after, &anchor.path) {
            let origin = sheet_axis_identity::origin(before, &anchor.path, row, column);
            if !origin
                .as_ref()
                .is_some_and(|origin| sheet_axis_identity::locate(after, &mut anchor.path, origin))
            {
                anchor.displaced_cell = origin;
                anchor.orphaned = true;
            }
        }
        return;
    }
    if anchor.orphaned {
        return;
    }
    let primary_survives = update_range(
        before,
        after,
        changes,
        &mut anchor.path,
        &mut anchor.start,
        &mut anchor.end,
    );
    anchor.additional_ranges.retain_mut(|range| {
        let (mut start, mut end) = (Some(range.start), Some(range.end));
        let live = update_range(
            before,
            after,
            changes,
            &mut range.path,
            &mut start,
            &mut end,
        );
        if let (Some(start), Some(end)) = (start, end) {
            range.start = start;
            range.end = end;
        }
        live
    });
    if !primary_survives {
        if anchor.additional_ranges.is_empty() {
            anchor.orphaned = true;
        } else {
            let next = anchor.additional_ranges.remove(0);
            anchor.path = next.path;
            anchor.start = Some(next.start);
            anchor.end = Some(next.end);
        }
    }
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::{CommentAnchor, CommentRange, transform, validate};
    use crate::protocol::{Mutation, Path, Segment};

    fn paragraph(id: &str) -> Path {
        vec![
            Segment::Key("blocks".into()),
            Segment::Id(id.into()),
            Segment::Key("runs".into()),
        ]
    }

    #[test]
    fn blank_coordinate_survives_clear_and_orphans_when_the_worksheet_is_deleted() {
        let address = Segment::Key("12:2".into());
        let mut anchor = CommentAnchor {
            path: vec![
                Segment::Key("sheets".into()),
                Segment::Id("sheet".into()),
                Segment::Key("cells".into()),
                address,
            ],
            start: None,
            end: None,
            additional_ranges: vec![],
            orphaned: false,
            displaced_cell: None,
        };
        let blank = json!({"sheets":[{"id":"sheet","cells":{}}]});
        let filled = json!({"sheets":[{"id":"sheet","cells":{"12:2":{"value":"text"}}}]});
        validate(&blank, &anchor)
            .expect("a cell coordinate exists independently of a sparse value");
        let clear = Mutation::Remove {
            path: anchor.path.clone(),
            next_id: None,
        };
        transform(&mut anchor, &filled, &blank, &[clear]);
        assert!(!anchor.orphaned, "clearing the cell keeps its comment");
        transform(&mut anchor, &blank, &json!({"sheets":[]}), &[]);
        assert!(
            anchor.orphaned,
            "the anchor cannot navigate to a removed worksheet"
        );
    }

    #[test]
    fn an_empty_cell_follows_a_row_insert_and_revives_after_undo_of_deletion() {
        let mut anchor = CommentAnchor {
            path: vec![
                Segment::Key("sheets".into()),
                Segment::Id("sheet".into()),
                Segment::Key("cells".into()),
                Segment::Key("5:2".into()),
            ],
            start: None,
            end: None,
            additional_ranges: Vec::new(),
            orphaned: false,
            displaced_cell: None,
        };
        let base = json!({"sheets":[{"id":"sheet","cells":{}}]});
        let inserted = json!({"sheets":[{"id":"sheet","cells":{},"metadata":{"officeAxisIdentity":{
            "version":1, "row":[{"origin":"original","first":0,"length":4},
              {"origin":"inserted","first":0,"length":1},
              {"origin":"original","first":4,"length":1048571}]
        }}}]});
        let deleted = json!({"sheets":[{"id":"sheet","cells":{},"metadata":{"officeAxisIdentity":{
            "version":1, "row":[{"origin":"original","first":0,"length":4},
              {"origin":"inserted","first":0,"length":1}, {"origin":"original","first":4,"length":1},
              {"origin":"original","first":6,"length":1048569}, {"origin":"end","first":0,"length":1}]
        }}}]});
        transform(&mut anchor, &base, &inserted, &[]);
        assert_eq!(anchor.path[3], Segment::Key("6:2".into()));
        transform(&mut anchor, &inserted, &deleted, &[]);
        assert!(
            anchor.orphaned,
            "an adjacent row cannot inherit a removed row's comment"
        );
        assert!(
            anchor.displaced_cell.is_some(),
            "persist the deleted row origin for undo"
        );
        transform(&mut anchor, &deleted, &inserted, &[]);
        assert!(!anchor.orphaned, "undo restores the exact original row");
        assert_eq!(anchor.path[3], Segment::Key("6:2".into()));
        transform(&mut anchor, &inserted, &base, &[]);
        assert_eq!(anchor.path[3], Segment::Key("5:2".into()));
    }

    #[test]
    fn paragraph_offsets_survive_reformatted_runs_and_the_remaining_paragraph_is_promoted() {
        let old = json!({"blocks":[
            {"id":"one","runs":[{"id":"one-a","text":"a😀b"}]},
            {"id":"two","runs":[{"id":"two-a","text":"c"},{"id":"two-b","text":"de"}]}
        ]});
        let new = json!({"blocks":[
            {"id":"two","runs":[{"id":"two-edited","text":"🌟cde"}]}
        ]});
        let mut anchor = CommentAnchor {
            path: paragraph("one"),
            start: Some(1),
            end: Some(3),
            additional_ranges: vec![CommentRange {
                path: paragraph("two"),
                start: 1,
                end: 3,
            }],
            orphaned: false,
            displaced_cell: None,
        };
        validate(&old, &anchor).expect("anchors may span run formatting and paragraph boundaries");
        let mut invalid = anchor.clone();
        invalid.start = Some(2);
        assert!(
            validate(&old, &invalid).is_err(),
            "a surrogate pair must stay intact"
        );
        let remove = Mutation::Remove {
            path: paragraph("one")[..2].to_vec(),
            next_id: None,
        };
        transform(&mut anchor, &old, &new, &[remove]);
        assert_eq!(anchor.path, paragraph("two"));
        assert_eq!((anchor.start, anchor.end), (Some(3), Some(5)));
        assert!(
            anchor.additional_ranges.is_empty(),
            "surviving range became the primary anchor"
        );
        validate(&new, &anchor).expect("transformed UTF-16 offsets still resolve");
    }
}
