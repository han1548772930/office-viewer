//! Stable worksheet coordinates and UTF-16 ranges in document authors.

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::error::{ApiError, Result};
use crate::mutations;
use crate::protocol::{Mutation, Path, Segment};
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
}

impl CommentAnchor {
    pub(crate) fn paths(&self) -> impl Iterator<Item = &Path> {
        std::iter::once(&self.path).chain(self.additional_ranges.iter().map(|range| &range.path))
    }
}

fn sheet_coordinate(path: &[Segment]) -> bool {
    let [Segment::Key(sheets), Segment::Id(_), Segment::Key(cells), Segment::Key(address)] = path
    else {
        return false;
    };
    if sheets != "sheets" || cells != "cells" {
        return false;
    }
    let Some((row, column)) = address.split_once(':') else {
        return false;
    };
    let (Ok(row), Ok(column)) = (row.parse::<u32>(), column.parse::<u32>()) else {
        return false;
    };
    row < 1_048_576 && column < 16_384 && address == &format!("{row}:{column}")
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

fn validate_path(model: &Value, path: &[Segment], start: Option<usize>, end: Option<usize>) -> Result<()> {
    if path.is_empty() || path.len() > 128 || path.iter().any(|part| matches!(part, Segment::Index(_))) {
        return Err(ApiError::invalid("A comment needs a bounded, stable author path."));
    }
    if start.is_none() && end.is_none() {
        let target = if sheet_coordinate(path) { &path[..path.len() - 1] } else { path };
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
    Err(ApiError::invalid("Comment offsets must be UTF-16 scalar boundaries in the author."))
}

pub(crate) fn validate(model: &Value, anchor: &CommentAnchor) -> Result<()> {
    if anchor.orphaned || anchor.additional_ranges.len() > 255
        || !anchor.additional_ranges.is_empty()
            && (!paragraph_path(&anchor.path) || anchor.start.is_none() || anchor.end.is_none())
    {
        return Err(ApiError::invalid("A new comment needs a bounded live author anchor."));
    }
    validate_path(model, &anchor.path, anchor.start, anchor.end)?;
    let mut paths = vec![&anchor.path];
    for range in &anchor.additional_ranges {
        if !paragraph_path(&range.path) || paths.contains(&&range.path) {
            return Err(ApiError::invalid("A comment range must identify a distinct paragraph."));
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
    let prefix = before.chars().zip(after.chars()).take_while(|(a, b)| a == b)
        .map(|(ch, _)| ch.len_utf8()).sum::<usize>();
    let suffix = before[prefix..].chars().rev().zip(after[prefix..].chars().rev())
        .take_while(|(a, b)| a == b).map(|(ch, _)| ch.len_utf8()).sum::<usize>();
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
            Mutation::Remove { path: removed_path, .. } if mutations::prefix(removed_path, path) => {
                removed = true;
            }
            Mutation::Text { path: text_path, offset, delete, insert }
                if !paragraph && path.as_slice() == text_path.as_slice() =>
            {
                if let (Some(start), Some(end)) = (start.as_mut(), end.as_mut()) {
                    let added = insert.encode_utf16().count();
                    *start = map_point(*start, *offset, *delete, added, false);
                    *end = map_point(*end, *offset, *delete, added, true);
                }
            }
            _ => {}
        }
    }
    if sheet_coordinate(path) {
        return mutations::read(after, &path[..path.len() - 1]).is_ok();
    }
    if removed || mutations::read(after, path).is_err() {
        return false;
    }
    if paragraph {
        let (Some(original), Some(current), Some(start), Some(end)) =
            (original_text, anchor_text(after, path), start.as_mut(), end.as_mut())
        else {
            return false;
        };
        map_paragraph(start, end, &original, &current);
    }
    validate_path(after, path, *start, *end).is_ok()
}

pub(crate) fn transform(anchor: &mut CommentAnchor, before: &Value, after: &Value, changes: &[Mutation]) {
    let primary_survives = update_range(before, after, changes, &mut anchor.path, &mut anchor.start, &mut anchor.end);
    anchor.additional_ranges.retain_mut(|range| {
        let (mut start, mut end) = (Some(range.start), Some(range.end));
        let live = update_range(before, after, changes, &mut range.path, &mut start, &mut end);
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
