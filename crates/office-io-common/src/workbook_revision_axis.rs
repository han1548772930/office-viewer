//! Row/column revision references and deleted-cell snapshots.
//!
//! The native inverse uses ISO 29500-1's rrc/rcft revision log convention.

use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::Element;
use crate::formula_references::{self, ReferenceKind};

use super::{RevisionCell, flag, revision_cell, sheet_node};

#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub enum RevisionAxisAction {
    InsertRow,
    DeleteRow,
    InsertCol,
    DeleteCol,
}

impl RevisionAxisAction {
    pub(super) fn is_insert(self) -> bool {
        matches!(self, Self::InsertRow | Self::InsertCol)
    }
    fn is_row(self) -> bool {
        matches!(self, Self::InsertRow | Self::DeleteRow)
    }

    pub(super) fn inverse(self) -> &'static str {
        match self {
            Self::InsertRow => "deleteRow",
            Self::DeleteRow => "insertRow",
            Self::InsertCol => "deleteCol",
            Self::DeleteCol => "insertCol",
        }
    }
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionRestoredCell {
    pub row: u32,
    pub column: u32,
    pub cell: RevisionCell,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style_id: Option<u16>,
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionAxisChange {
    pub action: RevisionAxisAction,
    pub start: u32,
    pub end: u32,
    pub current_interval: Option<RevisionAxisInterval>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub removed_cells: Vec<RevisionRestoredCell>,
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionAxisInterval {
    pub start: u32,
    pub end: u32,
}

impl RevisionAxisChange {
    pub(super) fn without_cells(&self) -> Self {
        Self {
            action: self.action,
            start: self.start,
            end: self.end,
            current_interval: None,
            removed_cells: Vec::new(),
        }
    }

    fn index(&self, row: u32, column: u32) -> u32 {
        if self.action.is_row() { row } else { column }
    }

    pub(super) fn contains_address(&self, value: &str) -> bool {
        address(value)
            .is_some_and(|(row, column)| (self.start..=self.end).contains(&self.index(row, column)))
    }
}

pub(super) fn parse(node: &Element, strings: &[&Element]) -> (Option<RevisionAxisChange>, bool) {
    if !sheet_node(node, "rrc") {
        return (None, false);
    }
    let Some(mut change) = read_range(node) else {
        return (None, false);
    };
    let eligible = !flag(node, "ra") && !flag(node, "ua") && !flag(node, "edge");
    if !eligible || change.action.is_insert() || node.children.is_empty() {
        return (Some(change), eligible && node.children.is_empty());
    }
    let Some(cells) = read_deleted_cells(node, strings, &change) else {
        return (Some(change), false);
    };
    change.removed_cells = cells;
    (Some(change), true)
}

fn read_range(node: &Element) -> Option<RevisionAxisChange> {
    let action = match node.attribute_ns("", "action")? {
        "insertRow" => RevisionAxisAction::InsertRow,
        "deleteRow" => RevisionAxisAction::DeleteRow,
        "insertCol" => RevisionAxisAction::InsertCol,
        "deleteCol" => RevisionAxisAction::DeleteCol,
        _ => return None,
    };
    let range = node.attribute_ns("", "ref")?;
    let (first, last) = range.split_once(':').unwrap_or((range, range));
    let ((r1, c1), (r2, c2)) = (address(first)?, address(last)?);
    let (start, end) = if action.is_row() { (r1, r2) } else { (c1, c2) };
    (start <= end).then_some(RevisionAxisChange {
        action,
        start,
        end,
        current_interval: None,
        removed_cells: Vec::new(),
    })
}

fn read_deleted_cells(
    node: &Element,
    strings: &[&Element],
    change: &RevisionAxisChange,
) -> Option<Vec<RevisionRestoredCell>> {
    if node.children.len() > 250_000 {
        return None;
    }
    let mut locations = BTreeSet::new();
    let mut cells = Vec::new();
    for child in &node.children {
        if !sheet_node(child, "rcc")
            || flag(child, "ra")
            || flag(child, "ua")
            || child
                .attribute_ns("", "sId")
                .is_some_and(|id| Some(id) != node.attribute_ns("", "sId"))
            || child
                .children
                .iter()
                .any(|cell| !matches!(cell.name.as_str(), "oc" | "nc"))
        {
            return None;
        }
        let old = child.child("oc")?;
        if old
            .attrs
            .keys()
            .any(|name| !matches!(name.as_str(), "r" | "t" | "s"))
            || old
                .children
                .iter()
                .any(|part| !matches!(part.name.as_str(), "v" | "is" | "f"))
        {
            return None;
        }
        let (row, column) = address(old.attribute_ns("", "r")?)?;
        if !(change.start..=change.end).contains(&change.index(row, column))
            || !locations.insert((row, column))
        {
            return None;
        }
        let new = child.child("nc");
        if new.is_some_and(|cell| cell.attribute_ns("", "s").is_some_and(|style| style != "0")) {
            return None;
        }
        let after = revision_cell(new, strings)?;
        if !after.value.is_null() || after.formula.is_some() {
            return None;
        }
        let before = revision_cell(Some(old), strings)?;
        // The inverse restores the original coordinates on this worksheet.
        // Qualified and structured references need log-wide identity tracking.
        if before.formula.as_ref().is_some_and(|formula| {
            !formula_references::sheet_qualifiers(formula).is_empty() || formula.contains('[')
        }) {
            return None;
        }
        cells.push(RevisionRestoredCell {
            row,
            column,
            cell: before,
            style_id: old.attribute_ns("", "s").map(str::parse).transpose().ok()?,
        });
    }
    Some(cells)
}

pub(super) fn address(source: &str) -> Option<(u32, u32)> {
    if source.len() > 12 {
        return None;
    }
    let points = formula_references::references(source);
    let [reference] = points.as_slice() else {
        return None;
    };
    (reference.start == 0
        && reference.end == source.len()
        && reference.prefix.is_empty()
        && reference.kind == ReferenceKind::Cell)
        .then_some((reference.row, reference.col))
}

pub(super) fn migrate_interval<'a>(
    source: &RevisionAxisChange,
    changes: impl IntoIterator<Item = &'a RevisionAxisChange>,
) -> Option<RevisionAxisInterval> {
    let limit = if source.action.is_row() {
        1_048_576
    } else {
        16_384
    };
    let mut start = source.start;
    let mut end = if source.action.is_insert() {
        source.end
    } else {
        start
    };
    for change in changes
        .into_iter()
        .filter(|change| change.action.is_row() == source.action.is_row())
    {
        if end < change.start {
            continue;
        }
        let count = change.end - change.start + 1;
        if change.action.is_insert() && start >= change.start {
            start += count;
            end += count;
        } else if !change.action.is_insert() && start > change.end {
            start -= count;
            end -= count;
        } else {
            return None;
        }
        if end >= limit {
            return None;
        }
    }
    Some(RevisionAxisInterval { start, end })
}

pub(super) fn migrate<'a>(
    value: &str,
    changes: impl IntoIterator<Item = &'a RevisionAxisChange>,
) -> Option<String> {
    let (mut row, mut column) = address(value)?;
    for change in changes {
        let (index, limit) = if change.action.is_row() {
            (&mut row, 1_048_576)
        } else {
            (&mut column, 16_384)
        };
        if *index < change.start {
            continue;
        }
        let count = change.end - change.start + 1;
        if change.action.is_insert() {
            *index += count;
        } else if *index <= change.end {
            return None;
        } else {
            *index -= count;
        }
        if *index >= limit {
            return None;
        }
    }
    let mut buffer = [0; 3];
    let mut index = buffer.len();
    column += 1;
    while column != 0 {
        index -= 1;
        column -= 1;
        buffer[index] = b'A' + (column % 26) as u8;
        column /= 26;
    }
    Some(format!(
        "{}{}",
        std::str::from_utf8(&buffer[index..]).ok()?,
        row + 1
    ))
}
