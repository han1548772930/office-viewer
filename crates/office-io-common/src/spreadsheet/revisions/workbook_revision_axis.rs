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
    pub(super) fn is_row(self) -> bool {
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
        self.current_interval.as_ref().is_some_and(|range| {
            address(value).is_some_and(|(row, column)| {
                (range.start..=range.end).contains(&self.index(row, column))
            })
        })
    }

    pub(super) fn independent_of_moves(&self, cuts: &[super::Cut], budget: &mut usize) -> bool {
        if cuts.is_empty() { return true; }
        let Some(current) = self.current_interval.as_ref() else { return false; };
        let Some(left) = budget.checked_sub(cuts.len()) else { return false; };
        *budget = left;
        let band = if self.action.is_row() {
            super::RevisionRange { start_row: current.start, end_row: current.end, start_col: 0, end_col: 16_383 }
        } else {
            super::RevisionRange { start_row: 0, end_row: 1_048_575, start_col: current.start, end_col: current.end }
        };
        !cuts.iter().any(|cut| cut.intersects(&band))
    }

    /// The deleted band travels as a gap. Its snapshots keep their offset in
    /// that band, while the perpendicular coordinate follows later edits.
    pub(super) fn project_snapshots(
        &mut self,
        later: &[Self],
        context: &super::formulas::Context<'_>,
        budget: &mut usize,
    ) -> Option<()> {
        let range = self.current_interval.as_ref()?;
        let rows = self.action.is_row();
        let limit = if rows { 1_048_576 } else { 16_384 };
        let last_offset = self.end.checked_sub(self.start)?;
        if range.start.checked_add(last_offset)? >= limit {
            return None;
        }
        if self.removed_cells.is_empty() {
            return Some(());
        }
        *budget = budget.checked_sub(later.len().checked_mul(self.removed_cells.len())?)?;
        let restored = super::formulas::Context {
            owner: context.owner, captions: context.captions, axes: context.axes,
            cuts: context.cuts, unavailable: context.unavailable,
            restored: Some((rows, self.start, last_offset + 1)),
        };
        let mut projected = Vec::with_capacity(self.removed_cells.len());
        let lifted = if self.removed_cells.iter().any(|item| item.cell.formula.is_some()) {
            super::formulas::restored_changes(self, later)?
        } else {
            Vec::new()
        };
        for cell in &self.removed_cells {
            let formula = match cell.cell.formula.as_deref() {
                Some(source) => Some(super::formulas::scoped(source, &lifted, Some(&restored), budget)?),
                None => None,
            };
            let (axis, mut cross) = if rows { (cell.row, cell.column) } else { (cell.column, cell.row) };
            let offset = axis.checked_sub(self.start)?;
            if offset > last_offset {
                return None;
            }
            let axis = range.start.checked_add(offset)?;
            for change in later.iter().rev().filter(|change| change.action.is_row() != rows) {
                if cross < change.start { continue; }
                let count = change.end - change.start + 1;
                if change.action.is_insert() {
                    cross += count;
                } else if cross > change.end {
                    cross -= count;
                } else {
                    return None;
                }
                if cross >= if rows { 16_384 } else { 1_048_576 } { return None; }
            }
            let location = if rows { (axis, cross) } else { (cross, axis) };
            projected.push((location, formula));
        }
        for (cell, ((row, column), formula)) in self.removed_cells.iter_mut().zip(projected) {
            cell.cell.formula = formula;
            cell.row = row;
            cell.column = column;
        }
        Some(())
    }

    /// Rebase from the log-end gap, retaining the original reference for inverse XML.
    /// In this pass two missing bands at one gap have no unambiguous ordering.
    pub(super) fn project_returned_band(
        &mut self,
        changes: &[Self],
        context: &super::formulas::Context<'_>,
        budget: &mut usize,
    ) -> Option<()> {
        *budget = budget.checked_sub(changes.len())?;
        let gap = self.current_interval.as_ref()?.start;
        let length = self.end.checked_sub(self.start)?;
        let limit = if self.action.is_row() { 1_048_576 } else { 16_384 };
        let mut band = self.without_cells();
        band.start = gap;
        band.end = gap.checked_add(length)?;
        let mut live = band.without_cells();
        for change in changes.iter().rev() {
            if change.action.is_row() != self.action.is_row() {
                continue;
            }
            if !self.action.is_insert() && change.action.is_insert() && change.start == live.start {
                return None;
            }
            let interval = migrate_interval(&live, [change])?;
            live.start = interval.start;
            live.end = live.start.checked_add(length)?;
            if live.end >= limit {
                return None;
            }
        }
        band.current_interval = Some(RevisionAxisInterval {
            start: live.start,
            end: if live.action.is_insert() { live.end } else { live.start },
        });
        // Snapshot coordinates and formulas have already followed the source log.
        // Reuse its projection rules for the ordered pending compensations only.
        std::mem::swap(&mut band.removed_cells, &mut self.removed_cells);
        let projected = band.project_snapshots(changes, context, budget);
        std::mem::swap(&mut band.removed_cells, &mut self.removed_cells);
        projected?;
        self.current_interval = band.current_interval;
        Some(())
    }

    pub(super) fn inverse_reference(&self, original: &str) -> Option<String> {
        let current = self.current_interval.as_ref()?;
        if current.start == self.start { return Some(original.to_owned()); }
        let rewrite = |point: &str| {
            let (row, col) = address(point)?;
            let index = current.start + self.index(row, col).checked_sub(self.start)?;
            if self.action.is_row() { cell_address(index, col) } else { cell_address(row, index) }
        };
        if let Some((first, last)) = original.split_once(':') {
            Some(format!("{}:{}", rewrite(first)?, rewrite(last)?))
        } else {
            rewrite(original)
        }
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
        // Validate reference syntax with the full log in project_snapshots;
        // quoted labels such as "[Q1]" are legal even inside deleted rows.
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
    cell_address(row, column)
}

pub(super) fn cell_address(row: u32, mut column: u32) -> Option<String> {
    if row >= 1_048_576 || column >= 16_384 { return None; }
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
