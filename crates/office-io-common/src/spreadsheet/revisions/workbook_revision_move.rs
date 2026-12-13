//! SpreadsheetML cell move revisions preserve both worksheet identities.

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::Element;

use super::{axis, flag, id, sheet_node};

#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionRange {
    pub start_row: u32,
    pub end_row: u32,
    pub start_col: u32,
    pub end_col: u32,
}

impl RevisionRange {
    fn parse(reference: &str) -> Option<Self> {
        let (first, last) = reference.split_once(':').unwrap_or((reference, reference));
        let (start_row, start_col) = axis::address(first)?;
        let (end_row, end_col) = axis::address(last)?;
        (start_row <= end_row && start_col <= end_col).then_some(Self {
            start_row,
            end_row,
            start_col,
            end_col,
        })
    }

    // A move remains a rectangle only when each axis survives as a single
    // interval. Mapping the corners alone would miss edits inside the block.
    pub(super) fn project(self, later: &[axis::RevisionAxisChange]) -> Option<Self> {
        let interval = |action, start, end| axis::migrate_interval(&axis::RevisionAxisChange {
            action, start, end, current_interval: None, removed_cells: Vec::new(),
        }, later.iter().rev());
        let rows = interval(axis::RevisionAxisAction::InsertRow, self.start_row, self.end_row)?;
        let cols = interval(axis::RevisionAxisAction::InsertCol, self.start_col, self.end_col)?;
        Some(Self { start_row: rows.start, end_row: rows.end, start_col: cols.start, end_col: cols.end })
    }

    pub(super) fn address_for_inverse(&self, original: &str) -> Option<String> {
        let old = Self::parse(original)?;
        if old.extent() != self.extent() { return None; }
        if old.start_row == self.start_row && old.start_col == self.start_col {
            return Some(original.to_owned());
        }
        let first = axis::cell_address(self.start_row, self.start_col)?;
        if !original.contains(':') { return Some(first); }
        Some(format!("{first}:{}", axis::cell_address(self.end_row, self.end_col)?))
    }

    fn extent(&self) -> (u32, u32) {
        (
            self.end_row - self.start_row + 1,
            self.end_col - self.start_col + 1,
        )
    }

    pub(super) fn intersects(&self, other: &Self) -> bool {
        self.start_row <= other.end_row && self.end_row >= other.start_row
            && self.start_col <= other.end_col && self.end_col >= other.start_col
    }

    pub(super) fn covers(&self, row: u32, column: u32) -> bool {
        (self.start_row..=self.end_row).contains(&row)
            && (self.start_col..=self.end_col).contains(&column)
    }

    pub(super) fn contains(&self, address: &str) -> bool {
        axis::address(address).is_some_and(|(row, column)| {
            (self.start_row..=self.end_row).contains(&row)
                && (self.start_col..=self.end_col).contains(&column)
        })
    }
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionCellMove {
    pub source_native_sheet_id: u32,
    pub source_address: String,
    pub source: RevisionRange,
    pub destination: RevisionRange,
    pub locations_current: bool,
}

pub(super) fn parse(node: &Element) -> Option<RevisionCellMove> {
    if !sheet_node(node, "rm") {
        return None;
    }
    let destination_sheet = id(node, "sheetId").filter(|id| *id > 0)?;
    let source_sheet = if node.attribute_ns("", "sourceSheetId").is_some() {
        id(node, "sourceSheetId").filter(|id| *id > 0)?
    } else {
        destination_sheet
    };
    let source_address = node.attribute_ns("", "source")?;
    let source = RevisionRange::parse(source_address)?;
    let destination = RevisionRange::parse(node.attribute_ns("", "destination")?)?;
    Some(RevisionCellMove {
        source_native_sheet_id: source_sheet,
        source_address: source_address.into(),
        source,
        destination,
        locations_current: false,
    })
}

pub(super) fn tracks_source(node: &Element, moved: &RevisionCellMove) -> bool {
    let (rows, columns) = moved.source.extent();
    moved.source.extent() == moved.destination.extent()
        && u64::from(rows) * u64::from(columns) <= 250_000
        && (Some(moved.source_native_sheet_id) != id(node, "sheetId")
            || moved.source.start_row != moved.destination.start_row
            || moved.source.start_col != moved.destination.start_col)
        // Accepted inverse moves still carry the value. The review pass
        // excludes all reviewed entries from further rejection separately.
        && !flag(node, "ra")
        && destination_snapshots(node, moved)
}

// A child rcc on the destination describes a value replaced by the cut.
// It does not invalidate the moved source, but reversing the whole cut would
// also have to restore every overwritten cell in the same transaction.
fn destination_snapshots(node: &Element, moved: &RevisionCellMove) -> bool {
    let (rows, columns) = moved.destination.extent();
    if node.children.len() as u64 > u64::from(rows) * u64::from(columns) { return false; }
    let mut seen = std::collections::BTreeSet::new();
    node.children.iter().all(|change| {
        if !sheet_node(change, "rcc") || flag(change, "ua") || flag(change, "ra")
            || change.attribute_ns("", "sId").is_some_and(|owner| Some(owner) != node.attribute_ns("", "sheetId"))
            || change.children.len() > 2
        { return false; }
        let Some(address) = change.child("oc").and_then(|old| old.attribute_ns("", "r")) else { return false; };
        let Some(point) = axis::address(address) else { return false; };
        moved.destination.covers(point.0, point.1) && seen.insert(point)
            && (moved.source_native_sheet_id != id(node, "sheetId").unwrap_or_default()
                || !moved.source.covers(point.0, point.1))
            && change.children.iter().all(|cell| {
                (sheet_node(cell, "oc") || sheet_node(cell, "nc")) && cell.attribute_ns("", "r") == Some(address)
            }) && (change.children.len() == 1 || change.child("nc").is_some())
    })
}
