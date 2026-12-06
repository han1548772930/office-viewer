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

    fn extent(&self) -> (u32, u32) {
        (
            self.end_row - self.start_row + 1,
            self.end_col - self.start_col + 1,
        )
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

pub(super) fn reversible(node: &Element, moved: &RevisionCellMove) -> bool {
    let (rows, columns) = moved.source.extent();
    moved.source.extent() == moved.destination.extent()
        && u64::from(rows) * u64::from(columns) <= 250_000
        && (Some(moved.source_native_sheet_id) != id(node, "sheetId")
            || moved.source.start_row != moved.destination.start_row
            || moved.source.start_col != moved.destination.start_col)
        && !flag(node, "ua")
        && !flag(node, "ra")
        && node.children.is_empty()
}
