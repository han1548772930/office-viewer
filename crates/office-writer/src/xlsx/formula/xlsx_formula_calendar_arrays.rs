//! Preserve the native array anchor and its cached children in calendar views.
//! ONLYOFFICE core 17bd0351dd, Worksheets/SheetData.cpp, associates an array
//! expression with the range owned by its anchor.

use super::super::{SheetInput, calculated_columns, cell_from_entry, cell_ref};
use crate::ExportError;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

type Coordinate = (u32, u32);

#[derive(Clone, Copy)]
pub(super) struct ArrayFootprint {
    end: Coordinate,
    dynamic: bool,
}

#[derive(Default)]
pub(super) struct CalendarArrays {
    anchors: BTreeMap<Coordinate, ArrayFootprint>,
}

impl CalendarArrays {
    pub(super) fn collect(sheet: &SheetInput) -> Result<BTreeMap<bool, Self>, ExportError> {
        let mut calendars = BTreeMap::<bool, Self>::new();
        for (key, value) in &sheet.cells {
            let Some(calendar) = super::formula_source(value)
                .and_then(|source| source.get("date1904"))
                .and_then(Value::as_bool)
            else {
                continue;
            };
            let Some(cell) = cell_from_entry(key, value) else {
                continue;
            };
            let Some(marker) = calculated_columns::array_marker(&cell) else {
                continue;
            };
            let anchor = (cell.row.unwrap_or_default(), cell.col.unwrap_or_default());
            let end = calculated_columns::array_end(marker, &cell)?.unwrap_or(anchor);
            calendars.entry(calendar).or_default().anchors.insert(
                anchor,
                ArrayFootprint {
                    end,
                    dynamic: marker.get("dynamic").is_some(),
                },
            );
        }
        Ok(calendars)
    }

    pub(super) fn owns_anchor(&self, row: u32, col: u32) -> bool {
        self.anchors.contains_key(&(row, col))
    }

    pub(super) fn result_reference(&self, row: u32, col: u32, reference: String) -> String {
        match self.anchors.get(&(row, col)) {
            Some(array) if array.dynamic => format!("_xlfn.ANCHORARRAY({reference})"),
            Some(array) if array.end != (row, col) => {
                format!("{reference}:{}", cell_ref(array.end.0, array.end.1))
            }
            _ => reference,
        }
    }

    pub(super) fn cached_children(
        &self,
        sheet: &SheetInput,
    ) -> Result<BTreeSet<Coordinate>, ExportError> {
        // Sweep authored coordinates and array boundaries by row. A sparse
        // array can span a large rectangle without materializing empty cells.
        let mut events = Vec::new();
        for (&anchor, array) in &self.anchors {
            if anchor != array.end {
                events.push((anchor.0, true, anchor, array.end.1));
                events.push((array.end.0 + 1, false, anchor, array.end.1));
            }
        }
        if events.is_empty() {
            return Ok(BTreeSet::new());
        }
        events.sort_unstable();
        let mut coordinates = sheet
            .cells
            .iter()
            .filter_map(|(key, value)| {
                let cell = cell_from_entry(key, value)?;
                cell.row.zip(cell.col)
            })
            .collect::<Vec<_>>();
        coordinates.sort_unstable();
        let mut events = events.into_iter().peekable();
        let mut active = BTreeMap::<u32, (u32, u32)>::new();
        let mut children = BTreeSet::new();
        for (row, col) in coordinates {
            while events.peek().is_some_and(|event| event.0 <= row) {
                let (_, opens, (top, left), right) = events.next().expect("peeked array boundary");
                if opens {
                    if active
                        .range(..=right)
                        .next_back()
                        .is_some_and(|(_, &(_, end))| end >= left)
                    {
                        return Err(ExportError::invalid(
                            "ARRAY_FORMULA_INVALID: overlapping calendar arrays",
                        ));
                    }
                    active.insert(left, (top, right));
                } else {
                    active.remove(&left);
                }
            }
            if active
                .range(..=col)
                .next_back()
                .is_some_and(|(&left, &(top, right))| col <= right && (row, col) != (top, left))
            {
                children.insert((row, col));
            }
        }
        Ok(children)
    }
}
