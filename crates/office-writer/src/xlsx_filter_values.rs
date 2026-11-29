//! Native member projection keeps full typed/include/exclude rules in the
//! shared snapshot. Office's raw member lists cannot express every identity.
use std::collections::{BTreeMap, BTreeSet};
use serde_json::Value;
use office_io_common::filter_values::{RecordSelection, SelectionMode, ValueFilter};
use super::{AutoFilterInput, SheetInput, cell_from_entry, custom, operand, range_bounds,
    values_xml, warning, wildcard_literal, none_match};
use crate::{ExportError, ExportWarning};

pub(super) fn write_xml(sheet: &SheetInput, column: u32, filter: &AutoFilterInput,
    selection: &ValueFilter, warnings: &mut Vec<ExportWarning>) -> Result<String, ExportError> {
    match &selection.record_selection {
        Some(RecordSelection::All {}) => return Ok(String::new()),
        Some(RecordSelection::Exclude { values }) if values.is_empty() => return Ok(String::new()),
        Some(RecordSelection::Include { values }) if values.is_empty() => return Ok(none_match()),
        Some(_) => {
            warning(warnings, "AUTOFILTER_TYPED_MEMBERS_SNAPSHOT", sheet, column,
                "Date/Error and raw/typed member identities are retained in the project extension; Office receives current visible members, so reapplying after values or record types change may differ");
            return visible_members(sheet, column, filter);
        }
        None => {}
    }
    if selection.comparison.is_some() {
        warning(warnings, "AUTOFILTER_TABLE_TEXT_SNAPSHOT", sheet, column,
            "table manual text keys and their empty sentinel are retained in the project extension; Office receives current visible raw members and later coercion/reapply may differ");
        return visible_members(sheet, column, filter);
    }
    if selection.selection_mode != Some(SelectionMode::Exclude) { return Ok(values_xml(&selection.selected_items)); }
    if selection.selected_items.is_empty() { return Ok(String::new()); }
    if selection.selected_items.len() <= 2 {
        let mut predicates = String::new();
        for value in &selection.selected_items {
            let value = if value.is_null() || value.as_str() == Some("") { " ".to_owned() } else { wildcard_literal(&operand(Some(value))) };
            predicates.push_str(&custom("notEqual", &value));
        }
        return Ok(format!("<customFilters and=\"1\">{predicates}</customFilters>"));
    }
    warning(warnings, "AUTOFILTER_EXCLUDE_MEMBERS_SNAPSHOT", sheet, column,
        "more than two excluded members exceed the native custom-filter limit; the complete exclusion is retained in the project extension and current visible members are written for Office, whose later reapply may differ");
    visible_members(sheet, column, filter)
}

pub(super) fn visible_members(sheet: &SheetInput, column: u32, filter: &AutoFilterInput) -> Result<String, ExportError> {
    let (first, _, last, _) = range_bounds(&filter.range).ok_or_else(|| ExportError::invalid("invalid AutoFilter snapshot range"))?;
    let hidden = filter.filtered_rows.iter().copied().filter(|row| *row > first && *row <= last).collect::<BTreeSet<_>>();
    let mut rows = BTreeMap::new();
    for (key, raw) in &sheet.cells {
        let Some(cell) = cell_from_entry(key, raw) else { continue; };
        if cell.col != Some(column) { continue; }
        let Some(row) = cell.row.filter(|row| *row > first && *row <= last && !hidden.contains(row)) else { continue; };
        let value = cell.metadata.as_ref().and_then(|metadata| metadata.get("error")).cloned().or(cell.value).unwrap_or(Value::Null);
        rows.insert(row, value);
    }
    let visible_count = (last - first) as usize - hidden.len();
    let implicit_blank = rows.len() < visible_count;
    let mut values = rows.into_values().collect::<Vec<_>>();
    if implicit_blank { values.push(Value::Null); }
    Ok(values_xml(&values))
}
