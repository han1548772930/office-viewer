//! Snapshot visibility uses the same manual, size, filter and outline reasons
//! as the grid. Intervals remain intervals even for a whole-axis collapse.

use std::collections::{BTreeMap, BTreeSet};
use crate::ExportError;
use super::{ChartInput, Context, SheetInput, WorkbookInput};

pub(super) struct SourceView {
    pub points: Vec<usize>,
    pub fields: Option<BTreeSet<usize>>,
    hidden_cells: Vec<u8>,
    field_count: usize,
}
impl SourceView {
    pub fn cell_visible(&self, field: usize, point: usize) -> bool {
        let bit = point * self.field_count + field;
        self.hidden_cells.get(bit / 8).is_none_or(|byte| byte & (1 << (bit % 8)) == 0)
    }
    pub fn has_hidden_cells(&self) -> bool { self.hidden_cells.iter().any(|byte| *byte != 0) }
}

struct Visibility {
    axes: super::super::dimensions::WorksheetAxisPlan,
    hidden_rows: BTreeSet<u32>,
    collapsed: Vec<(bool, u32, u32)>,
}
impl Visibility {
    fn read(workbook: &WorkbookInput, sheet: &SheetInput) -> Result<Self, ExportError> {
        let axes = super::super::dimensions::prepare(sheet)?;
        let mut hidden_rows = super::super::auto_filter::hidden_rows(sheet);
        for table in workbook.tables.iter().filter(|table| table.sheet_id == sheet.id) {
            for row in table.auto_filter.iter().flatten().flat_map(|filter| &filter.filtered_rows) { hidden_rows.insert(*row); }
        }
        let collapsed = sheet.outline.iter().flat_map(|outline| &outline.groups).filter(|group| group.collapsed)
            .map(|group| (group.axis == "row", group.start, group.end)).collect();
        Ok(Self { axes, hidden_rows, collapsed })
    }
    fn row(&self, row: u32) -> bool { !self.hidden_rows.contains(&row) && !self.axes.manual_row_hidden(row) && self.axes.row_size(row).height > 0.0
        && !self.collapsed.iter().any(|(is_row, start, end)| *is_row && row >= *start && row <= *end) }
    fn column(&self, column: u32) -> bool { !self.axes.column_hidden(column)
        && !self.collapsed.iter().any(|(is_row, start, end)| !*is_row && column >= *start && column <= *end) }
}

/// Only the native forwarding wrapper has source visibility. A locally authored
/// calculation remains a calculation on its own worksheet, just as in the UI.
fn forwarded_reference(formula: &str) -> Option<(String, u32, u32)> {
    let formula = formula.trim().trim_start_matches('=').trim();
    let references = office_io_common::formula_references::references(formula);
    let first = references.first()?;
    if first.kind != office_io_common::formula_references::ReferenceKind::Cell { return None; }
    let forwarded = if references.len() == 1 { formula[..first.start].trim().is_empty() && formula[first.end..].trim().is_empty() }
        else if references.len() == 2 {
            let second = &references[1];
            first.prefix == second.prefix && first.row == second.row && first.col == second.col
                && formula[..first.start].trim().eq_ignore_ascii_case("IF(ISBLANK(")
                && matches!(formula[first.end..second.start].trim().to_ascii_uppercase().as_str(), "),NA()," | "),\"\",")
                && formula[second.end..].trim() == ")"
        } else { false };
    let name = first.prefix.strip_suffix('!')?.trim();
    let name = name.strip_prefix('\'').and_then(|value| value.strip_suffix('\'')).unwrap_or(name).replace("''", "'");
    (forwarded && !name.contains(['[', ']'])).then_some((name, first.row, first.col))
}

pub(super) fn read(workbook: &WorkbookInput, chart: &ChartInput, source: &Context<'_>) -> Result<SourceView, ExportError> {
    let mut points = Vec::new();
    points.try_reserve(source.point_count).map_err(|_| ExportError::invalid("CHART_HELPER_RESOURCE_LIMIT: source visibility exceeds its point budget"))?;
    if !chart.options.plot_visible_only.unwrap_or(true) {
        points.extend(0..source.point_count);
        return Ok(SourceView { points, fields: None, hidden_cells: Vec::new(), field_count: source.field_count });
    }
    let visibility = Visibility::read(workbook, source.sheet)?;
    let mut fields = BTreeSet::new();
    for field in 0..source.field_count {
        let (row, column) = source.coordinates(chart, field, None)?;
        if if chart.source.orientation == "columns" { visibility.column(column) } else { visibility.row(row) } { fields.insert(field); }
    }
    for point in 0..source.point_count {
        let (row, column) = source.coordinates(chart, 0, Some(point))?;
        if if chart.source.orientation == "columns" { visibility.row(row) } else { visibility.column(column) } { points.push(point); }
    }
    let native = source.sheet.metadata.as_ref().and_then(|metadata| metadata.get("officeNativeChartData"))
        .is_some_and(|marker| marker.get("version").and_then(serde_json::Value::as_u64) == Some(1));
    let mut hidden_cells = Vec::new();
    if native {
        let bytes = source.field_count.checked_mul(source.point_count).and_then(|cells| cells.checked_add(7)).map(|cells| cells / 8)
            .ok_or_else(|| ExportError::invalid("native chart source visibility exceeds its budget"))?;
        hidden_cells.try_reserve(bytes).map_err(|_| ExportError::invalid("native chart source visibility exceeds its budget"))?;
        hidden_cells.resize(bytes, 0);
        let names = workbook.sheets.iter().enumerate().map(|(index, sheet)| (sheet.name.to_lowercase(), index)).collect::<BTreeMap<_, _>>();
        let mut sources = BTreeMap::<usize, Visibility>::new();
        for point in &points { for field in 0..source.field_count {
            let (row, column) = source.coordinates(chart, field, Some(*point))?;
            let cell = source.sheet.cells.get(&format!("{row}:{column}")).or_else(|| source.sheet.cells.get(&super::cell_ref(row, column)));
            let Some((name, row, column)) = cell.and_then(|cell| cell.get("formula")).and_then(serde_json::Value::as_str).and_then(forwarded_reference) else { continue; };
            let index = *names.get(&name.to_lowercase()).ok_or_else(|| ExportError::invalid("native chart current formula source worksheet is missing"))?;
            if !sources.contains_key(&index) { sources.insert(index, Visibility::read(workbook, &workbook.sheets[index])?); }
            let visibility = &sources[&index];
            if !visibility.row(row) || !visibility.column(column) { let bit = point * source.field_count + field; hidden_cells[bit / 8] |= 1 << (bit % 8); }
        } }
    }
    Ok(SourceView { points, fields: Some(fields), hidden_cells, field_count: source.field_count })
}
