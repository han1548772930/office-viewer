//! Project authored defaults to native XLSX row and column XF indices. Ranges
//! remain compact; only the native row elements themselves require expansion.

use std::collections::{BTreeMap, BTreeSet};

use serde_json::{Map, Value};

use super::dimensions::AxisSpanInput;
use super::{MAX_COLUMN_INDEX, MAX_ROW_INDEX, SheetInput, StyleRegistry, WorkbookInput, parse_index};
use crate::ExportError;

pub(super) type StyleRun = AxisSpanInput<usize>;

pub(super) struct AxisStyles {
    rows: Vec<StyleRun>,
    pub columns: Vec<StyleRun>,
}

impl AxisStyles {
    pub fn row_indices(&self) -> impl Iterator<Item = u32> + '_ {
        self.rows.iter().flat_map(|run| run.start..=run.end)
    }

    pub fn row_style(&self, row: u32) -> Option<usize> {
        style_at(&self.rows, row).copied()
    }
}

pub(super) fn style_at<T>(spans: &[AxisSpanInput<T>], index: u32) -> Option<&T> {
    let position = spans.partition_point(|run| run.start <= index);
    spans.get(position.wrapping_sub(1))
        .filter(|run| index <= run.end)
        .map(|run| &run.value)
}

fn patch<'a>(source: Option<&'a Value>, workbook: &'a WorkbookInput) -> Result<Option<&'a Map<String, Value>>, ExportError> {
    match source {
        None | Some(Value::Null) => Ok(None),
        Some(Value::Object(map)) => Ok(Some(map)),
        Some(Value::String(id)) => patch(workbook.styles.get(id).filter(|value| !value.is_string()), workbook),
        _ => Err(ExportError::invalid("Invalid workbook axis style source")),
    }
}

fn merge(base: &mut Map<String, Value>, overlay: &Map<String, Value>) {
    for (key, value) in overlay {
        if key == "font"
            && let Some(overlay) = value.as_object()
            && let Some(font) = base.get_mut(key).and_then(Value::as_object_mut)
        {
            font.extend(overlay.clone());
        } else {
            base.insert(key.clone(), value.clone());
        }
    }
    if let Some(Value::String(strategy)) = overlay.get("wrapStrategy") {
        base.insert("wrap".into(), Value::Bool(strategy == "wrap"));
    }
}

fn runs(
    workbook: &WorkbookInput,
    registry: &mut StyleRegistry,
    maximum: u32,
    spans: &[AxisSpanInput<Value>],
    points: &BTreeMap<String, Value>,
    base: &Map<String, Value>,
    fill_gaps: bool,
) -> Result<Vec<StyleRun>, ExportError> {
    let mut indexed = BTreeMap::new();
    let mut boundaries = BTreeSet::new();
    if fill_gaps {
        boundaries.extend([0, maximum + 1]);
    }
    let mut previous = None;
    for span in spans {
        if span.start > span.end || span.end > maximum || previous.is_some_and(|end| span.start <= end) {
            return Err(ExportError::invalid("Invalid or intersecting worksheet style spans"));
        }
        previous = Some(span.end);
        boundaries.extend([span.start, span.end + 1]);
    }
    for (key, value) in points {
        let index = parse_index(key).filter(|index| *index <= maximum)
            .ok_or_else(|| ExportError::invalid("Worksheet style point exceeds XLSX limits"))?;
        if indexed.insert(index, value).is_some() {
            return Err(ExportError::invalid("Duplicate worksheet style point"));
        }
        boundaries.extend([index, index + 1]);
    }
    let mut output = Vec::<StyleRun>::new();
    let boundaries = boundaries.into_iter().collect::<Vec<_>>();
    for edge in boundaries.windows(2) {
        let start = edge[0];
        let explicit = indexed.get(&start).copied().or_else(|| style_at(spans, start));
        let style = patch(explicit, workbook)?;
        if style.is_none() && !fill_gaps { continue; }
        let mut effective = base.clone();
        if let Some(style) = style { merge(&mut effective, style); }
        let native = serde_json::from_value(Value::Object(effective))
            .map_err(|error| ExportError::invalid(format!("Invalid worksheet axis style: {error}")))?;
        let value = registry.register(Some(&native));
        if let Some(previous) = output.last_mut()
            && previous.end + 1 == start && previous.value == value
        {
            previous.end = edge[1] - 1;
        } else {
            output.push(StyleRun { start, end: edge[1] - 1, value });
        }
    }
    Ok(output)
}

pub(super) fn prepare(workbook: &WorkbookInput, sheet: &SheetInput, registry: &mut StyleRegistry) -> Result<AxisStyles, ExportError> {
    let sheet_default = patch(sheet.default_style.as_ref(), workbook)?;
    let mut base = patch(workbook.default_style.as_ref(), workbook)?.cloned().unwrap_or_default();
    if let Some(style) = sheet_default { merge(&mut base, style); }
    Ok(AxisStyles {
        rows: runs(workbook, registry, MAX_ROW_INDEX, &sheet.row_style_spans, &sheet.row_styles, &base, false)?,
        // XLSX has no sheet-specific default XF. A single all-column run,
        // partitioned only by real overrides, represents it without cells.
        columns: runs(workbook, registry, MAX_COLUMN_INDEX, &sheet.column_style_spans, &sheet.column_styles, &base, sheet_default.is_some_and(|style| !style.is_empty()))?,
    })
}
