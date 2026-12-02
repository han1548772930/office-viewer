//! Native, editable DrawingML chart plots. Placement stays in the XLSX host.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use crate::{ExportError, xml};
use office_io_common::chart_kind::{NativeChartKind, native_chart_kind};
use office_io_common::chart_options::Series;
use office_io_common::chart_color::ChartColor;
use office_io_common::chart_xml;
use super::{WorkbookInput, SheetInput, ChartInput, range_bounds, safe_sheet_names, chart_range_formula, cell_ref, MAX_ROW_INDEX, MAX_COLUMN_INDEX};

#[path = "xlsx_chart_style.rs"]
mod style;
#[path = "xlsx_chart_paint.rs"]
mod paint;
#[path = "xlsx_chart_bindings.rs"]
mod bindings;
#[path = "xlsx_chart_source.rs"]
mod source_view;
#[path = "xlsx_chart_warnings.rs"]
mod warnings;
#[path = "xlsx_chart_dates.rs"]
mod dates;
#[path = "xlsx_chart_series.rs"]
mod series_plan;
use series_plan::specifications;
#[path = "xlsx_chart_native_merge.rs"]
pub(super) mod native_merge;

#[derive(Debug, Clone)]
pub(super) struct NativeVector { formula: String, values: Vec<Option<f64>> }
#[derive(Debug, Clone)]
pub(super) struct NativeCategory { formula: String, values: Vec<String>, dates: Option<Vec<Option<f64>>>, levels: Option<Vec<Vec<String>>> }
#[derive(Debug, Clone)]
pub(super) struct NativeGroup { name: String, vectors: BTreeMap<(usize, bool), NativeVector>, date_vectors: BTreeMap<usize, NativeVector>, default_size: Option<NativeVector> }
#[derive(Debug, Clone)]
pub(super) struct NativeHelper { sheet_name: String, key: String }
#[derive(Debug, Default, Clone)]
pub(super) struct NativeBindings {
    category: Option<NativeCategory>,
    series_categories: BTreeMap<usize, NativeCategory>,
    vectors: BTreeMap<(usize, bool), NativeVector>,
    date_vectors: BTreeMap<usize, NativeVector>,
    default_size: Option<NativeVector>,
    groups: Vec<NativeGroup>,
    helper: Option<NativeHelper>,
    visible_fields: Option<BTreeSet<usize>>,
    point_count: usize,
    empty: bool,
}

pub(super) fn prepare_native_bindings(workbook: &mut WorkbookInput, diagnostics: &mut Vec<crate::ExportWarning>) -> Result<(), ExportError> {
    bindings::prepare(workbook, diagnostics)
}

pub(super) fn validate_pivot_bindings(
    workbook: &WorkbookInput,
    warnings: &mut Vec<crate::ExportWarning>,
) -> Result<(), ExportError> {
    for chart in workbook.charts.as_deref().unwrap_or(&[]) {
        let owned = chart.office_owned_pivot.is_some();
        if owned && chart.office_pivot_projection.is_some() {
            return Err(ExportError::invalid("pivot chart has multiple worksheet projections"));
        }
        let Some(owner) = chart.office_owned_pivot.as_ref().or(chart.office_pivot_projection.as_ref()) else {
            if chart.owned_pivot.is_some() {
                warnings.push(crate::ExportWarning::new(
                    "CHART_NATIVE_OWNED_PIVOT_PROJECTION",
                    format!(
                        "Chart {} has no prepared owned PivotTable worksheet or series projection",
                        chart.id
                    ),
                ));
            }
            continue;
        };
        let sheet = chart
            .source
            .sheet_id
            .as_deref()
            .and_then(|id| workbook.sheets.iter().find(|sheet| sheet.id == id));
        let pivot = chart.pivot_table_id.as_ref().and_then(|id| {
            workbook
                .pivot_tables
                .as_deref()
                .unwrap_or(&[])
                .iter()
                .find(|pivot| pivot.id == *id)
        });
        let marker = if owned { "office-studio:owned-pivot:v1:" } else { "office-studio:chart-helper:v1:" };
        let marker = format!("{marker}{}", owner.key);
        let prefix = if owned { "__ov_pivot_" } else { "__ov_chart_pivot_" };
        let valid = sheet.zip(pivot).is_some_and(|(sheet, pivot)| {
            let anchor_matches = if owned {
                pivot.anchor.sub_unit_id == sheet.id && pivot.anchor.row == 2 && pivot.anchor.col == 0
            } else {
                pivot.anchor.sub_unit_id != sheet.id
            };
            sheet.name == owner.helper_sheet_name
                && sheet.name.starts_with(prefix)
                && !sheet.visible
                && anchor_matches
                && scalar(sheet, 0, 0).and_then(serde_json::Value::as_str) == Some(marker.as_str())
        });
        if !valid
            || owned && chart.owned_pivot.as_ref().is_none_or(|report| !report.is_object())
            || !owned && chart.owned_pivot.is_some()
        {
            return Err(ExportError::invalid(format!(
                "Chart {} has an invalid PivotTable worksheet binding",
                chart.id
            )));
        }
    }
    Ok(())
}

const MAX_SERIES: usize = 1024;
const MAX_STATISTICS: usize = 4096;
const DEFAULT_PALETTE: &[&str] = &["#5470c6", "#91cc75", "#fac858", "#ee6666", "#73c0de", "#3ba272", "#fc8452", "#9a60b4", "#ea7ccc"];

pub(super) struct Context<'a> {
    sheet: &'a SheetInput,
    sheet_name: String,
    bounds: (u32, u32, u32, u32),
    field_count: usize,
    point_count: usize,
}

pub(super) fn context<'a>(
    workbook: &'a WorkbookInput,
    chart: &ChartInput,
) -> Result<Context<'a>, ExportError> {
    let pivot = chart
        .pivot_table_id
        .as_ref()
        .filter(|_| chart.office_owned_pivot.is_none() && chart.office_pivot_projection.is_none())
        .and_then(|id| {
            workbook
                .pivot_tables
                .as_deref()
                .unwrap_or(&[])
                .iter()
                .find(|pivot| pivot.id == *id)
        });
    let source_id = pivot
        .map(|pivot| pivot.anchor.sub_unit_id.as_str())
        .or(chart.source.sheet_id.as_deref())
        .unwrap_or(&chart.sheet_id);
    let sheet_index = workbook
        .sheets
        .iter()
        .position(|sheet| sheet.id == source_id)
        .ok_or_else(|| {
            ExportError::invalid(format!(
                "chart {} references an unknown data source worksheet",
                chart.id
            ))
        })?;
    let sheet = &workbook.sheets[sheet_index];
    let sheet_name = safe_sheet_names(workbook.sheets.iter().map(|sheet| sheet.name.as_str())).into_iter().nth(sheet_index)
        .ok_or_else(|| ExportError::invalid("missing chart source worksheet name"))?;
    let bounds = pivot.and_then(|pivot| pivot.output_range.as_ref())
        .map_or_else(|| range_bounds(&chart.source.range), |range| range.bounds())
        .ok_or_else(|| ExportError::invalid(format!("chart {} source range is missing", chart.id)))?;
    let (first_row, first_col, last_row, last_col) = bounds;
    if first_row >= last_row || first_col >= last_col || last_row > MAX_ROW_INDEX || last_col > MAX_COLUMN_INDEX
        || sheet.row_count.is_some_and(|count| last_row >= count) || sheet.column_count.is_some_and(|count| last_col >= count) {
        return Err(ExportError::invalid(format!("chart {} source must contain a header and data within XLSX worksheet limits", chart.id)));
    }
    let (field_count, point_count) = match chart.source.orientation.as_str() {
        "columns" => ((last_col - first_col + 1) as usize, (last_row - first_row) as usize),
        "rows" => ((last_row - first_row + 1) as usize, (last_col - first_col) as usize),
        _ => return Err(ExportError::invalid(format!("chart {} has an invalid source orientation", chart.id))),
    };
    if chart.category_field >= field_count { return Err(ExportError::invalid(format!("chart {} category field is outside the source range", chart.id))); }
    Ok(Context { sheet, sheet_name, bounds, field_count, point_count })
}

fn scalar(sheet: &SheetInput, row: u32, col: u32) -> Option<&serde_json::Value> {
    let coordinate = format!("{row}:{col}");
    let cell = sheet.cells.get(&coordinate).or_else(|| sheet.cells.get(&cell_ref(row, col)))?;
    cell.get("value")
}

fn text(value: Option<&serde_json::Value>) -> String {
    match value { Some(serde_json::Value::String(value)) => value.clone(), Some(serde_json::Value::Number(value)) => value.as_f64().map(|value| ryu_js::Buffer::new().format_finite(value).to_owned()).unwrap_or_default(), Some(serde_json::Value::Bool(value)) => value.to_string(), _ => String::new() }
}

fn numeric(value: Option<&serde_json::Value>) -> Option<f64> {
    match value {
        Some(serde_json::Value::Number(value)) => value.as_f64().filter(|value| value.is_finite()),
        Some(serde_json::Value::String(value)) if !value.trim().is_empty() => value.trim().parse::<f64>().ok().filter(|value| value.is_finite()),
        _ => None,
    }
}

impl Context<'_> {
    fn coordinates(&self, chart: &ChartInput, field: usize, point: Option<usize>) -> Result<(u32, u32), ExportError> {
        if field >= self.field_count { return Err(ExportError::invalid(format!("chart {} field {field} is outside the source range", chart.id))); }
        let (row, col, _, _) = self.bounds;
        let offset = point.map_or(0, |point| point as u32 + 1);
        Ok(if chart.source.orientation == "columns" { (row + offset, col + field as u32) } else { (row + field as u32, col + offset) })
    }
    fn header(&self, chart: &ChartInput, field: usize) -> Result<(String, String), ExportError> {
        let (row, col) = self.coordinates(chart, field, None)?;
        Ok((chart_range_formula(&self.sheet_name, row, col, row, col), text(scalar(self.sheet, row, col))))
    }
    fn vector_formula(&self, chart: &ChartInput, field: usize) -> Result<String, ExportError> {
        let (first_row, first_col) = self.coordinates(chart, field, Some(0))?;
        let (last_row, last_col) = self.coordinates(chart, field, Some(self.point_count - 1))?;
        Ok(chart_range_formula(&self.sheet_name, first_row, first_col, last_row, last_col))
    }
    fn numeric_vector(&self, chart: &ChartInput, field: usize) -> Result<(String, Vec<Option<f64>>), ExportError> {
        let formula = self.vector_formula(chart, field)?;
        let mut numbers = Vec::new();
        numbers.try_reserve_exact(self.point_count).map_err(|_| ExportError::invalid("CHART_XML_RESOURCE_LIMIT: chart numeric source allocation failed"))?;
        for point in 0..self.point_count {
            let (row, col) = self.coordinates(chart, field, Some(point))?;
            numbers.push(numeric(scalar(self.sheet, row, col)));
        }
        Ok((formula, numbers))
    }
    fn category_vector(&self, chart: &ChartInput, field: usize) -> Result<(String, Vec<String>), ExportError> {
        let formula = self.vector_formula(chart, field)?;
        let mut strings = Vec::new();
        strings.try_reserve_exact(self.point_count).map_err(|_| ExportError::invalid("CHART_XML_RESOURCE_LIMIT: chart category source allocation failed"))?;
        for point in 0..self.point_count {
            let (row, col) = self.coordinates(chart, field, Some(point))?;
            strings.push(text(scalar(self.sheet, row, col)));
        }
        Ok((formula, strings))
    }
}

fn append_chart_escaped(out: &mut String, value: &str) -> Result<(), ExportError> {
    let mut start = 0;
    for (offset, character) in value.char_indices() {
        let entity = match character { '&' => "&amp;", '<' => "&lt;", '>' => "&gt;", '"' => "&quot;", '\'' => "&apos;", _ => continue };
        append_chart_xml(out, &value[start..offset])?;
        append_chart_xml(out, entity)?;
        start = offset + character.len_utf8();
    }
    append_chart_xml(out, &value[start..])
}

fn append_string_cache(out: &mut String, values: &[String]) -> Result<(), ExportError> {
    append_chart_xml(out, &format!("<c:strCache><c:ptCount val=\"{}\"/>", values.len()))?;
    for (index, value) in values.iter().enumerate() {
        append_chart_xml(out, &format!("<c:pt idx=\"{index}\"><c:v>"))?;
        append_chart_escaped(out, value)?;
        append_chart_xml(out, "</c:v></c:pt>")?;
    }
    append_chart_xml(out, "</c:strCache>")
}

fn append_number_cache_contents(out: &mut String, length: usize, format: &str,
    points: impl Iterator<Item = (usize, Option<f64>)>) -> Result<(), ExportError> {
    append_chart_xml(out, "<c:formatCode>")?;
    append_chart_escaped(out, format)?;
    append_chart_xml(out, &format!("</c:formatCode><c:ptCount val=\"{length}\"/>"))?;
    for (index, value) in points {
        if let Some(value) = value {
            if !value.is_finite() { return Err(ExportError::invalid("chart numeric cache contains a non-finite value")); }
            append_chart_xml(out, &format!("<c:pt idx=\"{index}\"><c:v>{value}</c:v></c:pt>"))?;
        }
    }
    Ok(())
}

fn append_number_reference(out: &mut String, tag: &str, formula: &str, values: &[Option<f64>], format: &str) -> Result<(), ExportError> {
    append_chart_xml(out, &format!("<c:{tag}><c:numRef><c:f>"))?;
    append_chart_escaped(out, formula)?;
    append_chart_xml(out, "</c:f><c:numCache>")?;
    append_number_cache_contents(out, values.len(), format, values.iter().copied().enumerate())?;
    append_chart_xml(out, &format!("</c:numCache></c:numRef></c:{tag}>"))
}

#[derive(Debug, Clone)]
struct SeriesSpec {
    field: usize,
    kind: NativeChartKind,
    secondary: bool,
    x_field: Option<usize>,
    size_field: Option<usize>,
    style: Series,
    group_index: Option<usize>,
    source_name: Option<String>,
}

fn append_statistics(out: &mut String, context: &Context<'_>, chart: &ChartInput, spec: &SeriesSpec) -> Result<(), ExportError> {
    let trends = chart.options.trendlines.iter().filter(|trend| trend.series_index == spec.field
        && trend.series_name.as_deref().is_none_or(|name| spec.source_name.as_deref() == Some(name)));
    let errors = chart.options.error_bars.iter().filter(|error| error.series_index == spec.field
        && error.series_name.as_deref().is_none_or(|name| spec.source_name.as_deref() == Some(name)));
    for trend in trends {
        if spec.kind.pie || spec.kind.three_d || spec.kind.plot == "radarChart" || matches!(spec.kind.grouping, Some("stacked" | "percentStacked")) { return Err(ExportError::unsupported("this native plot cannot represent the authored trendline")); }
        if !matches!(trend.kind.as_str(), "exp" | "linear" | "log" | "movingAvg" | "poly" | "pow") { return Err(ExportError::invalid("chart trendline type is invalid")); }
        append_chart_xml(out, "<c:trendline>")?;
        if let Some(name) = &trend.name {
            append_chart_xml(out, "<c:name>")?;
            append_chart_escaped(out, name)?;
            append_chart_xml(out, "</c:name>")?;
        }
        append_chart_xml(out, &style::shape(None, None, Some(&trend.line), Some("#666666"))?)?;
        append_chart_xml(out, &format!("<c:trendlineType val=\"{}\"/>", trend.kind))?;
        if trend.kind == "poly" {
            let order = trend.order.unwrap_or(2);
            if !(2..=6).contains(&order) { return Err(ExportError::invalid("polynomial trendline order must be 2..6")); }
            append_chart_xml(out, &format!("<c:order val=\"{order}\"/>"))?;
        }
        if trend.kind == "movingAvg" {
            let period = trend.period.unwrap_or(2);
            if !(2..=255).contains(&period) { return Err(ExportError::invalid("moving-average trendline period must be 2..255")); }
            append_chart_xml(out, &format!("<c:period val=\"{period}\"/>"))?;
        }
        append_chart_xml(out, &format!("<c:dispRSqr val=\"{}\"/><c:dispEq val=\"{}\"/></c:trendline>", u8::from(trend.show_r2.unwrap_or(false)), u8::from(trend.show_formula.unwrap_or(false))))?;
    }
    let mut directions = BTreeSet::new();
    for error in errors {
        if spec.kind.pie || spec.kind.three_d || spec.kind.plot == "radarChart" || spec.kind.plot == "stockChart" { return Err(ExportError::unsupported("this native plot cannot represent the authored error bars")); }
        if !matches!(error.direction.as_str(), "x" | "y") || error.direction == "x" && !matches!(spec.kind.plot, "scatterChart" | "bubbleChart") { return Err(ExportError::invalid("error bar direction is invalid for this native plot")); }
        if !directions.insert(error.direction.as_str()) { return Err(ExportError::invalid("each native series can contain one error bar per direction")); }
        if !matches!(error.kind.as_str(), "both" | "plus" | "minus") || !matches!(error.value_type.as_str(), "fixedVal" | "percentage" | "stdDev" | "stdErr" | "cust") { return Err(ExportError::invalid("chart error bar type is invalid")); }
        append_chart_xml(out, &format!("<c:errBars><c:errDir val=\"{}\"/><c:errBarType val=\"{}\"/><c:errValType val=\"{}\"/><c:noEndCap val=\"{}\"/>", error.direction, error.kind, error.value_type, u8::from(error.no_end_cap.unwrap_or(false))))?;
        if error.value_type == "cust" {
            for (tag, field, required) in [("plus", error.plus_index, error.kind != "minus"), ("minus", error.minus_index, error.kind != "plus")] {
                if !required { continue; }
                let field = field.ok_or_else(|| ExportError::invalid("custom error bars require their source fields"))?;
                let (formula, values) = bound_vector(context, chart, spec, field, false)?;
                if values.iter().flatten().any(|value| *value < 0.0) { return Err(ExportError::invalid("custom error magnitudes must be non-negative")); }
                append_number_reference(out, tag, &formula, &values, "General")?;
            }
        } else if error.value_type != "stdErr" {
            let value = style::number(error.value.unwrap_or(1.0), 0.0, f64::MAX, "error value")?;
            append_chart_xml(out, &format!("<c:val val=\"{value}\"/>"))?;
        }
        append_chart_xml(out, &style::shape(None, None, error.line.as_ref(), Some("#666666"))?)?;
        append_chart_xml(out, "</c:errBars>")?;
    }
    Ok(())
}

fn append_series(out: &mut String, context: &Context<'_>, chart: &ChartInput, spec: &SeriesSpec, index: usize) -> Result<(), ExportError> {
    let name_field = spec.style.name_field;
    if name_field.is_some_and(|field| field >= context.field_count) { return Err(ExportError::invalid("chart series name field is invalid")); }
    let (name_formula, name) = context.header(chart, name_field.unwrap_or(spec.field))?;
    let (value_formula, values) = bound_vector(context, chart, spec, spec.field, chart.options.invalid_value_strategy.as_deref() == Some("zero"))?;
    if spec.kind.pie && (!values.iter().flatten().any(|value| *value > 0.0) || values.iter().flatten().any(|value| *value < 0.0)) { return Err(ExportError::invalid("pie values must be non-negative with a positive total")); }
    let base_color = spec.style.color.clone().unwrap_or_else(|| ChartColor::from(chart.palette.get(index % chart.palette.len().max(1)).map(String::as_str).unwrap_or(DEFAULT_PALETTE[index % DEFAULT_PALETTE.len()])));
    let fill_opacity = spec.style.fill_opacity.or_else(|| matches!(spec.kind.plot, "areaChart" | "area3DChart").then_some(0.28));
    let color = paint::series_color(chart, spec, &base_color, &spec.style, false)?;
    let representative = base_color.representative().map_err(ExportError::invalid)?;
    append_chart_xml(out, &format!("<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>"))?;
    let literal_name = spec.style.name.as_deref().or_else(|| name_field.is_none().then(|| spec.group_index
        .and_then(|index| chart.native_bindings.as_ref()?.groups.get(index)).map(|group| group.name.as_str())).flatten());
    if let Some(name) = literal_name {
        append_chart_xml(out, "<c:tx><c:v>")?;
        append_chart_escaped(out, name)?;
        append_chart_xml(out, "</c:v></c:tx>")?;
    }
    else {
        append_chart_xml(out, "<c:tx><c:strRef><c:f>")?;
        append_chart_escaped(out, &name_formula)?;
        append_chart_xml(out, "</c:f>")?;
        append_string_cache(out, &[name])?;
        append_chart_xml(out, "</c:strRef></c:tx>")?;
    }
    append_chart_xml(out, &style::series_shape(&spec.style, &color, fill_opacity, matches!(spec.kind.plot, "lineChart" | "line3DChart" | "scatterChart" | "stockChart"))?)?;
    if matches!(spec.kind.plot, "lineChart" | "line3DChart" | "scatterChart" | "radarChart" | "stockChart") {
        append_chart_xml(out, &style::painted_marker(spec.style.point.as_ref(), Some(&color), spec.style.border.as_ref(), fill_opacity, spec.style.fill_pattern.as_ref().and_then(Option::as_ref))?)?;
    }
    if spec.kind.pie {
        if let Some(explosion) = chart.options.pie.as_ref().and_then(|pie| pie.explosion) { append_chart_xml(out, &format!("<c:explosion val=\"{}\"/>", style::integer(explosion, 0.0, 100.0, "pie explosion")?))?; }
    }
    let mut point_indexes = spec.style.data_points.keys().copied().collect::<BTreeSet<_>>();
    if paint::automatic_enabled(chart) && matches!(spec.kind.plot, "barChart" | "bar3DChart") {
        point_indexes.extend(values.iter().enumerate().filter_map(|(index, value)| {
            if !value.is_some_and(|value| value < 0.0) { return None; }
            let point = spec.style.data_points.get(&index);
            let color = point.and_then(|point| point.color.as_ref()).unwrap_or(&base_color);
            let pattern = point.and_then(|point| point.fill_pattern.as_ref()).or(spec.style.fill_pattern.as_ref()).and_then(Option::as_ref);
            (color.as_solid().is_some() && pattern.is_none()).then_some(index)
        }));
    }
    for point_index in &point_indexes {
        if *point_index >= chart.native_bindings.as_ref().map_or(context.point_count, |bindings| bindings.point_count) { continue; }
        let default = office_io_common::chart_options::Point::default();
        let point = spec.style.data_points.get(point_index).unwrap_or(&default);
        let point_base = point.color.as_ref().unwrap_or(&base_color);
        let point_border = if point.border.is_some() || spec.style.border.is_some() { Some(style::overlay(spec.style.border.as_ref(), point.border.as_ref())?) } else { None };
        let point_style = Series { fill_opacity: point.fill_opacity.or(fill_opacity),
            fill_pattern: point.fill_pattern.clone().or_else(|| spec.style.fill_pattern.clone()), border: point_border, ..Default::default() };
        let point_color = paint::series_color(chart, spec, point_base, &point_style, values.get(*point_index).copied().flatten().is_some_and(|value| value < 0.0))?;
        append_chart_xml(out, &format!("<c:dPt><c:idx val=\"{point_index}\"/>"))?;
        if matches!(spec.kind.plot, "lineChart" | "line3DChart" | "scatterChart" | "radarChart" | "stockChart") {
            let inherited_marker = spec.style.point.as_ref();
            let marker_border = inherited_marker.and_then(|marker| marker.border.as_ref());
            let point_marker = office_io_common::chart_options::Marker {
                shape: point.shape.clone().or_else(|| inherited_marker.and_then(|marker| marker.shape.clone())),
                size: point.size.or_else(|| inherited_marker.and_then(|marker| marker.size)),
                // Path colors are an actual marker fill. Keep the typed paint
                // in point_color instead of replacing it with its solid sample.
                color: match point.color.as_ref() {
                    Some(ChartColor::PathGradient(_)) => None,
                    Some(color) => Some(color.representative().map_err(ExportError::invalid)?),
                    None => inherited_marker.and_then(|marker| marker.color.clone()),
                },
                visible: inherited_marker.and_then(|marker| marker.visible),
                border: if marker_border.is_some() || point.border.is_some() { Some(style::overlay(marker_border, point.border.as_ref())?) } else { None },
            };
            append_chart_xml(out, &style::painted_marker(Some(&point_marker), Some(&point_color), spec.style.border.as_ref(), point_style.fill_opacity, point_style.fill_pattern.as_ref().and_then(Option::as_ref))?)?;
        }
        append_chart_xml(out, &style::painted_shape(&point_color, point_style.fill_opacity, point_style.fill_pattern.as_ref().and_then(Option::as_ref), point_style.border.as_ref(), Some(&representative))?)?;
        append_chart_xml(out, "</c:dPt>")?;
    }
    let pie = chart.options.pie.as_ref();
    let label = if spec.kind.pie { style::overlay(spec.style.label.as_ref(), pie.and_then(|pie| pie.label.as_ref()))? } else { spec.style.label.clone().unwrap_or_default() };
    append_chart_xml(out, &style::labels(Some(&label), pie.and_then(|pie| pie.show_label_line), spec.kind.pie)?)?;
    append_statistics(out, context, chart, spec)?;
    if let Some(x_field) = spec.x_field {
        let (formula, numbers) = if dates::enabled(chart, spec.kind) { bound_date_vector(chart, spec, x_field)? }
            else { bound_vector(context, chart, spec, x_field, false)? };
        append_number_reference(out, "xVal", &formula, &numbers, "General")?;
        append_number_reference(out, "yVal", &value_formula, &values, "General")?;
        if spec.kind.plot == "bubbleChart" {
            if let Some(size_field) = spec.size_field {
                let (formula, numbers) = bound_vector(context, chart, spec, size_field, false)?;
                append_number_reference(out, "bubbleSize", &formula, &numbers, "General")?;
            } else if let Some(vector) = chart.native_bindings.as_ref().and_then(|bindings| {
                if let Some(index) = spec.group_index { bindings.groups.get(index)?.default_size.as_ref() } else { bindings.default_size.as_ref() }
            }) {
                append_number_reference(out, "bubbleSize", &vector.formula, &vector.values, "General")?;
            } else {
                append_chart_xml(out, "<c:bubbleSize><c:numLit>")?;
                append_number_cache_contents(out, values.len(), "General", (0..values.len()).map(|index| (index, Some(1.0))))?;
                append_chart_xml(out, "</c:numLit></c:bubbleSize>")?;
            }
        }
    } else {
        if dates::enabled(chart, spec.kind) {
            let category = chart.native_bindings.as_ref().and_then(|bindings| bindings.series_categories.get(&spec.field).or(bindings.category.as_ref()))
                .ok_or_else(|| ExportError::invalid("date category formula bindings were not prepared"))?;
            let values = category.dates.as_ref().ok_or_else(|| ExportError::invalid("date categories are missing their numeric serials"))?;
            let format = chart.x_axis.as_ref().and_then(|axis| axis.format.as_deref()).unwrap_or("yyyy-mm-dd");
            append_number_reference(out, "cat", &category.formula, values, format)?;
        } else {
            let bound = chart.native_bindings.as_ref().and_then(|bindings| bindings.series_categories.get(&spec.field).or(bindings.category.as_ref()));
            if let Some(category) = bound.filter(|category| category.levels.is_some()) {
                append_chart_xml(out, "<c:cat><c:multiLvlStrRef><c:f>")?; append_chart_escaped(out, &category.formula)?;
                append_chart_xml(out, &format!("</c:f><c:multiLvlStrCache><c:ptCount val=\"{}\"/>", category.values.len()))?;
                for level in category.levels.as_ref().unwrap().iter().rev() {
                    append_chart_xml(out, "<c:lvl>")?;
                    for (index, value) in level.iter().enumerate() {
                        append_chart_xml(out, &format!("<c:pt idx=\"{index}\"><c:v>"))?; append_chart_escaped(out, value)?;
                        append_chart_xml(out, "</c:v></c:pt>")?;
                    }
                    append_chart_xml(out, "</c:lvl>")?;
                }
                append_chart_xml(out, "</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>")?;
            } else {
            let (formula, categories): (Cow<'_, str>, Cow<'_, [String]>) = if let Some(categories) = bound {
                (Cow::Borrowed(categories.formula.as_str()), Cow::Borrowed(categories.values.as_slice()))
            } else {
                let field = chart.series_to_category.get(&spec.field).and_then(|fields| fields.first()).copied().unwrap_or(chart.category_field);
                let (formula, categories) = context.category_vector(chart, field)?;
                (Cow::Owned(formula), Cow::Owned(categories))
            };
            append_chart_xml(out, "<c:cat><c:strRef><c:f>")?;
            append_chart_escaped(out, &formula)?;
            append_chart_xml(out, "</c:f>")?;
            append_string_cache(out, &categories)?;
            append_chart_xml(out, "</c:strRef></c:cat>")?;
            }
        }
        append_number_reference(out, "val", &value_formula, &values, "General")?;
    }
    if matches!(spec.kind.plot, "lineChart" | "line3DChart" | "scatterChart" | "stockChart") {
        let smooth = matches!(spec.kind.plot, "lineChart" | "line3DChart")
            && chart.options.area.as_ref().and_then(|area| area.line_style.as_deref()) == Some("smooth");
        append_chart_xml(out, if smooth { "<c:smooth val=\"1\"/>" } else { "<c:smooth val=\"0\"/>" })?;
    }
    append_chart_xml(out, "</c:ser>")
}

fn view(chart: &ChartInput, kind: NativeChartKind) -> Result<String, ExportError> {
    if !kind.three_d { return Ok(String::new()); }
    let view = chart.options.three_d.as_ref().and_then(|settings| settings.view.as_ref());
    let mut out = "<c:view3D>".to_owned();
    let x = view.and_then(|view| view.rot_x).unwrap_or(28.0);
    let mut y = view.and_then(|view| view.rot_y).unwrap_or(28.0);
    if kind.pie { y += chart.options.pie.as_ref().and_then(|pie| pie.start_angle).unwrap_or(-90.0) + 90.0; }
    out.push_str(&format!("<c:rotX val=\"{}\"/>", style::integer(x, -90.0, 90.0, "3D pitch")?));
    if let Some(height) = view.and_then(|view| view.height_percent) { out.push_str(&format!("<c:hPercent val=\"{}\"/>", style::integer(height, 1.0, 500.0, "3D height")?.max(5))); }
    out.push_str(&format!("<c:rotY val=\"{}\"/>", y.rem_euclid(360.0).round() as i64));
    if let Some(depth) = view.and_then(|view| view.depth_percent) { out.push_str(&format!("<c:depthPercent val=\"{}\"/>", style::integer(depth, 1.0, 500.0, "3D depth")?.max(20))); }
    out.push_str(&format!("<c:rAngAx val=\"{}\"/><c:perspective val=\"{}\"/></c:view3D>", u8::from(view.and_then(|view| view.right_angle_axes).unwrap_or(false)), style::integer(view.and_then(|view| view.perspective).unwrap_or(30.0), 0.0, 120.0, "3D perspective")?));
    Ok(out)
}

fn plot_start(kind: NativeChartKind, chart: &ChartInput) -> Result<String, ExportError> {
    let mut out = format!("<c:{}>", kind.plot);
    if kind.plot.starts_with("bar") { out.push_str(&format!("<c:barDir val=\"{}\"/>", if kind.horizontal { "bar" } else { "col" })); }
    if let Some(grouping) = kind.grouping {
        let grouping = if kind.plot == "bar3DChart" && grouping == "clustered" { chart.options.three_d.as_ref().and_then(|three_d| three_d.grouping.as_deref()).unwrap_or(grouping) } else { grouping };
        if !matches!(grouping, "standard" | "clustered" | "stacked" | "percentStacked") { return Err(ExportError::invalid("native chart grouping is invalid")); }
        out.push_str(&format!("<c:grouping val=\"{grouping}\"/>"));
    }
    if let Some(kind) = kind.of_pie_type { out.push_str(&format!("<c:ofPieType val=\"{kind}\"/>")); }
    if kind.plot == "scatterChart" { out.push_str("<c:scatterStyle val=\"marker\"/>"); }
    if kind.plot == "radarChart" { out.push_str(&format!("<c:radarStyle val=\"{}\"/>", if chart.options.radar.as_ref().is_some_and(|radar| radar.fill == Some(true)) { "filled" } else { "standard" })); }
    if kind.plot != "stockChart" { out.push_str(&format!("<c:varyColors val=\"{}\"/>", u8::from(kind.pie))); }
    Ok(out)
}

fn plot_end(kind: NativeChartKind, chart: &ChartInput, series_count: usize, x: u32, y: u32, z: u32) -> Result<String, ExportError> {
    let mut out = String::new();
    if kind.plot == "barChart" || kind.plot == "bar3DChart" {
        let bar = chart.options.bar.as_ref();
        out.push_str(&format!("<c:gapWidth val=\"{}\"/>", style::integer(bar.and_then(|bar| bar.gap_width).unwrap_or(150.0), 0.0, 500.0, "bar gap width")?));
        if kind.three_d { out.push_str(&format!("<c:gapDepth val=\"{}\"/>", style::integer(chart.options.three_d.as_ref().and_then(|settings| settings.gap_depth).unwrap_or(150.0), 0.0, 500.0, "3D gap depth")?)); }
        else { out.push_str(&format!("<c:overlap val=\"{}\"/>", style::integer(bar.and_then(|bar| bar.overlap).unwrap_or(if matches!(kind.grouping, Some("stacked" | "percentStacked")) { 100.0 } else { 0.0 }), -100.0, 100.0, "bar overlap")?)); }
    }
    if matches!(kind.plot, "line3DChart" | "area3DChart") { out.push_str(&format!("<c:gapDepth val=\"{}\"/>", style::integer(chart.options.three_d.as_ref().and_then(|settings| settings.gap_depth).unwrap_or(150.0), 0.0, 500.0, "3D gap depth")?)); }
    if matches!(kind.plot, "pieChart" | "doughnutChart") {
        let angle = chart.options.pie.as_ref().and_then(|pie| pie.start_angle).unwrap_or(-90.0);
        style::number(angle, -360.0, 360.0, "pie start angle")?;
        out.push_str(&format!("<c:firstSliceAng val=\"{}\"/>", (angle + 90.0).rem_euclid(360.0).round() as i64));
    }
    if kind.plot == "doughnutChart" { out.push_str(&format!("<c:holeSize val=\"{}\"/>", style::integer(chart.options.pie.as_ref().and_then(|pie| pie.doughnut_hole).unwrap_or(0.55) * 100.0, 0.0, 95.0, "doughnut hole")?.max(10))); }
    if kind.plot == "ofPieChart" {
        let secondary = chart.options.pie.as_ref().and_then(|pie| pie.secondary_plot.as_ref());
        out.push_str(&format!("<c:gapWidth val=\"{}\"/>", style::integer(secondary.and_then(|secondary| secondary.gap_width).unwrap_or(50.0), 0.0, 500.0, "secondary pie gap")?));
        if let Some(split) = secondary.and_then(|secondary| secondary.split.as_ref()) {
            let split_type = match split.kind.as_str() { "auto" => "auto", "position" => "pos", "value" => "val", "percentage" => "percent", "custom" => "cust", _ => return Err(ExportError::invalid("secondary pie split type is invalid")) };
            out.push_str(&format!("<c:splitType val=\"{split_type}\"/>"));
            if split.kind == "position" { out.push_str(&format!("<c:splitPos val=\"{}\"/>", split.count.unwrap_or(3))); }
            if matches!(split.kind.as_str(), "value" | "percentage") { out.push_str(&format!("<c:splitPos val=\"{}\"/>", style::number(split.less_than.unwrap_or(0.0), 0.0, if split.kind == "percentage" { 100.0 } else { f64::MAX }, "secondary pie threshold")?)); }
            if split.kind == "custom" {
                out.push_str("<c:custSplit>");
                for point in split.point_indexes.as_deref().unwrap_or(&[]) { out.push_str(&format!("<c:secondPiePt val=\"{point}\"/>")); }
                out.push_str("</c:custSplit>");
            }
        }
        out.push_str(&format!("<c:secondPieSize val=\"{}\"/><c:serLines/>", style::integer(secondary.and_then(|secondary| secondary.size).unwrap_or(65.0), 15.0, 100.0, "secondary pie size")?));
    }
    if kind.plot == "bubbleChart" {
        let bubble = chart.options.bubble.as_ref();
        let scale = style::integer(bubble.and_then(|bubble| bubble.scale).unwrap_or(1.0) * 100.0, 0.0, 1_000_000.0, "bubble scale")?.clamp(1, 300);
        let represents = bubble.and_then(|bubble| bubble.size_represents.as_deref()).unwrap_or("area");
        if !matches!(represents, "area" | "width") { return Err(ExportError::invalid("bubble size meaning is invalid")); }
        out.push_str(&format!("<c:bubbleScale val=\"{scale}\"/><c:showNegBubbles val=\"0\"/><c:sizeRepresents val=\"{}\"/>", if represents == "width" { "w" } else { "area" }));
    }
    if kind.plot == "stockChart" {
        out.push_str("<c:hiLowLines/>");
        if series_count == 4 {
            let candle = chart.options.candlestick.as_ref();
            let up = candle.and_then(|candle| candle.rising_color.as_deref()).unwrap_or("#ef4444");
            let down = candle.and_then(|candle| candle.falling_color.as_deref()).unwrap_or("#16a34a");
            let gap = candle.and_then(|candle| candle.candle_width).map(|width| (100.0 / width - 1.0) * 100.0).unwrap_or(150.0).clamp(0.0, 500.0);
            out.push_str(&format!("<c:upDownBars><c:gapWidth val=\"{}\"/><c:upBars>{}</c:upBars><c:downBars>{}</c:downBars></c:upDownBars>", gap.round() as i64,
                style::shape(if candle.is_some_and(|candle| candle.hollow == Some(true)) { Some("transparent") } else { Some(up) }, None, Some(&office_io_common::chart_options::Line { color: Some(up.into()), ..Default::default() }), Some(up))?,
                style::shape(Some(down), None, None, None)?));
        }
    }
    if !kind.pie {
        out.push_str(&format!("<c:axId val=\"{x}\"/><c:axId val=\"{y}\"/>"));
        if kind.three_d { out.push_str(&format!("<c:axId val=\"{z}\"/>")); }
    }
    out.push_str(&format!("</c:{}>", kind.plot)); Ok(out)
}

struct NativeXAxis {
    id: u32, cross: u32, kind: &'static str, horizontal: bool,
    secondary_y: bool, secondary_style: bool, dates: bool,
}
struct NativeYAxis { id: u32, cross: u32, horizontal: bool, secondary: bool, percentage: bool }
struct NativeDepthAxis { id: u32, cross: u32 }
struct NativePlotAxes { x: u32, y: u32, z: u32 }
struct NativeAxesPlan {
    plots: Vec<NativePlotAxes>, x: Vec<NativeXAxis>, y: Vec<NativeYAxis>, depth: Vec<NativeDepthAxis>,
    primary_kind: &'static str, horizontal: bool,
}

fn native_x_axis_kind(chart: &ChartInput, kind: NativeChartKind) -> &'static str {
    if matches!(kind.plot, "scatterChart" | "bubbleChart") { "valAx" }
    else if dates::enabled(chart, kind) && !kind.three_d && chart.pivot_table_id.is_none() { "dateAx" }
    else { "catAx" }
}

/// Category, date and XY plots cannot reference the same native X axis.
/// Distinct plot orientations also own distinct Y axes. The first primary and
/// secondary Y identifiers retain their existing contract; extra axes are
/// allocated within this chart's reserved namespace.
fn native_axes_plan(chart: &ChartInput, groups: &[(NativeChartKind, bool, Vec<usize>)], base: u32) -> Result<NativeAxesPlan, ExportError> {
    let first = groups.iter().find(|group| !group.0.pie).map(|group| group.0);
    let primary_kind = first.map_or("catAx", |kind| native_x_axis_kind(chart, kind));
    let horizontal = first.is_some_and(|kind| kind.horizontal);
    let mut plan = NativeAxesPlan { plots: Vec::new(), x: Vec::new(), y: Vec::new(), depth: Vec::new(), primary_kind, horizontal };
    let mut next = 5u32;
    let mut allocate = || -> Result<u32, ExportError> {
        if next >= 32 { return Err(ExportError::invalid("native chart axis graph exceeds its budget")); }
        let id = base.checked_add(next).ok_or_else(|| ExportError::invalid("too many chart axes"))?;
        next += 1; Ok(id)
    };
    for (kind, secondary, _) in groups {
        if kind.pie { plan.plots.push(NativePlotAxes { x: 0, y: 0, z: 0 }); continue; }
        let x_kind = native_x_axis_kind(chart, *kind);
        let y_index = if let Some(index) = plan.y.iter().position(|axis| axis.secondary == *secondary && axis.horizontal == kind.horizontal) { index }
        else {
            let id = if kind.horizontal == horizontal { base + if *secondary { 3 } else { 1 } } else { allocate()? };
            plan.y.push(NativeYAxis { id, cross: 0, horizontal: kind.horizontal, secondary: *secondary, percentage: true });
            plan.y.len() - 1
        };
        let y_id = plan.y[y_index].id;
        plan.y[y_index].percentage &= kind.grouping == Some("percentStacked");
        let x_index = if let Some(index) = plan.x.iter().position(|axis| axis.kind == x_kind && axis.horizontal == kind.horizontal && axis.secondary_y == *secondary) { index }
        else {
            let id = if x_kind == primary_kind && kind.horizontal == horizontal { base + if *secondary { 2 } else { 0 } } else { allocate()? };
            plan.x.push(NativeXAxis { id, cross: y_id, kind: x_kind, horizontal: kind.horizontal, secondary_y: *secondary,
                secondary_style: *secondary || x_kind != primary_kind || kind.horizontal != horizontal, dates: dates::enabled(chart, *kind) });
            plan.x.len() - 1
        };
        let x_id = plan.x[x_index].id;
        if plan.y[y_index].cross == 0 { plan.y[y_index].cross = x_id; }
        let z_id = if kind.three_d {
            if let Some(axis) = plan.depth.iter().find(|axis| axis.cross == x_id) { axis.id }
            else {
                let id = if plan.depth.is_empty() { base + 4 } else { allocate()? };
                plan.depth.push(NativeDepthAxis { id, cross: x_id }); id
            }
        } else { 0 };
        plan.plots.push(NativePlotAxes { x: x_id, y: y_id, z: z_id });
    }
    Ok(plan)
}

pub(super) fn chart_xml(workbook: &WorkbookInput, chart: &ChartInput, chart_index: usize, pivot_table_name: Option<&str>) -> Result<String, ExportError> {
    if let Some(replayed)=native_merge::replay(workbook,chart)?{return Ok(replayed);}
    let generated=generated_chart_xml(workbook,chart,chart_index,pivot_table_name)?;
    native_merge::merge_xml(workbook,chart,chart_index,pivot_table_name,generated)
}
pub(super) fn generated_chart_xml(workbook: &WorkbookInput, chart: &ChartInput, chart_index: usize, pivot_table_name: Option<&str>) -> Result<String, ExportError> {
    if chart.pivot_table_id.is_some() && pivot_table_name.is_none() { return Err(ExportError::unsupported(format!("XLSX pivot chart {} requires pivot chart parts", chart.id))); }
    if chart.options.mapping.as_ref().and_then(|mapping| mapping.bubble.as_ref()).is_some_and(|mapping| mapping.series_index.is_some()) && chart.native_bindings.is_none() {
        return Err(ExportError::invalid("grouped bubble chart formula bindings were not prepared"));
    }
    let context = context(workbook, chart)?;
    let specs = specifications(&context, chart)?;
    let first_kind = specs.first().map(|spec| spec.kind).or_else(|| native_chart_kind(if chart.chart_type == "combination" { "column" } else { &chart.chart_type }))
        .ok_or_else(|| ExportError::unsupported("native chart type is not supported"))?;
    let date_mode = dates::enabled(chart, first_kind);
    if date_mode { dates::validate_axis(chart, workbook.date1904)?; }
    if chart.options.trendlines.len() + chart.options.error_bars.len() > MAX_STATISTICS { return Err(ExportError::invalid("chart statistics configuration exceeds its export budget")); }
    for field in chart.options.trendlines.iter().map(|trend| trend.series_index).chain(chart.options.error_bars.iter().map(|error| error.series_index)) { context.coordinates(chart, field, None)?; }
    if chart.options.mapping.as_ref().and_then(|mapping| mapping.category_indexes.as_ref()).is_some_and(|fields| fields.as_slice() != [chart.category_field])
        && !matches!(first_kind.plot, "scatterChart" | "bubbleChart" | "stockChart") && !specs.is_empty()
        && chart.native_bindings.as_ref().and_then(|bindings| bindings.category.as_ref()).is_none() { return Err(ExportError::invalid("multi-field chart category formula bindings were not prepared")); }
    let axis_base = u32::try_from(chart_index).ok().and_then(|index| index.checked_mul(32)).and_then(|index| index.checked_add(1_000_002)).filter(|index| *index <= u32::MAX - 31).ok_or_else(|| ExportError::invalid("too many charts"))?;
    let mut out = format!("{}<c:chartSpace xmlns:c=\"{}\" xmlns:a=\"{}\"><c:date1904 val=\"{}\"/>", xml::DECL, chart_xml::CHART_NS, chart_xml::DRAWING_NS, u8::from(workbook.date1904));
    if let Some(name) = pivot_table_name { out.push_str(&format!("<c:pivotSource><c:name>{}</c:name><c:fmtId val=\"0\"/></c:pivotSource>", xml::escape(name))); }
    out.push_str("<c:chart>");
    out.push_str(&style::title(chart.title.as_deref(), chart.subtitle.as_deref(), chart.options.title_style.as_ref(), chart.options.subtitle_style.as_ref())?);
    out.push_str("<c:autoTitleDeleted val=\"0\"/>");
    out.push_str(&view(chart, specs.iter().find(|spec| spec.kind.three_d).map_or(first_kind, |spec| spec.kind))?);
    out.push_str("<c:plotArea>");
    out.push_str(&paint::plot_layout(chart.options.plot_area.as_ref())?);
    let mut groups: Vec<(NativeChartKind, bool, Vec<usize>)> = Vec::new();
    for (index, spec) in specs.iter().enumerate() {
        if let Some(group) = groups.iter_mut().find(|group| group.0 == spec.kind && group.1 == spec.secondary) { group.2.push(index); }
        else { groups.push((spec.kind, spec.secondary, vec![index])); }
    }
    // Native plots permit zero series. Keep a real empty chart when its source
    // roles or all samples are hidden, while the manifest retains the binding.
    if groups.is_empty() { groups.push((first_kind, false, Vec::new())); }
    let axes = native_axes_plan(chart, &groups, axis_base)?;
    for ((kind, _, indexes), axis) in groups.iter().zip(&axes.plots) {
        out.push_str(&plot_start(*kind, chart)?);
        for index in indexes {
            append_series(&mut out, &context, chart, &specs[*index], *index)?;
        }
        out.push_str(&plot_end(*kind, chart, indexes.len(), axis.x, axis.y, axis.z)?);
    }
    for axis in &axes.x {
        let mut options = if axis.secondary_style { chart.options.right_x_axis.clone().unwrap_or_default() } else { chart.x_axis.clone().unwrap_or_default() };
        if axis.dates && options.format.is_none() { options.format = Some("yyyy-mm-dd".into()); }
        let visible_secondary = axis.secondary_style && (chart.options.right_x_axis.is_some() || axis.kind == "valAx"
            || axis.kind != axes.primary_kind || axis.horizontal != axes.horizontal);
        let position = if axis.horizontal { if visible_secondary { "r" } else { "l" } } else if visible_secondary { "t" } else { "b" };
        out.push_str(&style::axis(Some(&options), axis.id, axis.cross, position, axis.kind, false, axis.secondary_style)?);
    }
    for axis in &axes.y {
        let position = if axis.horizontal { if axis.secondary { "t" } else { "b" } } else if axis.secondary { "r" } else { "l" };
        out.push_str(&style::axis(if axis.secondary { chart.options.right_y_axis.as_ref() } else { chart.y_axis.as_ref() },
            axis.id, axis.cross, position, "valAx", axis.percentage, axis.secondary)?);
    }
    let depth = chart.options.depth_axis.as_ref().map(|depth| depth.to_axis());
    for axis in &axes.depth {
        out.push_str(&style::axis(depth.as_ref(), axis.id, axis.cross, "b", "serAx", false, false)?);
    }
    out.push_str("</c:plotArea>");
    if !specs.is_empty() && chart.legend.as_ref().is_none_or(|legend| legend.visible) {
        let position = match chart.legend.as_ref().map(|legend| legend.position.as_str()).unwrap_or("bottom") { "top" => "t", "right" => "r", "bottom" => "b", "left" => "l", _ => return Err(ExportError::invalid("chart legend position is invalid")) };
        out.push_str(&format!("<c:legend><c:legendPos val=\"{position}\"/><c:layout/><c:overlay val=\"0\"/>{}</c:legend>", style::text_properties(chart.legend.as_ref().and_then(|legend| legend.font.as_ref()), None)?));
    }
    let blanks = match chart.options.invalid_value_strategy.as_deref().unwrap_or("break") { "zero" => "zero", "break" => "gap", "link" => "span", _ => return Err(ExportError::invalid("chart invalid-value strategy is invalid")) };
    // Helpers already exclude the authored source's current hidden data.
    // They reside on a hidden worksheet, so Office must read their data.
    let native_visible_only = chart.office_owned_pivot.is_none()
        && chart.office_pivot_projection.is_none()
        && chart
            .native_bindings
            .as_ref()
            .is_none_or(|bindings| bindings.helper.is_none())
        && chart.options.plot_visible_only.unwrap_or(true);
    out.push_str(&format!("<c:plotVisOnly val=\"{}\"/><c:dispBlanksAs val=\"{blanks}\"/></c:chart>", u8::from(native_visible_only)));
    let appearance = chart.options.appearance.as_ref();
    out.push_str(&style::shape(appearance.and_then(|appearance| appearance.background.as_deref()), None, appearance.and_then(|appearance| appearance.border.as_ref()), None)?);
    out.push_str(&style::text_properties(appearance.and_then(|appearance| appearance.font.as_ref()), None)?);
    let closing = "</c:chartSpace>";
    append_chart_xml(&mut out, closing)?;
    let signature = chart_xml::signature(&chart_xml::parse_with_reserved_nodes(&out, 3).map_err(ExportError::invalid)?);
    out.truncate(out.len() - closing.len());
    let (first_row, first_col, last_row, last_col) = context.bounds;
    let mut helpers = chart.native_bindings.as_ref().and_then(|bindings| bindings.helper.as_ref())
        .map(|helper| vec![serde_json::json!({"name":helper.sheet_name,"key":helper.key})]).unwrap_or_default();
    if let Some(helper) = &chart.office_pivot_projection {
        helpers.push(serde_json::json!({"name":helper.helper_sheet_name,"key":helper.key}));
    }
    let author_value_fields = chart
        .office_owned_pivot
        .as_ref()
        .or(chart.office_pivot_projection.as_ref())
        .and_then(|owner| owner.author_value_fields.as_deref())
        .unwrap_or(&chart.value_fields);
    let source = serde_json::json!({"version":1,"nativeSignature":signature,"authored":{
        "id":chart.id,"name":chart.name,"description":chart.description,"visible":chart.visible,"selectable":chart.selectable,"drawingGeometry":chart.drawing_geometry,"type":chart.chart_type,"source":{"sheetName":context.sheet_name,"orientation":chart.source.orientation,"range":{"startRow":first_row,"startCol":first_col,"endRow":last_row,"endCol":last_col}},
        "categoryField":chart.category_field,"valueFields":author_value_fields,"seriesToCategory":chart.series_to_category,"options":chart.options,
        "title":chart.title,"subtitle":chart.subtitle,"palette":chart.palette,"xAxis":chart.x_axis,"yAxis":chart.y_axis,
        "legend":chart.legend.as_ref().map(|legend| serde_json::json!({"visible":legend.visible,"position":legend.position,"font":legend.font})),
        "ownedPivot":chart.office_owned_pivot.as_ref().map(|owner| serde_json::json!({
            "helperSheetName": owner.helper_sheet_name, "key": owner.key, "report": chart.owned_pivot
        })),
        "helperSheets":helpers
    }});
    append_chart_xml(&mut out, &format!("<c:extLst><c:ext uri=\"{}\"><ov:source xmlns:ov=\"{}\">", office_io_common::chart_options::SOURCE_EXTENSION_URI, office_io_common::chart_options::SOURCE_EXTENSION_NS))?;
    append_chart_escaped(&mut out, &source.to_string())?;
    append_chart_xml(&mut out, "</ov:source></c:ext></c:extLst></c:chartSpace>")?;
    Ok(out)
}

fn append_chart_xml(out: &mut String, fragment: &str) -> Result<(), ExportError> {
    if out.len().checked_add(fragment.len()).is_none_or(|bytes| bytes > chart_xml::MAX_XML_BYTES) {
        return Err(ExportError::invalid("CHART_XML_RESOURCE_LIMIT: native chart part exceeds 16 MiB"));
    }
    out.try_reserve(fragment.len()).map_err(|_| ExportError::invalid("CHART_XML_RESOURCE_LIMIT: chart XML allocation failed"))?;
    out.push_str(fragment);
    Ok(())
}

fn bound_vector<'a>(context: &Context<'_>, chart: &'a ChartInput, spec: &SeriesSpec, field: usize, as_zero: bool) -> Result<(Cow<'a, str>, Cow<'a, [Option<f64>]>), ExportError> {
    if let Some(group_index) = spec.group_index {
        let vector = chart.native_bindings.as_ref().and_then(|bindings| bindings.groups.get(group_index)).and_then(|group| group.vectors.get(&(field, as_zero)))
            .ok_or_else(|| ExportError::invalid("native bubble group is missing its formula vector"))?;
        return Ok((Cow::Borrowed(vector.formula.as_str()), Cow::Borrowed(vector.values.as_slice())));
    }
    if let Some(vector) = chart.native_bindings.as_ref().and_then(|bindings| bindings.vectors.get(&(field, as_zero))) {
        return Ok((Cow::Borrowed(vector.formula.as_str()), Cow::Borrowed(vector.values.as_slice())));
    }
    let (formula, mut values) = context.numeric_vector(chart, field)?;
    if as_zero { for value in &mut values { if value.is_none() { *value = Some(0.0); } } }
    Ok((Cow::Owned(formula), Cow::Owned(values)))
}

fn bound_date_vector<'a>(chart: &'a ChartInput, spec: &SeriesSpec, field: usize) -> Result<(Cow<'a, str>, Cow<'a, [Option<f64>]>), ExportError> {
    let binding = chart.native_bindings.as_ref().ok_or_else(|| ExportError::invalid("date X formula bindings were not prepared"))?;
    let vector = if let Some(group) = spec.group_index {
        binding.groups.get(group).and_then(|group| group.date_vectors.get(&field))
    } else { binding.date_vectors.get(&field) }.ok_or_else(|| ExportError::invalid("date X formula binding is missing"))?;
    Ok((Cow::Borrowed(vector.formula.as_str()), Cow::Borrowed(vector.values.as_slice())))
}

#[cfg(test)]
#[path = "xlsx_chart_buffer_tests.rs"]
mod buffer_tests;
