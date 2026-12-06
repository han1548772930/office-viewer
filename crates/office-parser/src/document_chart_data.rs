//! Native chart data is projected from its real embedded workbook or caches.
//! Every series keeps its own field identity, including repeated Y references.
use crate::model::ChartPayload;
use office_io_common::sheet_table_source;
use office_io_common::{
    chart_kind::NATIVE_CHART_PLOTS,
    chart_options as config,
    chart_xml::{self, Node},
};
use serde_json::{Value, json};
#[path = "native_chart_data_bindings.rs"]
mod bindings;
#[path = "document_chart_refresh_references.rs"]
mod refresh_references;

pub(crate) use refresh_references::reference_plan;

const MAX_ROWS: usize = 250_000;
const MAX_FIELDS: usize = 1_000;
const MAX_CELLS: usize = 2_000_000;
fn invalid(detail: &str) -> String {
    format!("DOCUMENT_CHART_DATA_INVALID: {detail}")
}
fn child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    node.children
        .iter()
        .find(|node| node.name == name && node.namespace.as_deref() == Some(chart_xml::CHART_NS))
}
fn children<'a>(node: &'a Node, name: &'a str) -> impl Iterator<Item = &'a Node> {
    node.children.iter().filter(move |node| {
        node.name == name && node.namespace.as_deref() == Some(chart_xml::CHART_NS)
    })
}
fn scalar(cell: &rxls::Cell) -> Value {
    match cell {
        rxls::Cell::Text(value) | rxls::Cell::Error(value) => json!(value),
        rxls::Cell::Number(value) | rxls::Cell::Date(value) => json!(value),
        rxls::Cell::Bool(value) => json!(value),
        rxls::Cell::Formula { cached, .. } => scalar(cached),
    }
}

fn reference(node: &Node) -> Option<&str> {
    node.descendants("f")
        .into_iter()
        .find(|node| node.namespace.as_deref() == Some(chart_xml::CHART_NS))
        .map(|node| node.text.trim())
        .filter(|value| !value.is_empty())
}
fn sheet_name(value: &str) -> Option<String> {
    let sheet = value
        .strip_prefix('\'')
        .and_then(|value| value.strip_suffix('\''))
        .unwrap_or(value)
        .replace("''", "'");
    // Book-qualified links stay bound to the native cache. Stripping the book
    // qualifier could bind an unrelated sheet in the embedded workbook.
    (!sheet.is_empty() && !sheet.contains(['[', ']', ':'])).then_some(sheet)
}

fn same_name(left: &str, right: &str) -> bool {
    left.eq_ignore_ascii_case(right)
        || !left.is_ascii() && !right.is_ascii() && left.to_lowercase() == right.to_lowercase()
}

fn workbook_range<'a>(
    node: &Node,
    workbook: &'a rxls::Workbook,
) -> Option<(&'a rxls::Sheet, u32, u16, u32, u16)> {
    let mut value = reference(node)?;
    let mut scope = None::<String>;
    // Static workbook names may alias other names. Formula-valued and external
    // names keep the Office cache, including cyclic or ambiguous definitions.
    for _ in 0..32 {
        let value_ref = value.strip_prefix('=').unwrap_or(value);
        let (owner, target) = match value_ref.rsplit_once('!') {
            Some((owner, target)) => (Some(sheet_name(owner)?), target),
            None => (scope.clone(), value_ref),
        };
        if let Some([first_row, first_col, last_row, last_col]) = sheet_table_source::range(target)
        {
            let owner = owner?;
            let mut sheets = workbook
                .sheets
                .iter()
                .filter(|sheet| same_name(&sheet.name, &owner));
            let sheet = sheets.next()?;
            if sheets.next().is_some()
                || u64::from(last_row - first_row + 1) * u64::from(last_col - first_col + 1)
                    > MAX_CELLS as u64
            {
                return None;
            }
            return Some((
                sheet,
                first_row,
                first_col as u16,
                last_row,
                last_col as u16,
            ));
        }
        if target.is_empty()
            || !target
                .chars()
                .all(|c| c.is_alphanumeric() || matches!(c, '.' | '_' | '\\'))
        {
            return None;
        }
        if let Some(owner) = owner.as_deref() {
            let mut names = workbook
                .local_defined_names
                .iter()
                .filter(|entry| same_name(&entry.sheet, owner) && same_name(&entry.name, target));
            if let Some(entry) = names.next() {
                if names.next().is_some() {
                    return None;
                }
                value = &entry.refers_to;
                scope = Some(entry.sheet.clone());
                continue;
            }
            // An explicit sheet qualifier names a sheet-scoped definition.
            if scope.is_none() {
                return None;
            }
        }
        let mut names = workbook
            .defined_names
            .iter()
            .filter(|(name, _)| same_name(name, target));
        let (_, next) = names.next()?;
        if names.next().is_some() {
            return None;
        }
        value = next;
        scope = None;
    }
    None
}

fn points(
    node: &Node,
    inherited_count: Option<usize>,
    numeric: bool,
) -> Result<Vec<Value>, String> {
    let declared = child(node, "ptCount")
        .map(|node| {
            node.attribute_ns("", "val")
                .ok_or_else(|| invalid("cache point count is missing"))?
                .parse::<usize>()
                .map_err(|_| invalid("cache point count is invalid"))
        })
        .transpose()?
        .or(inherited_count);
    let mut indexed = Vec::new();
    let mut inferred = 0usize;
    for point in children(node, "pt") {
        let index = point
            .attribute_ns("", "idx")
            .ok_or_else(|| invalid("cache point identity is missing"))?
            .parse::<usize>()
            .map_err(|_| invalid("cache point identity is invalid"))?;
        inferred = inferred.max(
            index
                .checked_add(1)
                .ok_or_else(|| invalid("cache point identity overflow"))?,
        );
        indexed.push((index, point));
    }
    let count = declared.unwrap_or(inferred);
    if count > MAX_ROWS || inferred > count {
        return Err(invalid(
            "native cache exceeds its point budget or declared count",
        ));
    }
    let mut result = vec![Value::Null; count];
    let mut present = std::collections::BTreeSet::new();
    for (index, point) in indexed {
        if !present.insert(index) {
            return Err(invalid("duplicate native cache point identity"));
        }
        let value = child(point, "v")
            .map(|node| node.text.as_str())
            .unwrap_or("");
        if value.encode_utf16().count() > 32_768 {
            return Err(invalid("native cache text exceeds the field budget"));
        }
        result[index] = if numeric {
            value
                .parse::<f64>()
                .ok()
                .filter(|number| number.is_finite())
                .map(Value::from)
                .unwrap_or_else(|| json!(value))
        } else {
            json!(value)
        };
    }
    Ok(result)
}

fn body(node: &Node) -> &Node {
    node.children
        .iter()
        .find(|node| {
            node.namespace.as_deref() == Some(chart_xml::CHART_NS)
                && matches!(
                    node.name.as_str(),
                    "numRef" | "strRef" | "numLit" | "strLit" | "multiLvlStrRef"
                )
        })
        .unwrap_or(node)
}
fn vector(node: Option<&Node>, workbook: Option<&rxls::Workbook>) -> Result<Vec<Value>, String> {
    let Some(node) = node else {
        return Ok(Vec::new());
    };
    if let Some((sheet, first_row, first_col, last_row, last_col)) =
        workbook.and_then(|book| workbook_range(node, book))
    {
        if first_row == last_row || first_col == last_col {
            let count = u64::from(last_row - first_row + 1) * u64::from(last_col - first_col + 1);
            if count > MAX_ROWS as u64 {
                return Err(invalid("series vector exceeds the point budget"));
            }
            return Ok((first_row..=last_row)
                .flat_map(|row| {
                    (first_col..=last_col).map(move |column| {
                        sheet.cell(row, column).map(scalar).unwrap_or(Value::Null)
                    })
                })
                .collect());
        }
    }
    if let Some(value) = child(node, "v") {
        return Ok(vec![json!(value.text)]);
    }
    let source = body(node);
    let numeric = matches!(source.name.as_str(), "numRef" | "numLit");
    let cache = child(source, if numeric { "numCache" } else { "strCache" }).unwrap_or(source);
    points(cache, None, numeric)
}

fn category_columns(
    node: &Node,
    values: Option<&Node>,
    workbook: &rxls::Workbook,
    point_count: usize,
) -> Option<(bool, usize)> {
    let (_, first_row, first_col, last_row, last_col) = workbook_range(node, workbook)?;
    let rows = (last_row - first_row + 1) as usize;
    let columns = usize::from(last_col - first_col + 1);
    let vertical = rows == point_count && columns <= MAX_FIELDS;
    let horizontal = columns == point_count && rows <= MAX_FIELDS;
    let values_are_horizontal = values
        .and_then(|values| workbook_range(values, workbook))
        .is_some_and(|(_, first_row, first_col, last_row, last_col)| {
            first_row == last_row && first_col != last_col
        });
    if horizontal && (!vertical || values_are_horizontal) {
        Some((false, rows))
    } else if vertical {
        Some((true, columns))
    } else {
        None
    }
}

fn categories(
    node: Option<&Node>,
    values: Option<&Node>,
    workbook: Option<&rxls::Workbook>,
    point_count: usize,
) -> Result<Vec<Vec<Value>>, String> {
    let Some(node) = node else {
        return Ok(vec![Vec::new()]);
    };
    let source = body(node);
    if source.name != "multiLvlStrRef" {
        return Ok(vec![vector(Some(node), workbook)?]);
    }
    if let Some(book) = workbook
        && let Some((sheet, first_row, first_col, last_row, last_col)) = workbook_range(node, book)
        && let Some((vertical, _)) = category_columns(node, values, book, point_count)
    {
        if vertical {
            return Ok((first_col..=last_col)
                .map(|column| {
                    (first_row..=last_row)
                        .map(|row| sheet.cell(row, column).map(scalar).unwrap_or(Value::Null))
                        .collect()
                })
                .collect());
        }
        return Ok((first_row..=last_row)
            .map(|row| {
                (first_col..=last_col)
                    .map(|column| sheet.cell(row, column).map(scalar).unwrap_or(Value::Null))
                    .collect()
            })
            .collect());
    }
    let cache = child(source, "multiLvlStrCache")
        .ok_or_else(|| invalid("multi-level categories have no current source or native cache"))?;
    let count = child(cache, "ptCount")
        .and_then(|node| node.attribute_ns("", "val"))
        .map(|value| {
            value
                .parse::<usize>()
                .map_err(|_| invalid("multi-level point count is invalid"))
        })
        .transpose()?
        .unwrap_or(point_count);
    let levels = children(cache, "lvl").collect::<Vec<_>>();
    if levels.is_empty() || levels.len() > MAX_FIELDS {
        return Err(invalid("multi-level category field budget"));
    }
    let mut projected = Vec::new();
    // Native cache levels are leaf first. Parent entries apply until the next
    // explicitly stored parent; missing leaf values retain their gap.
    for (index, level) in levels.iter().enumerate() {
        let mut values = points(level, Some(count), false)?;
        if index > 0 {
            let mut parent = Value::Null;
            for value in &mut values {
                if value.is_null() {
                    *value = parent.clone();
                } else {
                    parent = value.clone();
                }
            }
        }
        projected.push(values);
    }
    projected.reverse();
    Ok(projected)
}

fn native_series(root: &Node) -> Result<Vec<&Node>, String> {
    let area = child(root, "chart")
        .and_then(|chart| child(chart, "plotArea"))
        .ok_or_else(|| invalid("chart plot area is missing"))?;
    let mut series = area
        .children
        .iter()
        .filter(|plot| {
            plot.namespace.as_deref() == Some(chart_xml::CHART_NS)
                && NATIVE_CHART_PLOTS.contains(&plot.name.as_str())
        })
        .flat_map(|plot| children(plot, "ser"))
        .enumerate()
        .collect::<Vec<_>>();
    series.sort_by(|(left_index, left), (right_index, right)| {
        let order = |node: &Node, fallback: usize| {
            child(node, "order")
                .and_then(|node| node.attribute_ns("", "val"))
                .and_then(|value| value.parse::<usize>().ok())
                .unwrap_or(fallback)
        };
        order(left, *left_index).cmp(&order(right, *right_index))
    });
    if series.len() > MAX_FIELDS {
        return Err(invalid("native chart exceeds the series budget"));
    }
    Ok(series.into_iter().map(|(_, series)| series).collect())
}

pub(crate) struct Projection {
    pub fields: Vec<String>,
    pub records: Vec<Vec<Value>>,
    pub category_field: usize,
    pub value_fields: Vec<usize>,
    pub series_to_category: Value,
    pub options: config::Options,
    pub diagnostics: Vec<String>,
}
fn append(
    fields: &mut Vec<String>,
    columns: &mut Vec<Vec<Value>>,
    name: String,
    values: Vec<Value>,
) -> Result<usize, String> {
    if fields.len() >= MAX_FIELDS {
        return Err(invalid("native chart exceeds the field budget"));
    }
    if name.encode_utf16().count() > 32_768
        || values.iter().any(|value| {
            value
                .as_str()
                .is_some_and(|text| text.encode_utf16().count() > 32_768)
                || value.is_array()
                || value.is_object()
                || value.as_f64().is_some_and(|number| !number.is_finite())
        })
    {
        return Err(invalid(
            "native chart text or scalar is outside the typed document contract",
        ));
    }
    let rows = columns
        .iter()
        .map(Vec::len)
        .max()
        .unwrap_or(0)
        .max(values.len());
    if rows > MAX_ROWS || rows.saturating_mul(fields.len() + 1) > MAX_CELLS {
        return Err(invalid(
            "native chart exceeds the typed document data budget",
        ));
    }
    fields.push(name);
    columns.push(values);
    Ok(fields.len() - 1)
}

fn series_name(
    series: &Node,
    workbook: Option<&rxls::Workbook>,
    index: usize,
) -> Result<String, String> {
    Ok(vector(child(series, "tx"), workbook)?
        .first()
        .map(|value| match value {
            Value::String(text) => text.clone(),
            Value::Null => String::new(),
            _ => value.to_string(),
        })
        .unwrap_or_else(|| format!("Series {}", index + 1)))
}

fn bubble(
    workbook: Option<&rxls::Workbook>,
    payload: &ChartPayload,
    series: &[&Node],
) -> Result<Projection, String> {
    let mut options = payload.options.clone().unwrap_or_default();
    let mut records: Vec<Vec<Value>> = Vec::new();
    let mut fields = vec!["X".into(), "Y".into(), "Size".into(), "Series".into()];
    for (index, series) in series.iter().enumerate() {
        let x = vector(child(series, "xVal"), workbook)?;
        let y = vector(child(series, "yVal"), workbook)?;
        let sizes = vector(child(series, "bubbleSize"), workbook)?;
        let count = x.len().max(y.len()).max(sizes.len());
        let group = format!("native-series-{}", index + 1);
        let name_field = fields.len();
        fields.push(series_name(series, workbook, index)?);
        let mut style = payload
            .series
            .get(index)
            .and_then(|series| series.options.clone())
            .unwrap_or_default();
        style.name = None;
        style.name_field = Some(name_field);
        options.named_series.push(config::NamedSeries {
            name: group.clone(),
            style,
        });
        let mut extra = Vec::<(usize, Vec<Value>)>::new();
        if let Some(native) = payload.series.get(index) {
            for trend in &native.trendlines {
                let mut trend = trend.clone();
                trend.series_index = 1;
                trend.series_name = Some(group.clone());
                options.trendlines.push(trend);
            }
            for (error_index, error) in native.error_bars.iter().enumerate() {
                let mut error = error.options.clone();
                error.series_index = 1;
                error.series_name = Some(group.clone());
                if error.value_type == "cust" {
                    let source = children(series, "errBars")
                        .nth(error_index)
                        .ok_or_else(|| invalid("grouped custom error source is missing"))?;
                    for (tag, target) in [
                        ("plus", &mut error.plus_index),
                        ("minus", &mut error.minus_index),
                    ] {
                        let field = fields.len();
                        fields.push(format!("Error {tag} {}.{}", index + 1, error_index + 1));
                        *target = Some(field);
                        extra.push((field, vector(child(source, tag), workbook)?));
                    }
                }
                options.error_bars.push(error);
            }
        }
        if fields.len() > MAX_FIELDS
            || records.len().saturating_add(count) > MAX_ROWS
            || records
                .len()
                .saturating_add(count)
                .saturating_mul(fields.len())
                > MAX_CELLS
        {
            return Err(invalid(
                "native bubble data exceeds the typed document budget",
            ));
        }
        for record in &mut records {
            record.resize(fields.len(), Value::Null);
        }
        for row in 0..count {
            let mut record = vec![Value::Null; fields.len()];
            record[0] = x.get(row).cloned().unwrap_or(Value::Null);
            record[1] = y.get(row).cloned().unwrap_or(Value::Null);
            record[2] = sizes.get(row).cloned().unwrap_or_else(|| {
                if child(series, "bubbleSize").is_none() {
                    json!(1)
                } else {
                    Value::Null
                }
            });
            record[3] = json!(group);
            for (field, values) in &extra {
                record[*field] = values.get(row).cloned().unwrap_or(Value::Null);
            }
            records.push(record);
        }
    }
    options.mapping = Some(config::Mapping {
        use_date_axis: options
            .mapping
            .as_ref()
            .and_then(|mapping| mapping.use_date_axis),
        bubble: Some(config::BubbleMapping {
            x_index: 0,
            y_index: 1,
            size_index: Some(2),
            series_index: Some(3),
            label_index: None,
        }),
        ..Default::default()
    });
    Ok(Projection {
        fields,
        records,
        category_field: 0,
        value_fields: vec![1],
        series_to_category: json!({}),
        options,
        diagnostics: Vec::new(),
    })
}

pub(crate) fn project(
    root: &Node,
    workbook: Option<&rxls::Workbook>,
    payload: &ChartPayload,
) -> Result<Projection, String> {
    let series = native_series(root)?;
    if series.is_empty() {
        let mut options = payload.options.clone().unwrap_or_default();
        let fields = if payload.kind == "candlestick" {
            options
                .mapping
                .get_or_insert_with(Default::default)
                .candlestick = Some(config::CandlestickMapping {
                high_index: 1,
                low_index: 2,
                close_index: 3,
                ..Default::default()
            });
            vec![
                "Category".into(),
                "High".into(),
                "Low".into(),
                "Close".into(),
            ]
        } else if payload.kind == "bubble" {
            options.mapping.get_or_insert_with(Default::default).bubble =
                Some(config::BubbleMapping {
                    x_index: 0,
                    y_index: 1,
                    size_index: Some(2),
                    ..Default::default()
                });
            vec!["X".into(), "Y".into(), "Size".into()]
        } else {
            vec!["Category".into(), "Value".into()]
        };
        let value_fields = if payload.kind == "bubble" {
            vec![1]
        } else {
            (1..fields.len()).collect()
        };
        return Ok(Projection {
            value_fields,
            fields,
            records: Vec::new(),
            category_field: 0,
            series_to_category: json!({}),
            options,
            diagnostics: Vec::new(),
        });
    }
    if payload.kind == "bubble" && series.len() > 1 {
        return bubble(workbook, payload, &series);
    }
    let mut fields = Vec::new();
    let mut columns = Vec::new();
    let mut values = Vec::new();
    let mut category_map = serde_json::Map::new();
    let mut options = payload.options.clone().unwrap_or_default();
    let mut category_field = 0;
    let mut first_categories = Vec::new();
    for (index, series) in series.iter().enumerate() {
        let values_node = child(series, "yVal").or_else(|| child(series, "val"));
        let vector_values = vector(values_node, workbook)?;
        let category_source = child(series, "xVal").or_else(|| child(series, "cat"));
        let mut source_categories =
            categories(category_source, values_node, workbook, vector_values.len())?;
        if category_source.is_none() {
            for column in &mut source_categories {
                *column = (0..vector_values.len()).map(|row| json!(row + 1)).collect();
            }
        }
        let mut categories = Vec::new();
        for (level, column) in source_categories.into_iter().enumerate() {
            categories.push(append(
                &mut fields,
                &mut columns,
                if index == 0 && level == 0 {
                    "Category".into()
                } else {
                    format!("Category {}.{}", index + 1, level + 1)
                },
                column,
            )?);
        }
        if index == 0 {
            category_field = *categories
                .first()
                .ok_or_else(|| invalid("first native series has no category owner"))?;
            first_categories = categories.clone();
        }
        let name = series_name(series, workbook, index)?;
        let field = append(&mut fields, &mut columns, name, vector_values)?;
        values.push(field);
        category_map.insert(field.to_string(), json!(categories));
        if let Some(native) = payload.series.get(index) {
            if let Some(style) = &native.options {
                let mut style = style.clone();
                style.name = None;
                options.series.insert(field, style);
            }
            for trend in &native.trendlines {
                let mut trend = trend.clone();
                trend.series_index = field;
                options.trendlines.push(trend);
            }
            for (error_index, error) in native.error_bars.iter().enumerate() {
                let mut style = error.options.clone();
                style.series_index = field;
                if style.value_type == "cust" {
                    let native_error = children(series, "errBars")
                        .nth(error_index)
                        .ok_or_else(|| invalid("custom error source is missing"))?;
                    style.plus_index = Some(append(
                        &mut fields,
                        &mut columns,
                        format!("Error plus {}.{}", index + 1, error_index + 1),
                        vector(child(native_error, "plus"), workbook)?,
                    )?);
                    style.minus_index = Some(append(
                        &mut fields,
                        &mut columns,
                        format!("Error minus {}.{}", index + 1, error_index + 1),
                        vector(child(native_error, "minus"), workbook)?,
                    )?);
                }
                options.error_bars.push(style);
            }
        }
        if payload.kind == "bubble" {
            let sizes = if child(series, "bubbleSize").is_some() {
                vector(child(series, "bubbleSize"), workbook)?
            } else {
                vec![json!(1); columns[field].len()]
            };
            let size = append(&mut fields, &mut columns, "Bubble size".into(), sizes)?;
            let mapping = options.mapping.get_or_insert_with(Default::default);
            mapping.bubble = Some(config::BubbleMapping {
                x_index: category_field,
                y_index: field,
                size_index: Some(size),
                ..Default::default()
            });
        }
    }
    if first_categories.len() > 1 {
        options
            .mapping
            .get_or_insert_with(Default::default)
            .category_indexes = Some(first_categories);
    }
    if payload.kind == "candlestick" {
        let offset = match values.len() {
            3 => 0,
            4 => 1,
            _ => {
                return Err(invalid(
                    "native stock chart requires its actual HLC or OHLC vectors",
                ));
            }
        };
        options
            .mapping
            .get_or_insert_with(Default::default)
            .candlestick = Some(config::CandlestickMapping {
            open_index: (offset == 1).then_some(values[0]),
            high_index: values[offset],
            low_index: values[offset + 1],
            close_index: values[offset + 2],
        });
    }
    let count = columns.iter().map(Vec::len).max().unwrap_or(0);
    let records = (0..count)
        .map(|row| {
            columns
                .iter()
                .map(|column| column.get(row).cloned().unwrap_or(Value::Null))
                .collect()
        })
        .collect();
    Ok(Projection {
        fields,
        records,
        category_field,
        value_fields: values,
        series_to_category: Value::Object(category_map),
        options,
        diagnostics: Vec::new(),
    })
}

/// The normalizer consumes records once into an ordinary worksheet. Compact
/// cell-reference bindings keep real source edits on the existing formula graph.
pub(crate) fn project_workbook(
    source: &str,
    workbook: &rxls::Workbook,
    payload: &ChartPayload,
) -> Result<Value, String> {
    let mut root = chart_xml::parse(source)?;
    crate::native_chart::normalize_native_vocabulary(&mut root);
    let projected = project(&root, Some(workbook), payload)?;
    let bindings = bindings::project(&root, workbook, payload, &projected)?;
    Ok(
        json!({ "version": 1, "kind": payload.kind, "fields": projected.fields, "records": projected.records,
        "categoryField": projected.category_field, "valueFields": projected.value_fields,
        "seriesToCategory": projected.series_to_category, "options": projected.options, "bindings": bindings,
        "diagnostics": projected.diagnostics }),
    )
}

pub(super) fn formatted_document_chart_data(
    root: &Node,
    workbook: &rxls::Workbook,
    payload: &ChartPayload,
    projected: &Projection,
) -> Result<serde_json::Map<String, Value>, String> {
    bindings::formatted_data(root, workbook, payload, projected)
}

#[cfg(test)]
#[path = "document_chart_data_tests.rs"]
mod tests;
