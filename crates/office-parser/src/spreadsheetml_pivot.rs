//! Project worksheet-backed Excel 2003 PivotTables into the existing pivot model.
//! Legacy XML structure: Microsoft Office 2003 excel.xsd (PivotTable/PTSource).
//! Native counterpart: ONLYOFFICE Pivots.cpp and PivotCacheDefinition.h,
//! revision 17bd0351dd86be42e98382086938e18969a4e7ab.

use std::collections::{BTreeMap, BTreeSet};

use office_io_common::conditional_format_xml::Element;
use serde_json::{Value, json};

use super::{Budget, COLUMNS, ROWS, SS, X, entries, flag, option};
use crate::model::{SheetPayload, WorkbookPayload};

#[derive(Clone, Copy)]
struct Bounds {
    top: u32,
    left: u32,
    bottom: u32,
    right: u32,
}

impl Bounds {
    fn read(value: &str) -> Option<Self> {
        fn cell(value: &str) -> Option<(u32, u32)> {
            let (row, col) = value.strip_prefix('R')?.split_once('C')?;
            let index = |value: &str, max| {
                if value.is_empty() || !value.bytes().all(|byte| byte.is_ascii_digit()) {
                    return None;
                }
                value
                    .parse::<u32>()
                    .ok()?
                    .checked_sub(1)
                    .filter(|v| *v < max)
            };
            Some((index(row, ROWS)?, index(col, COLUMNS)?))
        }
        let (start, end) = value.split_once(':').unwrap_or((value, value));
        let (top, left) = cell(start)?;
        let (bottom, right) = cell(end)?;
        (top <= bottom && left <= right).then_some(Self {
            top,
            left,
            bottom,
            right,
        })
    }

    fn json(self) -> Value {
        json!({"startRow":self.top,"startCol":self.left,"endRow":self.bottom,"endCol":self.right})
    }

    fn intersects(self, other: Self) -> bool {
        self.top <= other.bottom
            && self.bottom >= other.top
            && self.left <= other.right
            && self.right >= other.left
    }
}

fn single<'a>(parent: &'a Element, name: &'a str) -> Option<&'a Element> {
    let mut nodes = entries(parent, X, name);
    let item = nodes.next()?;
    nodes.next().is_none().then_some(item)
}

fn enabled(node: &Element, name: &str) -> bool {
    option(node, name).is_some_and(flag)
}

fn forbidden(node: &Element, names: &[&str]) -> bool {
    node.children
        .iter()
        .any(|child| child.namespace == X && names.contains(&child.name.as_str()))
}

/// A workbook-qualified source must name this exact upload. Never resolve a path
/// or fall back to a similarly named local sheet for an external reference.
fn local_sheet<'a>(reference: &'a str, file_name: &str) -> Option<&'a str> {
    let name = reference
        .strip_prefix('\'')
        .and_then(|s| s.strip_suffix('\''))
        .unwrap_or(reference);
    let sheet = if let Some(qualified) = name.strip_prefix('[') {
        let (book, sheet) = qualified.split_once(']')?;
        let leaf = file_name.rsplit(['/', '\\']).next()?;
        if book.to_lowercase() != leaf.to_lowercase() {
            return None;
        }
        sheet
    } else {
        name
    };
    (!sheet.is_empty() && !sheet.contains(['[', ']', '/', '\\', ':'])).then_some(sheet)
}

fn aggregation(function: &str) -> Option<&'static str> {
    Some(match function {
        "Sum" => "sum",
        "Count" => "count",
        "CountNums" => "countNums",
        "Avg" => "average",
        "Max" => "max",
        "Min" => "min",
        "Product" => "product",
        "StdDev" => "stdDev",
        "StdDevP" => "stdDevp",
        "Var" => "var",
        "VarP" => "varp",
        _ => return None,
    })
}

fn source_column(labels: &BTreeMap<String, u16>, name: &str) -> Option<u16> {
    labels.get(&name.to_lowercase()).copied()
}

enum ProjectionError {
    Unsupported,
    Budget(String),
}

impl From<String> for ProjectionError {
    fn from(error: String) -> Self {
        Self::Budget(error)
    }
}

fn report(
    node: &Element,
    target: &SheetPayload,
    sources: &BTreeMap<String, &SheetPayload>,
    file_name: &str,
    ordinal: usize,
    budget: &mut Budget,
) -> Result<(Bounds, Value), ProjectionError> {
    let output = option(node, "Location")
        .and_then(Bounds::read)
        .ok_or(ProjectionError::Unsupported)?;
    let source = single(node, "PTSource").ok_or(ProjectionError::Unsupported)?;
    if forbidden(
        source,
        &[
            "CacheFile",
            "QuerySource",
            "SourceConsolidation",
            "CubeSource",
        ],
    ) || forbidden(
        node,
        &[
            "QTSource",
            "ConnectionString",
            "CubeField",
            "CalculatedMember",
            "PTFormula",
        ],
    ) {
        return Err(ProjectionError::Unsupported);
    }
    let reference = single(source, "ConsolidationReference").ok_or(ProjectionError::Unsupported)?;
    let sheet_name = option(reference, "FileName")
        .and_then(|name| local_sheet(name, file_name))
        .ok_or(ProjectionError::Unsupported)?;
    let data = sources
        .get(&sheet_name.replace("''", "'").to_lowercase())
        .copied()
        .ok_or(ProjectionError::Unsupported)?;
    let input = option(reference, "Reference")
        .or_else(|| option(reference, "Name"))
        .and_then(Bounds::read)
        .ok_or(ProjectionError::Unsupported)?;
    let width = input.right - input.left + 1;
    if input.bottom == input.top
        || u64::from(input.bottom - input.top + 1) * u64::from(width) > 2_000_000
        || output.bottom >= target.row_count.unwrap_or(ROWS)
        || output.right >= target.column_count.unwrap_or(COLUMNS)
        || input.bottom >= data.row_count.unwrap_or(ROWS)
        || input.right >= data.column_count.unwrap_or(COLUMNS)
        || (data.name == target.name && input.intersects(output))
    {
        return Err(ProjectionError::Unsupported);
    }
    budget.charge(2048 + width as usize * 200)?;
    let mut labels = BTreeMap::new();
    let mut headers = BTreeMap::new();
    let mut numeric = BTreeSet::new();
    let in_columns = |col| (input.left..=input.right).contains(&u32::from(col));
    let start = data.cells.partition_point(|cell| cell.row < input.top);
    let end = data.cells.partition_point(|cell| cell.row <= input.bottom);
    for cell in &data.cells[start..end] {
        if !in_columns(cell.col) {
            continue;
        }
        if cell.row == input.top {
            let label = cell
                .value
                .as_str()
                .filter(|label| !label.trim().is_empty())
                .ok_or(ProjectionError::Unsupported)?;
            budget.charge(label.len().saturating_mul(4))?;
            if labels.insert(label.to_lowercase(), cell.col).is_some() {
                return Err(ProjectionError::Unsupported);
            }
            headers.insert(cell.col, label);
        } else if (input.top + 1..=input.bottom).contains(&cell.row) && cell.value.is_number() {
            numeric.insert(cell.col);
        }
    }
    if headers.len() != width as usize {
        return Err(ProjectionError::Unsupported);
    }
    let id = format!("spreadsheetml-pivot-{}", ordinal + 1);
    let mut occupied = BTreeSet::new();
    let mut dimensions: [Vec<(u32, Value)>; 4] = Default::default();
    let mut shown = [None, None];
    let mut layout = None;
    let mut values_axis = None;
    let mut definitions = BTreeMap::new();
    for field in entries(node, X, "PivotField") {
        if enabled(field, "DataField") || option(field, "Orientation") == Some("Data") {
            continue;
        }
        let name = option(field, "Name").ok_or(ProjectionError::Unsupported)?;
        let col = source_column(&labels, option(field, "SourceName").unwrap_or(name))
            .ok_or(ProjectionError::Unsupported)?;
        if definitions.insert(name.to_lowercase(), col).is_some() {
            return Err(ProjectionError::Unsupported);
        }
    }
    let mut fields_seen = 0;
    for (index, field) in entries(node, X, "PivotField").enumerate() {
        fields_seen += 1;
        if fields_seen > 1_024
            || forbidden(
                field,
                &[
                    "Formula",
                    "FormulaV10",
                    "GroupBy",
                    "GroupType",
                    "Calculation",
                    "MapChildItems",
                    "CurrentPage",
                    "FilterMember",
                    "AutoShowType",
                    "AutoSortField",
                ],
            )
            || entries(field, X, "PivotItem")
                .any(|item| forbidden(item, &["Formula", "FormulaV10", "Hidden", "HideDetail"]))
        {
            return Err(ProjectionError::Unsupported);
        }
        let orientation = option(field, "Orientation").unwrap_or("Hidden");
        let position = match option(field, "Position") {
            Some(value) => value
                .parse::<u32>()
                .ok()
                .filter(|value| *value > 0 && *value <= 1_024)
                .ok_or(ProjectionError::Unsupported)?,
            None => index as u32 + 1,
        };
        if enabled(field, "DataField") {
            if values_axis.is_some() {
                return Err(ProjectionError::Unsupported);
            }
            let axis = match orientation {
                "Row" => 0,
                "Column" => 1,
                _ => return Err(ProjectionError::Unsupported),
            };
            values_axis = Some((axis, position));
            continue;
        }
        let caption = option(field, "Name").ok_or(ProjectionError::Unsupported)?;
        let col = if let Some(parent) = option(field, "ParentField") {
            if orientation != "Data" {
                return Err(ProjectionError::Unsupported);
            }
            definitions
                .get(&parent.to_lowercase())
                .copied()
                .or_else(|| source_column(&labels, parent))
                .ok_or(ProjectionError::Unsupported)?
        } else {
            source_column(&labels, option(field, "SourceName").unwrap_or(caption))
                .ok_or(ProjectionError::Unsupported)?
        };
        let (axis, area) = match orientation {
            "Row" => (0, "row"),
            "Column" => (1, "column"),
            "Page" => (2, "filter"),
            "Data" => (3, "value"),
            "Hidden" => continue,
            _ => return Err(ProjectionError::Unsupported),
        };
        if axis != 3 && !occupied.insert(col) {
            return Err(ProjectionError::Unsupported);
        }
        if axis < 2 {
            let mut subtotals = entries(field, X, "Subtotal");
            let subtotal = match subtotals
                .next()
                .map(|node| node.text.trim())
                .unwrap_or("Default")
            {
                "Default" => true,
                "None" => false,
                _ => return Err(ProjectionError::Unsupported),
            };
            if subtotals.next().is_some()
                || shown[axis].is_some_and(|existing| existing != subtotal)
            {
                return Err(ProjectionError::Unsupported);
            }
            shown[axis] = Some(subtotal);
            if let Some(form) = option(field, "LayoutForm") {
                let form = match form {
                    "Outline" => "outline",
                    "Tabular" => "tabular",
                    _ => return Err(ProjectionError::Unsupported),
                };
                if layout.is_some_and(|existing| existing != form) {
                    return Err(ProjectionError::Unsupported);
                }
                layout = Some(form);
            }
        }
        let label = headers.get(&col).ok_or(ProjectionError::Unsupported)?;
        budget.charge(512 + (label.len() + caption.len()).saturating_mul(6))?;
        let mut model = json!({"id":format!("{id}-field-{}", index + 1), "name":label,
            "sourceColumn":col, "sourceFieldId":(u32::from(col) - input.left).to_string(),"area":area});
        if *label != caption {
            model["displayName"] = json!(caption);
        }
        if axis == 3 {
            model["aggregation"] = json!(match option(field, "Function") {
                Some(function) => aggregation(function).ok_or(ProjectionError::Unsupported)?,
                None if numeric.contains(&col) => "sum",
                None => "count",
            });
        }
        match option(field, "AutoSortOrder") {
            Some("Ascending") => model["sort"] = json!("ascending"),
            Some("Descending") => model["sort"] = json!("descending"),
            Some("Manual") => return Err(ProjectionError::Unsupported),
            _ => (),
        }
        if let Some(format) = option(field, "NumberFormat") {
            budget.charge(format.len().saturating_mul(6))?;
            model["format"] = json!(format);
        }
        dimensions[axis].push((position, model));
    }
    if dimensions[3].is_empty() {
        return Err(ProjectionError::Unsupported);
    }
    let value_axis = values_axis.map_or(1, |(axis, _)| axis);
    let mut options = json!({"showRowGrandTotal":!enabled(node,"NoRowGrand"),
        "showColGrandTotal":!enabled(node,"NoColumnGrand"),"valuePosition":if value_axis == 0 {"row"} else {"column"},
        "showRowSubtotals":shown[0].unwrap_or(true),"showColSubtotals":shown[1].unwrap_or(true),
        "layout":layout.unwrap_or("tabular")});
    if let Some((axis, position)) = values_axis {
        if dimensions[axis].iter().any(|field| field.0 == position) {
            return Err(ProjectionError::Unsupported);
        }
        options["valueIndex"] = json!(
            dimensions[axis]
                .iter()
                .filter(|field| field.0 < position)
                .count()
        );
    }
    let mut fields = Vec::new();
    let mut exposed = BTreeSet::new();
    for area in &mut dimensions {
        area.sort_by_key(|(position, _)| *position);
        if area.windows(2).any(|pair| pair[0].0 == pair[1].0) {
            return Err(ProjectionError::Unsupported);
        }
        for (index, (_, mut item)) in area.drain(..).enumerate() {
            item["position"] = json!(index);
            if let Some(col) = item["sourceColumn"].as_u64() {
                exposed.insert(col as u16);
            }
            fields.push(item);
        }
    }
    for (col, label) in headers {
        if !exposed.contains(&col) {
            fields.push(json!({"id":format!("{id}-hidden-{col}"),"name":label,"sourceColumn":col,
                "sourceFieldId":(u32::from(col) - input.left).to_string(),"area":"hidden","position":0}));
        }
    }
    let mut model = json!({"id":id, "source":{"sheetName":data.name,"subUnitId":data.name,"range":input.json()},
        "anchor":{"subUnitId":target.name,"row":output.top,"col":output.left},"outputRange":output.json(),
        "fields":fields,"options":options,"revision":0});
    if let Some(name) = option(node, "Name").filter(|name| !name.is_empty()) {
        budget.charge(name.len().saturating_mul(6))?;
        model["name"] = json!(name);
    }
    if let Some(cache) = option(source, "CacheIndex").and_then(|cache| cache.parse::<u32>().ok()) {
        model["pivotCacheId"] = json!(format!(
            "spreadsheetml:{cache}:{}:{}:{}:{}:{}",
            data.name, input.top, input.left, input.bottom, input.right
        ));
    }
    Ok((output, model))
}

pub(super) fn project(
    root: &Element,
    book: &mut WorkbookPayload,
    file_name: &str,
    budget: &mut Budget,
    warnings: &mut BTreeSet<&'static str>,
) -> Result<(), String> {
    let sheets = &book.sheets;
    let mut sources = None;
    let mut ordinal = 0;
    for (node, sheet) in entries(root, SS, "Worksheet").zip(sheets) {
        let mut reports = Vec::new();
        for pivot in entries(node, X, "PivotTable") {
            ordinal += 1;
            if ordinal > 512 {
                warnings.insert("SpreadsheetML PivotTable projection exceeds the report limit; other definitions were retained in source XML");
                break;
            }
            let sources = sources.get_or_insert_with(|| {
                sheets
                    .iter()
                    .map(|sheet| (sheet.name.to_lowercase(), sheet))
                    .collect()
            });
            let (bounds, model) = match report(
                pivot,
                sheet,
                sources,
                file_name,
                ordinal - 1,
                budget,
            ) {
                Ok(projected) => projected,
                Err(ProjectionError::Budget(error)) => return Err(error),
                Err(ProjectionError::Unsupported) => {
                    warnings.insert("Unsupported SpreadsheetML PivotTable was retained in source XML with its cached worksheet values");
                    continue;
                }
            };
            if reports.iter().any(|(other, _)| bounds.intersects(*other)) {
                warnings.insert("Overlapping SpreadsheetML PivotTables were retained in source XML and not enabled for editing");
            }
            reports.push((bounds, model));
        }
        let overlaps = reports
            .iter()
            .enumerate()
            .map(|(index, (bounds, _))| {
                reports
                    .iter()
                    .enumerate()
                    .any(|(other, (area, _))| other != index && bounds.intersects(*area))
            })
            .collect::<Vec<_>>();
        book.pivot_tables.extend(
            reports
                .into_iter()
                .zip(overlaps)
                .filter_map(|((_, model), overlaps)| (!overlaps).then_some(model)),
        );
    }
    Ok(())
}
