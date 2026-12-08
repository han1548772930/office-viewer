use office_io_common::pivot_report_author;
use serde::{Deserialize, Deserializer, Serialize};
use serde_json::{Map, Value, json};

use crate::{ExportError, ExportWarning};

const BLANK_PIVOT_ITEM: &str = "-$-blk-$-";
const PREVIOUS_PIVOT_ITEM: usize = 1_048_828;
const NEXT_PIVOT_ITEM: usize = 1_048_829;
const DATA_FIELD_EXTENSION: &str = "{E15A36E0-9728-4E99-A89B-3F7291B0FE68}";
const RETAINED_DATA_FIELD_EXTENSION: &str = "urn:office-viewer:pivot-value-display:1";
const HIDDEN_FIELDS_EXTENSION: &str = "urn:office-viewer:pivot-hidden-fields:1";

#[derive(Debug, Deserialize, Clone)]
#[serde(rename_all = "camelCase")]
pub(crate) struct PivotTableInput {
    pub(crate) id: String,
    #[serde(default)]
    pub(crate) name: Option<String>,
    pub(crate) source: PivotSourceInput,
    pub(crate) anchor: PivotAnchorInput,
    pub(crate) fields: Vec<PivotFieldInput>,
    #[serde(default)]
    pub(crate) options: PivotOptionsInput,
    #[serde(default)]
    pub(crate) output_range: Option<RangeInput>,
    #[serde(flatten)]
    retained: Map<String, Value>,
}

#[derive(Debug, Deserialize, Clone)]
#[serde(rename_all = "camelCase")]
pub(crate) struct PivotSourceInput {
    #[serde(default)]
    pub(crate) sub_unit_id: String,
    #[serde(default)]
    pub(crate) sheet_name: String,
    #[serde(default)]
    pub(crate) range: RangeInput,
}

#[derive(Debug, Deserialize, Clone)]
#[serde(rename_all = "camelCase")]
pub(crate) struct PivotAnchorInput {
    #[serde(default)]
    pub(crate) sub_unit_id: String,
    #[serde(default)]
    pub(crate) row: u32,
    #[serde(default)]
    pub(crate) col: u32,
}

#[derive(Debug, Deserialize, Clone)]
#[serde(rename_all = "camelCase")]
pub(crate) struct PivotFieldInput {
    #[serde(default)]
    id: String,
    #[serde(default)]
    pub(crate) source_column: u32,
    #[serde(default)]
    pub(crate) name: String,
    #[serde(default)]
    pub(crate) display_name: Option<String>,
    #[serde(default)]
    pub(crate) area: String,
    #[serde(default)]
    pub(crate) position: usize,
    #[serde(default)]
    pub(crate) aggregation: Option<String>,
    #[serde(default)]
    show_data_as: Option<PivotShowDataAsInput>,
    #[serde(default)]
    number_group: Option<Value>,
    #[serde(default)]
    date_group_type: Option<String>,
    #[serde(default)]
    manual_groups: Option<Vec<Value>>,
    #[serde(flatten)]
    retained: Map<String, Value>,
}

#[derive(Debug, Deserialize, Serialize, Clone)]
#[serde(rename_all = "camelCase")]
struct PivotShowDataAsInput {
    #[serde(rename = "type")]
    mode: String,
    #[serde(default)]
    base_field_id: String,
    #[serde(default)]
    base_item: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    base_item_type: Option<String>,
    #[serde(
        default,
        deserialize_with = "deserialize_base_item_value",
        skip_serializing_if = "Option::is_none"
    )]
    base_item_value: Option<Value>,
}

fn deserialize_base_item_value<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<Value>, D::Error> {
    Value::deserialize(deserializer).map(Some)
}

#[derive(Debug, Deserialize, Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub(crate) struct PivotOptionsInput {
    #[serde(default = "default_true")]
    pub(crate) show_row_grand_total: bool,
    #[serde(default = "default_true")]
    pub(crate) show_col_grand_total: bool,
    #[serde(default = "default_true")]
    pub(crate) show_row_subtotals: bool,
    #[serde(default = "default_true")]
    pub(crate) show_col_subtotals: bool,
    #[serde(default)]
    pub(crate) repeat_row_labels: bool,
    #[serde(default)]
    allow_multiple_filters: bool,
    #[serde(default)]
    layout: Option<String>,
    #[serde(default)]
    value_position: Option<String>,
    #[serde(default)]
    value_index: Option<i64>,
}

impl Default for PivotOptionsInput {
    fn default() -> Self {
        Self {
            show_row_grand_total: true,
            show_col_grand_total: true,
            show_row_subtotals: true,
            show_col_subtotals: true,
            repeat_row_labels: false,
            allow_multiple_filters: false,
            layout: None,
            value_position: None,
            value_index: None,
        }
    }
}

#[derive(Debug, Deserialize, Clone)]
#[serde(rename_all = "camelCase")]
pub(crate) struct RangeInput {
    #[serde(default)]
    pub(crate) start_row: Option<u32>,
    #[serde(default)]
    pub(crate) start_col: Option<u32>,
    #[serde(default)]
    pub(crate) end_row: Option<u32>,
    #[serde(default)]
    pub(crate) end_col: Option<u32>,
    #[serde(default)]
    pub(crate) first_row: Option<u32>,
    #[serde(default)]
    pub(crate) first_col: Option<u32>,
    #[serde(default)]
    pub(crate) last_row: Option<u32>,
    #[serde(default)]
    pub(crate) last_col: Option<u32>,
}

impl Default for RangeInput {
    fn default() -> Self {
        Self {
            start_row: None,
            start_col: None,
            end_row: None,
            end_col: None,
            first_row: None,
            first_col: None,
            last_row: None,
            last_col: None,
        }
    }
}

fn default_true() -> bool {
    true
}

impl RangeInput {
    pub(crate) fn bounds(&self) -> Option<(u32, u32, u32, u32)> {
        let row = self.start_row.or(self.first_row)?;
        let col = self.start_col.or(self.first_col)?;
        Some((
            row,
            col,
            self.end_row.or(self.last_row).unwrap_or(row),
            self.end_col.or(self.last_col).unwrap_or(col),
        ))
    }
}

#[derive(Debug, Clone)]
pub(crate) struct PivotParts {
    pub(crate) cache_definition: String,
    pub(crate) cache_records: String,
    pub(crate) table_definition: String,
    pub(crate) warnings: Vec<ExportWarning>,
    #[cfg(test)]
    pub(crate) output_reference: String,
    #[cfg(test)]
    pub(crate) source_reference: String,
}

/// Report connections share the same native cache identity on export.
pub(crate) fn cache_indices(pivots: &[PivotTableInput]) -> Result<Vec<usize>, ExportError> {
    let mut owners = std::collections::BTreeMap::new();
    let mut indices = Vec::with_capacity(pivots.len());
    for (index, pivot) in pivots.iter().enumerate() {
        let owner = if let Some(id) = pivot.retained.get("pivotCacheId").and_then(Value::as_str) {
            *owners.entry(id).or_insert(index)
        } else {
            index
        };
        let source = &pivots[owner].source;
        if source.sub_unit_id != pivot.source.sub_unit_id
            || source.range.bounds() != pivot.source.range.bounds()
        {
            return Err(ExportError::invalid(
                "Shared PivotCache reports must reference the same source",
            ));
        }
        indices.push(owner);
    }
    Ok(indices)
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum CacheValue {
    Missing,
    String(String),
    Number(String),
    Boolean(bool),
    Error(String),
}

fn cache_value(value: Option<Value>) -> CacheValue {
    match value {
        None | Some(Value::Null) => CacheValue::Missing,
        Some(Value::String(value)) => CacheValue::String(value),
        Some(Value::Number(value)) => CacheValue::Number(value.to_string()),
        Some(Value::Bool(value)) => CacheValue::Boolean(value),
        Some(Value::Object(map)) if map.contains_key("error") => CacheValue::Error(
            map.get("error")
                .and_then(Value::as_str)
                .unwrap_or("#VALUE!")
                .to_owned(),
        ),
        Some(value) => CacheValue::String(value.to_string()),
    }
}

fn cache_item(value: &CacheValue) -> String {
    match value {
        CacheValue::Missing => "<m/>".to_owned(),
        CacheValue::String(value) => format!("<s v=\"{}\"/>", crate::xml::escape(value)),
        CacheValue::Number(value) => format!("<n v=\"{}\"/>", crate::xml::escape(value)),
        CacheValue::Boolean(value) => format!("<b v=\"{}\"/>", if *value { 1 } else { 0 }),
        CacheValue::Error(value) => format!("<e v=\"{}\"/>", crate::xml::escape(value)),
    }
}

// ONLYOFFICE sdkjs 9d213886, PivotTables.js shared-item type summary.
// These flags describe members, including strings/blanks in semi-mixed caches.
fn shared_item_attributes(items: &[CacheValue]) -> String {
    let string = items.iter().any(|item| {
        matches!(
            item,
            CacheValue::String(_) | CacheValue::Boolean(_) | CacheValue::Error(_)
        )
    });
    let blank = items.iter().any(|item| matches!(item, CacheValue::Missing));
    let mut minimum = f64::INFINITY;
    let mut maximum = f64::NEG_INFINITY;
    let mut integer = true;
    for item in items {
        if let CacheValue::Number(value) = item {
            if let Ok(value) = value.parse::<f64>() {
                minimum = minimum.min(value);
                maximum = maximum.max(value);
                integer &= value.fract() == 0.0;
            }
        }
    }
    let number = minimum.is_finite();
    let mut attributes = format!(
        r#" containsSemiMixedTypes="{}" containsNonDate="1" containsDate="0" containsString="{}" containsBlank="{}" containsNumber="{}" containsMixedTypes="{}" containsInteger="{}""#,
        u8::from(string || blank),
        u8::from(string),
        u8::from(blank),
        u8::from(number),
        u8::from(string && number),
        u8::from(number && integer)
    );
    if number {
        attributes.push_str(&format!(r#" minValue="{minimum}" maxValue="{maximum}""#));
    }
    attributes
}

fn cell_value(cells: &Map<String, Value>, row: u32, col: u32) -> Option<Value> {
    let key = format!("{row}:{col}");
    let entry = cells
        .get(&key)
        .or_else(|| cells.get(&format!("{}{}", column_name(col), row + 1)))?;
    if let Some(map) = entry.as_object() {
        return map
            .get("value")
            .cloned()
            .or_else(|| map.get("rawValue").cloned());
    }
    Some(entry.clone())
}

fn column_name(mut col: u32) -> String {
    let mut out = String::new();
    loop {
        let digit = (col % 26) as u8;
        out.insert(0, (b'A' + digit) as char);
        if col < 26 {
            break;
        }
        col = col / 26 - 1;
    }
    out
}

fn cell_ref(row: u32, col: u32) -> String {
    format!("{}{}", column_name(col), row + 1)
}

fn range_ref(bounds: (u32, u32, u32, u32)) -> String {
    let (r0, c0, r1, c1) = bounds;
    format!("{}:{}", cell_ref(r0, c0), cell_ref(r1, c1))
}

fn field_area_tag(area: &str) -> Option<&'static str> {
    match area {
        "row" => Some("axisRow"),
        "column" => Some("axisCol"),
        "filter" => Some("axisPage"),
        _ => None,
    }
}

fn subtotal(aggregation: Option<&str>) -> &'static str {
    match aggregation.unwrap_or("sum") {
        "count" => "count",
        "countNums" => "countNums",
        "average" => "average",
        "min" => "min",
        "max" => "max",
        "product" => "product",
        "stdDev" => "stdDev",
        "stdDevp" => "stdDevp",
        "var" => "var",
        "varp" => "varp",
        _ => "sum",
    }
}

fn cache_item_key(value: &CacheValue) -> String {
    match value {
        CacheValue::Missing => BLANK_PIVOT_ITEM.to_owned(),
        CacheValue::String(value) if value.is_empty() => BLANK_PIVOT_ITEM.to_owned(),
        CacheValue::String(value) | CacheValue::Error(value) => value.clone(),
        CacheValue::Boolean(value) => value.to_string(),
        CacheValue::Number(value) => match value.parse::<f64>() {
            Ok(number) if number == 0.0 => "0".to_owned(),
            Ok(number) if number.abs() >= 1e21 => format!("{number:e}").replace('e', "e+"),
            Ok(number) if number.abs() < 1e-6 => format!("{number:e}"),
            Ok(number) => number.to_string(),
            Err(_) => value.clone(),
        },
    }
}

fn exact_cache_member(value: &CacheValue, member: &Value) -> bool {
    match (value, member) {
        (CacheValue::Missing, Value::Null) => true,
        (CacheValue::String(value) | CacheValue::Error(value), Value::String(member)) => {
            value == member
        }
        (CacheValue::Boolean(value), Value::Bool(member)) => value == member,
        (CacheValue::Number(value), Value::Number(member)) => {
            value.parse::<f64>().ok() == member.as_f64()
        }
        _ => false,
    }
}

fn show_data_as_xml(
    rule: &PivotShowDataAsInput,
    base: Option<(&PivotFieldInput, usize)>,
    cache: &[Vec<CacheValue>],
) -> Option<(String, String)> {
    let (name, extended) = match rule.mode.as_str() {
        "normal" => return Some((String::new(), String::new())),
        "differenceFrom" => ("difference", false),
        "percentOf" => ("percent", false),
        "percentDifferenceFrom" => ("percentDiff", false),
        "runningTotal" => ("runTotal", false),
        "percentOfRowTotal" => ("percentOfRow", false),
        "percentOfColumnTotal" => ("percentOfCol", false),
        "percentOfGrandTotal" => ("percentOfTotal", false),
        "index" => ("index", false),
        "percentOfParentRowTotal" => ("percentOfParentRow", true),
        "percentOfParentColumnTotal" => ("percentOfParentCol", true),
        "percentOfParent" => ("percentOfParent", true),
        "percentRunningTotal" => ("percentOfRunningTotal", true),
        "rankAscending" => ("rankAscending", true),
        "rankDescending" => ("rankDescending", true),
        _ => return None,
    };
    let mut attributes = if extended {
        String::new()
    } else {
        format!(r#" showDataAs="{name}""#)
    };
    let needs_base = matches!(
        name,
        "difference"
            | "percent"
            | "percentDiff"
            | "runTotal"
            | "percentOfParent"
            | "percentOfRunningTotal"
            | "rankAscending"
            | "rankDescending"
    );
    if needs_base {
        let (base, column) = base?;
        if base.number_group.is_some()
            || base.date_group_type.is_some()
            || base
                .manual_groups
                .as_ref()
                .is_some_and(|groups| !groups.is_empty())
        {
            return None;
        }
        attributes.push_str(&format!(r#" baseField="{column}""#));
        if matches!(name, "difference" | "percent" | "percentDiff") {
            let item = match rule.base_item_type.as_deref() {
                Some("previous") if name != "percent" => PREVIOUS_PIVOT_ITEM,
                Some("next") if name != "percent" => NEXT_PIVOT_ITEM,
                None | Some("item") => {
                    let mut matching =
                        cache.get(column)?.iter().enumerate().filter(|(_, member)| {
                            match &rule.base_item_value {
                                Some(value) => exact_cache_member(member, value),
                                None => cache_item_key(member) == rule.base_item,
                            }
                        });
                    let (index, _) = matching.next()?;
                    if matching.next().is_some()
                        || matches!(index, PREVIOUS_PIVOT_ITEM | NEXT_PIVOT_ITEM)
                    {
                        return None;
                    }
                    index
                }
                _ => return None,
            };
            attributes.push_str(&format!(r#" baseItem="{item}""#));
        }
    }
    let extension = if extended {
        format!(
            concat!(
                r#"<extLst><ext uri="{uri}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">"#,
                r#"<x14:dataField pivotShowAs="{mode}"/></ext></extLst>"#
            ),
            uri = DATA_FIELD_EXTENSION,
            mode = name
        )
    } else {
        String::new()
    };
    Some((attributes, extension))
}

fn retained_show_data_as_xml(
    rule: &PivotShowDataAsInput,
    value_column: usize,
    base: Option<(&PivotFieldInput, usize)>,
    cache_names: &[String],
) -> String {
    let preserved = json!({
        "rule": rule,
        "valueColumn": value_column,
        "baseColumn": base.map(|(_, column)| column),
        "baseCacheName": base.and_then(|(_, column)| cache_names.get(column)),
        "numberGroup": base.and_then(|(field, _)| field.number_group.as_ref()),
        "dateGroupType": base.and_then(|(field, _)| field.date_group_type.as_deref()),
        "manualGroups": base.and_then(|(field, _)| field.manual_groups.as_ref()),
    });
    format!(
        concat!(
            r#"<extLst><ext uri="{uri}" xmlns:ov="urn:office-viewer:pivot-value-display:1">"#,
            "<ov:pivotValueDisplay>{payload}</ov:pivotValueDisplay></ext></extLst>"
        ),
        uri = RETAINED_DATA_FIELD_EXTENSION,
        payload = crate::xml::escape(&preserved.to_string())
    )
}

pub(crate) fn build_parts(
    pivot: &PivotTableInput,
    source_name: &str,
    output_bounds: (u32, u32, u32, u32),
    source_cells: &Map<String, Value>,
    source_bounds: (u32, u32, u32, u32),
    table_name: &str,
    cache_id: usize,
) -> Result<PivotParts, ExportError> {
    let (start_row, start_col, end_row, end_col) = source_bounds;
    if end_row <= start_row || end_col < start_col {
        return Err(ExportError::invalid(format!(
            "pivot table {} source must include a header and data rows",
            pivot.id
        )));
    }
    let width = (end_col - start_col + 1) as usize;
    let mut fields = vec![None::<&PivotFieldInput>; width];
    let mut has_value = vec![false; width];
    for field in &pivot.fields {
        let offset = field
            .source_column
            .checked_sub(start_col)
            .filter(|value| *value < width as u32)
            .ok_or_else(|| {
                ExportError::invalid(format!(
                    "pivot table {} field source is outside its range",
                    pivot.id
                ))
            })? as usize;
        if field.area == "value" {
            has_value[offset] = true;
        } else if field_area_tag(&field.area).is_some() && fields[offset].replace(field).is_some() {
            return Err(ExportError::invalid(format!(
                "pivot table {} uses the same source field for multiple native labels",
                pivot.id
            )));
        }
    }
    let mut cache = Vec::<Vec<CacheValue>>::new();
    let mut unique = vec![Vec::<CacheValue>::new(); width];
    let mut indexes = vec![std::collections::HashMap::<CacheValue, usize>::new(); width];
    for row in start_row + 1..=end_row {
        let mut record = Vec::with_capacity(width);
        for offset in 0..width {
            let value = cache_value(cell_value(source_cells, row, start_col + offset as u32));
            if !indexes[offset].contains_key(&value) {
                let index = unique[offset].len();
                indexes[offset].insert(value.clone(), index);
                unique[offset].push(value.clone());
            }
            record.push(value);
        }
        cache.push(record);
    }

    let mut definition = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><pivotCacheDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" recordCount=\"{}\" refreshOnLoad=\"1\" saveData=\"1\" r:id=\"rIdRecords\"><cacheSource type=\"worksheet\"><worksheetSource ref=\"{}\" sheet=\"{}\"/></cacheSource><cacheFields count=\"{}\">",
        cache.len(),
        range_ref(source_bounds),
        crate::xml::escape(source_name),
        width
    );
    let mut cache_names = Vec::with_capacity(width);
    for (offset, field) in fields.iter().enumerate() {
        let name = cell_value(source_cells, start_row, start_col + offset as u32)
            .and_then(|value| value.as_str().map(str::to_owned))
            .or_else(|| field.map(|field| field.name.clone()))
            .unwrap_or_else(|| format!("Column {}", offset + 1));
        definition.push_str(&format!(
            "<cacheField name=\"{}\"><sharedItems count=\"{}\"{}>",
            crate::xml::escape(&name),
            unique[offset].len(),
            shared_item_attributes(&unique[offset])
        ));
        for value in &unique[offset] {
            definition.push_str(&cache_item(value));
        }
        definition.push_str("</sharedItems></cacheField>");
        cache_names.push(name);
    }
    definition.push_str("</cacheFields></pivotCacheDefinition>");

    let mut records = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><pivotCacheRecords xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{}\">",
        cache.len()
    );
    for row in &cache {
        records.push_str("<r>");
        for (field, value) in row.iter().enumerate() {
            if let Some(index) = indexes[field].get(value) {
                records.push_str(&format!("<x v=\"{}\"/>", index));
            } else {
                return Err(ExportError::invalid(
                    "pivot cache item index was not generated",
                ));
            }
        }
        records.push_str("</r>");
    }
    records.push_str("</pivotCacheRecords>");

    let multiple_values = pivot
        .fields
        .iter()
        .filter(|field| field.area == "value")
        .count()
        > 1;
    let values_on_rows = pivot.options.value_position.as_deref() == Some("row");
    let values_area = if values_on_rows { "row" } else { "column" };
    let axis_field_count = pivot
        .fields
        .iter()
        .filter(|field| field.area == values_area)
        .count();
    let values_position = pivot
        .options
        .value_index
        .and_then(|index| usize::try_from(index).ok())
        .unwrap_or(axis_field_count)
        .min(axis_field_count);
    let values_attribute = if multiple_values {
        format!(
            r#" dataOnRows="{}" dataPosition="{values_position}""#,
            u8::from(values_on_rows)
        )
    } else {
        String::new()
    };
    let layout = pivot.options.layout.as_deref().unwrap_or("tabular");
    if !matches!(layout, "compact" | "outline" | "tabular") {
        return Err(ExportError::invalid("invalid pivot table layout"));
    }
    let compact = u8::from(layout == "compact");
    let outline = u8::from(layout == "outline");
    let row_fields = pivot
        .fields
        .iter()
        .filter(|field| field.area == "row")
        .count();
    let col_fields = pivot
        .fields
        .iter()
        .filter(|field| field.area == "column")
        .count();
    let first_data_col = if compact == 1 && row_fields > 0 {
        1
    } else {
        row_fields
    } + usize::from(values_on_rows);
    let first_data_row = (col_fields + usize::from(!values_on_rows)).max(1);
    let multiple_filters = u8::from(pivot.options.allow_multiple_filters);
    let mut table = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><pivotTableDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" name=\"{}\" cacheId=\"{}\" dataCaption=\"Values\" grandTotalCaption=\"Grand total\" rowGrandTotals=\"{}\" colGrandTotals=\"{}\" compact=\"{compact}\" compactData=\"{compact}\" outline=\"{outline}\" outlineData=\"{outline}\" multipleFieldFilters=\"{multiple_filters}\" showHeaders=\"1\" useAutoFormatting=\"1\" applyNumberFormats=\"1\" applyBorderFormats=\"1\" applyFontFormats=\"1\" applyPatternFormats=\"1\" applyAlignmentFormats=\"1\" applyWidthHeightFormats=\"1\"{values_attribute}><location ref=\"{}\" firstHeaderRow=\"1\" firstDataRow=\"{first_data_row}\" firstDataCol=\"{first_data_col}\"/><pivotFields count=\"{}\">",
        crate::xml::escape(table_name),
        cache_id,
        u8::from(pivot.options.show_row_grand_total),
        u8::from(pivot.options.show_col_grand_total),
        range_ref(output_bounds),
        width
    );
    for (offset, field) in fields.iter().enumerate() {
        let area = field.map_or("", |field| field.area.as_str());
        let axis = field_area_tag(area)
            .map(|axis| format!(" axis=\"{axis}\""))
            .unwrap_or_default();
        let default_subtotal = match area {
            "row" if !pivot.options.show_row_subtotals => " defaultSubtotal=\"0\"",
            "column" if !pivot.options.show_col_subtotals => " defaultSubtotal=\"0\"",
            _ => "",
        };
        let data = if has_value[offset] {
            " dataField=\"1\""
        } else {
            ""
        };
        let layout_attributes = if area == "row" {
            format!(
                r#" compact="{compact}" outline="{outline}" subtotalTop="{}""#,
                u8::from(layout != "tabular")
            )
        } else {
            String::new()
        };
        table.push_str(&format!(
            "<pivotField{axis}{default_subtotal}{data}{layout_attributes} showAll=\"0\">"
        ));
        // Value-only fields have no label items. Other fields include the native
        // default subtotal member whenever defaultSubtotal remains enabled.
        if !has_value[offset] || !area.is_empty() {
            let subtotal = default_subtotal.is_empty();
            table.push_str(&format!(
                "<items count=\"{}\">",
                unique[offset].len() + usize::from(subtotal)
            ));
            for index in 0..unique[offset].len() {
                table.push_str(&format!("<item x=\"{index}\"/>"));
            }
            if subtotal {
                table.push_str("<item t=\"default\"/>");
            }
            table.push_str("</items>");
        }
        if area == "row" && pivot.options.repeat_row_labels {
            table.push_str(concat!(
                r#"<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}""#,
                r#" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">"#,
                r#"<x14:pivotField fillDownLabels="1"/></ext></extLst>"#
            ));
        }
        table.push_str("</pivotField>");
    }
    table.push_str("</pivotFields>");
    for (area, node) in [("row", "rowFields"), ("column", "colFields")] {
        let mut area_fields = pivot
            .fields
            .iter()
            .filter(|field| field.area == area)
            .collect::<Vec<_>>();
        area_fields.sort_by_key(|field| field.position);
        let values_here = multiple_values && area == values_area;
        if area_fields.is_empty() && !values_here {
            continue;
        }
        table.push_str(&format!(
            "<{node} count=\"{}\">",
            area_fields.len() + usize::from(values_here)
        ));
        for (index, field) in area_fields.iter().enumerate() {
            if values_here && index == values_position {
                table.push_str("<field x=\"-2\"/>");
            }
            table.push_str(&format!(
                "<field x=\"{}\"/>",
                field.source_column - start_col
            ));
        }
        if values_here && values_position == area_fields.len() {
            table.push_str("<field x=\"-2\"/>");
        }
        table.push_str(&format!("</{node}>"));
        // Derived row/column item lists are optional. An empty list contradicts
        // non-empty cached cells and Excel rejects it; let Office rebuild it.
    }
    let mut page_fields = pivot
        .fields
        .iter()
        .filter(|field| field.area == "filter")
        .collect::<Vec<_>>();
    page_fields.sort_by_key(|field| field.position);
    if !page_fields.is_empty() {
        table.push_str(&format!("<pageFields count=\"{}\">", page_fields.len()));
        for field in page_fields {
            table.push_str(&format!(
                "<pageField fld=\"{}\"/>",
                field.source_column - start_col
            ));
        }
        table.push_str("</pageFields>");
    }
    let mut data_fields = pivot
        .fields
        .iter()
        .filter(|field| field.area == "value")
        .collect::<Vec<_>>();
    data_fields.sort_by_key(|field| field.position);
    table.push_str(&format!("<dataFields count=\"{}\">", data_fields.len()));
    let mut warnings = Vec::new();
    for field in data_fields {
        let caption = field.display_name.as_deref().unwrap_or(&field.name);
        let (attributes, extension) = field.show_data_as.as_ref().map_or_else(|| (String::new(), String::new()), |rule| {
            let base = fields.iter().enumerate().find_map(|(column, field)| {
                let field = field.filter(|field| matches!(field.area.as_str(), "row" | "column"))?;
                (field.id == rule.base_field_id || field.id.is_empty() && column.to_string() == rule.base_field_id)
                    .then_some((field, column))
            });
            show_data_as_xml(rule, base, &unique).unwrap_or_else(|| {
                warnings.push(ExportWarning::new("PIVOT_SHOW_DATA_AS_AUTHOR_SOURCE", format!(
                    "Pivot table {} field {caption}: Show Values As is retained in the author extension because the native rule cannot represent its mode or base member", pivot.id
                )));
                (String::new(), retained_show_data_as_xml(rule, (field.source_column - start_col) as usize, base, &cache_names))
            })
        });
        table.push_str(&format!(
            "<dataField name=\"{}\" fld=\"{}\" subtotal=\"{}\"{attributes}",
            crate::xml::escape(caption),
            field.source_column - start_col,
            subtotal(field.aggregation.as_deref())
        ));
        if extension.is_empty() {
            table.push_str("/>");
        } else {
            table.push('>');
            table.push_str(&extension);
            table.push_str("</dataField>");
        }
    }
    table.push_str("</dataFields><pivotTableStyleInfo name=\"PivotStyleMedium9\" showRowHeaders=\"1\" showColHeaders=\"1\" showRowStripes=\"0\" showColStripes=\"0\"/>");
    let hidden_fields = pivot
        .fields
        .iter()
        .filter(|field| field.area == "hidden")
        .map(|field| {
            let mut retained = field.retained.clone();
            retained.extend(Map::from_iter([
                ("id".to_owned(), json!(field.id)),
                ("sourceColumn".to_owned(), json!(field.source_column)),
                ("name".to_owned(), json!(field.name)),
                ("displayName".to_owned(), json!(field.display_name)),
                ("position".to_owned(), json!(field.position)),
                ("numberGroup".to_owned(), json!(field.number_group)),
                ("dateGroupType".to_owned(), json!(field.date_group_type)),
                ("manualGroups".to_owned(), json!(field.manual_groups)),
            ]));
            Value::Object(retained)
        })
        .collect::<Vec<_>>();
    if !hidden_fields.is_empty() {
        table.push_str(&format!(
            r#"<extLst><ext uri="{HIDDEN_FIELDS_EXTENSION}"><ov:hiddenFields xmlns:ov="{HIDDEN_FIELDS_EXTENSION}">{}</ov:hiddenFields></ext></extLst>"#,
            crate::xml::escape(&json!(hidden_fields).to_string())
        ));
    }
    table.push_str("</pivotTableDefinition>");
    let source_range = [
        source_bounds.0,
        source_bounds.1,
        source_bounds.2,
        source_bounds.3,
    ];
    if let Err(error) = append_author_configuration(
        &mut table,
        pivot,
        source_name,
        source_range,
        !hidden_fields.is_empty(),
    ) {
        warnings.push(ExportWarning::new(
            "PIVOT_AUTHOR_CONFIGURATION_SOURCE",
            format!("Pivot table {}: {error}", pivot.id),
        ));
    }

    Ok(PivotParts {
        cache_definition: definition,
        cache_records: records,
        table_definition: table,
        warnings,
        #[cfg(test)]
        output_reference: range_ref(output_bounds),
        #[cfg(test)]
        source_reference: range_ref(source_bounds),
    })
}

fn append_author_configuration(
    table: &mut String,
    pivot: &PivotTableInput,
    source_sheet: &str,
    source_range: [u32; 4],
    has_extensions: bool,
) -> Result<(), String> {
    let mut configuration = Map::new();
    for key in ["name", "dateGroupingMode", "collapseInfo", "revision"] {
        if let Some(value) = pivot.retained.get(key) {
            configuration.insert(key.to_owned(), value.clone());
        }
    }
    let mut ids = std::collections::HashSet::new();
    let fields = pivot
        .fields
        .iter()
        .enumerate()
        .map(|(index, field)| {
            let mut retained = field.retained.clone();
            let offset = field.source_column.saturating_sub(source_range[1]);
            let mut id = if field.id.is_empty() {
                offset.to_string()
            } else {
                field.id.clone()
            };
            if !ids.insert(id.clone()) {
                id = format!("{offset}:{}:{}:{index}", field.area, field.position);
                ids.insert(id.clone());
            }
            retained
                .entry("sourceFieldId".to_owned())
                .or_insert_with(|| json!(offset.to_string()));
            retained.extend(Map::from_iter([
                ("id".to_owned(), json!(id)),
                ("sourceColumn".to_owned(), json!(field.source_column)),
                ("name".to_owned(), json!(field.name)),
                ("displayName".to_owned(), json!(field.display_name)),
                ("area".to_owned(), json!(field.area)),
                ("position".to_owned(), json!(field.position)),
                ("aggregation".to_owned(), json!(field.aggregation)),
                ("showDataAs".to_owned(), json!(field.show_data_as)),
                ("numberGroup".to_owned(), json!(field.number_group)),
                ("dateGroupType".to_owned(), json!(field.date_group_type)),
                ("manualGroups".to_owned(), json!(field.manual_groups)),
            ]));
            Value::Object(retained)
        })
        .collect();
    configuration.insert("fields".to_owned(), Value::Array(fields));
    configuration.insert("options".to_owned(), json!(pivot.options));
    let payload = pivot_report_author::write(
        table,
        source_sheet,
        source_range,
        Value::Object(configuration),
    )?;
    let uri = pivot_report_author::EXTENSION;
    let extension = format!(
        r#"<ext uri="{uri}"><ov:pivotReport xmlns:ov="{uri}">{}</ov:pivotReport></ext>"#,
        crate::xml::escape(&payload)
    );
    let (close, fragment) = if has_extensions {
        ("</extLst>", extension)
    } else {
        (
            "</pivotTableDefinition>",
            format!("<extLst>{extension}</extLst>"),
        )
    };
    if table.len().saturating_add(fragment.len()) > office_io_common::chart_xml::MAX_XML_BYTES {
        return Err("pivot report author configuration exceeds the native XML budget".into());
    }
    let insertion = table
        .rfind(close)
        .ok_or("pivot definition extension position is missing")?;
    table.insert_str(insertion, &fragment);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shared_cache_types_preserve_blank_mixed_and_fractional_members() {
        let cases = [
            (
                vec![CacheValue::Missing],
                ["1", "0", "1", "0", "0", "0"],
                None,
            ),
            (
                vec![
                    CacheValue::Number("-3".into()),
                    CacheValue::Number("10".into()),
                ],
                ["0", "0", "0", "1", "0", "1"],
                Some(("-3", "10")),
            ),
            (
                vec![
                    CacheValue::String("North".into()),
                    CacheValue::Missing,
                    CacheValue::Number("2.5".into()),
                    CacheValue::Number("-1".into()),
                ],
                ["1", "1", "1", "1", "1", "0"],
                Some(("-1", "2.5")),
            ),
            (
                vec![CacheValue::Boolean(false), CacheValue::Error("#N/A".into())],
                ["1", "1", "0", "0", "0", "0"],
                None,
            ),
        ];
        for (items, expected, bounds) in cases {
            let attributes = shared_item_attributes(&items);
            for (name, value) in [
                "containsSemiMixedTypes",
                "containsString",
                "containsBlank",
                "containsNumber",
                "containsMixedTypes",
                "containsInteger",
            ]
            .into_iter()
            .zip(expected)
            {
                assert!(
                    attributes.contains(&format!(r#" {name}="{value}""#)),
                    "shared cache flags must describe every retained member: {attributes}"
                );
            }
            match bounds {
                Some((minimum, maximum)) => {
                    assert!(
                        attributes
                            .contains(&format!(r#" minValue="{minimum}" maxValue="{maximum}""#)),
                        "fractional and negative numeric bounds must be retained: {attributes}"
                    );
                }
                None => assert!(
                    !attributes.contains("minValue") && !attributes.contains("maxValue"),
                    "nonnumeric caches must not advertise numeric bounds: {attributes}"
                ),
            }
        }
    }

    #[test]
    fn pivot_parts_share_source_fields_and_record_indexes() {
        let pivot: PivotTableInput = serde_json::from_str(r#"{"id":"pivot-1","source":{"subUnitId":"data","sheetName":"Data","range":{"startRow":0,"startCol":0,"endRow":2,"endCol":1}},"anchor":{"subUnitId":"pivot","row":0,"col":0},"fields":[{"sourceColumn":0,"name":"Region","area":"row","position":0},{"sourceColumn":1,"name":"Sales","area":"value","position":0}],"options":{},"outputRange":{"startRow":0,"startCol":0,"endRow":2,"endCol":1}}"#).unwrap();
        let cells = serde_json::from_value(serde_json::json!({
            "A1":{"value":"Region"},"B1":{"value":"Sales"},
            "A2":{"value":"East"},"B2":{"value":10},
            "A3":{"value":"West"},"B3":{"value":20}
        }))
        .unwrap();
        let parts = build_parts(
            &pivot,
            "Data",
            (0, 0, 2, 1),
            &cells,
            (0, 0, 2, 1),
            "PivotTable1",
            1,
        )
        .unwrap();
        assert!(
            parts
                .cache_definition
                .contains("<cacheField name=\"Region\"")
        );
        assert!(
            parts
                .cache_records
                .contains("<r><x v=\"0\"/><x v=\"0\"/></r>")
        );
        assert!(
            parts
                .cache_records
                .contains("<r><x v=\"1\"/><x v=\"1\"/></r>")
        );
        assert!(
            parts
                .table_definition
                .contains("<rowFields count=\"1\"><field x=\"0\"/>")
        );
        assert!(
            parts
                .table_definition
                .contains("<dataField name=\"Sales\" fld=\"1\" subtotal=\"sum\"/>")
        );
        assert_eq!(parts.source_reference, "A1:B3");
        assert_eq!(parts.output_reference, "A1:B3");
    }
}
