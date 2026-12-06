//! Projection into native custom/dynamic filters, independently of the typed
//! project snapshot. Coercion and calendar limitations remain diagnostic.
use office_io_common::{excel_date::condition_date_serial, table_condition::{ConditionInfo, DateOperand, LogicJoin, NumberOperand, period_date, relative_date}};
use serde_json::Value;
use super::{AutoFilterInput, ConditionProjection, Criterion, SheetInput, cell_from_entry, condition_projection, range_bounds, warning, values::visible_members};
use crate::{ExportError, ExportWarning};

pub(super) fn write_xml(sheet: &SheetInput, column: u32, filter: &AutoFilterInput,
    info: &ConditionInfo, warnings: &mut Vec<ExportWarning>) -> Result<String, ExportError> {
    info.validate().map_err(ExportError::invalid)?;
    warning(warnings, "AUTOFILTER_TABLE_COERCION", sheet, column,
        "the full public table condition is retained in the project extension; Office coercion, date clock/timezone/week starts and text collation may differ when the native filter is reapplied");
    if let Some(xml) = office_io_common::filter_date_groups::write_filter(info, sheet.filter_date1904) { return Ok(xml); }
    match info {
        ConditionInfo::Number { compare_type, .. } if matches!(compare_type.as_str(), "above" | "below") => {
            let values = numeric_values(sheet, filter, column);
            let scale = values.iter().map(|value| value.abs()).fold(0.0, f64::max);
            let average = if values.is_empty() { 0.0 } else if scale == 0.0 { 0.0 } else {
                let mut mean = 0.0; for (index, value) in values.iter().enumerate() { mean += (value / scale - mean) / (index + 1) as f64; } mean.clamp(-1.0, 1.0) * scale
            };
            Ok(format!("<dynamicFilter type=\"{}Average\" val=\"{}\"/>", if compare_type == "above" { "above" } else { "below" }, average))
        }
        ConditionInfo::Number { compare_type, expected_value: Some(NumberOperand::Number(count)) }
            if matches!(compare_type.as_str(), "topN" | "bottomN" | "topPercent" | "bottomPercent") => {
            let mut values = numeric_values(sheet, filter, column);
            let top = compare_type.starts_with("top");
            let percent = compare_type.ends_with("Percent");
            let threshold = if values.is_empty() { None } else {
                let result_count = if percent { (values.len() * *count as usize / 100).max(1) } else { *count as usize };
                let result_count = result_count.min(values.len());
                let rank = if top { values.len() - result_count } else { result_count - 1 };
                Some(*values.select_nth_unstable_by(rank, f64::total_cmp).1)
            };
            Ok(format!("<top10 top=\"{}\" percent=\"{}\" val=\"{count}\"{}/>", u8::from(top), u8::from(percent), threshold.map(|value| format!(" filterVal=\"{value}\"")).unwrap_or_default()))
        }
        ConditionInfo::Date { compare_type, expected_value: None, anchor_time } if period_date(compare_type) || anchor_time.is_none() && relative_date(compare_type) => {
            let native = if period_date(compare_type) { compare_type.to_uppercase() } else { compare_type.clone() };
            Ok(format!("<dynamicFilter type=\"{native}\"/>"))
        }
        ConditionInfo::Logic { compare_type, expected_value } => {
            let mut predicates = String::new(); let mut count = 0usize;
            for child in expected_value {
                let Some(projection) = ordinary_projection(sheet, column, filter, child, warnings)? else { return snapshot(sheet, column, filter, warnings); };
                match projection {
                    ConditionProjection::Custom { and, conditions, count: child_count } if and.is_none() || matches!((and, compare_type), (Some(true), LogicJoin::And) | (Some(false), LogicJoin::Or)) => { count += child_count; predicates.push_str(&conditions); }
                    _ => return snapshot(sheet, column, filter, warnings),
                }
            }
            if count <= 2 { Ok(format!("<customFilters and=\"{}\">{predicates}</customFilters>", u8::from(matches!(compare_type, LogicJoin::And)))) }
            else { snapshot(sheet, column, filter, warnings) }
        }
        _ => match ordinary_projection(sheet, column, filter, info, warnings)? { Some(projection) => Ok(projection.xml()), None => snapshot(sheet, column, filter, warnings) },
    }
}

fn snapshot(sheet: &SheetInput, column: u32, filter: &AutoFilterInput, warnings: &mut Vec<ExportWarning>) -> Result<String, ExportError> {
    warning(warnings, "AUTOFILTER_TABLE_CONDITION_SNAPSHOT", sheet, column,
        "anchored relative dates or compound table predicates exceed the native representation; the full expression is retained with current visible members, so later Office reapply may differ");
    visible_members(sheet, column, filter)
}

fn ordinary_projection(sheet: &SheetInput, column: u32, filter: &AutoFilterInput, info: &ConditionInfo,
    warnings: &mut Vec<ExportWarning>) -> Result<Option<ConditionProjection>, ExportError> {
    let (operator, first, second) = match info {
        ConditionInfo::String { compare_type, expected_value } => (match compare_type.as_str() {
            "equal" => "equals", "notEqual" => "doesNotEqual", "contains" => "contains", "notContains" => "doesNotContain",
            "startsWith" => "beginsWith", "notStartsWith" => "doesNotBeginWith",
            "endsWith" => "endsWith", "notEndsWith" => "doesNotEndWith", _ => return Ok(None),
        }, Some(Value::String(expected_value.clone())), None),
        ConditionInfo::Number { compare_type, expected_value: Some(expected_value) } => {
            let operator = match compare_type.as_str() { "equal" => "equals", "notEqual" => "doesNotEqual", "greaterThan" => "greaterThan", "greaterThanOrEqual" => "greaterThanOrEqual", "lessThan" => "lessThan", "lessThanOrEqual" => "lessThanOrEqual", "between" => "between", "notBetween" => "notBetween", _ => return Ok(None) };
            let (first, second) = match expected_value { NumberOperand::Number(value) => (*value, None), NumberOperand::Range(values) => (values[0].min(values[1]), Some(values[0].max(values[1]))) };
            (operator, Some(Value::from(first)), second.map(Value::from))
        }
        ConditionInfo::Date { compare_type, expected_value: Some(expected_value), .. } => {
            let operator = match compare_type.as_str() { "equal" => "equals", "notEqual" => "doesNotEqual", "after" => "greaterThan", "afterOrEqual" => "greaterThanOrEqual", "before" => "lessThan", "beforeOrEqual" => "lessThanOrEqual", "between" => "between", "notBetween" => "notBetween", _ => return Ok(None) };
            let serial = |text: &str| condition_date_serial(text, sheet.filter_date1904).map(Value::from).ok_or_else(|| ExportError::invalid("TABLE_CONDITION_INVALID: date operand cannot be projected into this workbook calendar"));
            let (first, second) = match expected_value { DateOperand::Text(text) => (serial(text)?, None), DateOperand::Range(texts) => (serial(&texts[0])?, Some(serial(&texts[1])?)) };
            (operator, Some(first), second)
        }
        _ => return Ok(None),
    };
    let criterion = Criterion::Condition { operator: operator.into(), value: first, second_value: second, case_sensitive: false };
    condition_projection(sheet, column, filter, &criterion, warnings).map(Some)
}

fn number(value: Option<&Value>) -> Option<f64> {
    let result = match value {
        None | Some(Value::Null) => 0.0, Some(Value::Bool(value)) => if *value { 1.0 } else { 0.0 }, Some(Value::Number(value)) => value.as_f64()?,
        Some(Value::String(value)) => {
            let value = value.trim();
            if value.is_empty() { 0.0 }
            else if let Some(value) = value.strip_prefix("0x").or_else(|| value.strip_prefix("0X")) { u64::from_str_radix(value, 16).ok()? as f64 }
            else if let Some(value) = value.strip_prefix("0b").or_else(|| value.strip_prefix("0B")) { u64::from_str_radix(value, 2).ok()? as f64 }
            else if let Some(value) = value.strip_prefix("0o").or_else(|| value.strip_prefix("0O")) { u64::from_str_radix(value, 8).ok()? as f64 }
            else { value.parse().ok()? }
        }, _ => return None,
    };
    result.is_finite().then_some(result)
}
fn numeric_values(sheet: &SheetInput, filter: &AutoFilterInput, column: u32) -> Vec<f64> {
    let Some((first, _, last, _)) = range_bounds(&filter.range) else { return Vec::new(); };
    sheet.cells.iter().filter_map(|(key, raw)| {
        let cell = cell_from_entry(key, raw)?;
        let data_type = if cell.formula.as_ref().is_some_and(|formula| !formula.is_empty()) {
            cell.cached_data_type.as_deref().or(cell.data_type.as_deref())
        } else { cell.data_type.as_deref() }.map(str::to_ascii_lowercase);
        if cell.col != Some(column) || cell.row.is_none_or(|row| row <= first || row > last) || !cell.rich_text.is_empty()
            || matches!(data_type.as_deref(), Some("e" | "error"))
            || cell.metadata.as_ref().is_some_and(|metadata| metadata.get("error").and_then(Value::as_str).is_some() || metadata.get("publicBody").is_some_and(|value| !value.is_null())
                || cell.value.is_none() && metadata.get("publicTableValueMissing").and_then(Value::as_bool) == Some(true)) { return None; }
        number(cell.value.as_ref())
    }).collect()
}
