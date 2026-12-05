//! Legacy worksheet validation (ONLYOFFICE SheetData.cpp) and format/filter
//! projection using the Microsoft Office 2003 XML Spreadsheet reference.
//! Unsupported source is retained by the workbook provenance registry.

use std::collections::BTreeSet;

use office_io_common::{OfficeFilterNode, conditional_format_xml::Element};
use serde_json::{Map, Value, json};

use super::{Budget, COLUMNS, ROWS, X, entries, flag, formula, option, style};
use crate::model::{
    DataValidationFormulaAnchorPayload, DataValidationPayload, DataValidationRangePayload,
    SheetPayload,
};

fn legacy_attr<'a>(node: &'a Element, name: &str) -> Option<&'a str> {
    node.attribute_ns(X, name)
        .or_else(|| node.attribute_ns("", name))
}

fn coordinates(reference: &str) -> Option<DataValidationRangePayload> {
    let (first, last) = reference.split_once(':').unwrap_or((reference, reference));
    let (start_row, start_col) = crate::parser::parse_cell_address(first)?;
    let (end_row, end_col) = crate::parser::parse_cell_address(last)?;
    if start_row > end_row
        || start_col > end_col
        || end_row >= ROWS
        || u32::from(end_col) >= COLUMNS
    {
        return None;
    }
    Some(DataValidationRangePayload {
        start_row,
        end_row,
        start_col: u32::from(start_col),
        end_col: u32::from(end_col),
    })
}

fn ranges(node: &Element) -> Option<Vec<DataValidationRangePayload>> {
    let source = option(node, "Range")?;
    if source.len() > 128 * 1024 {
        return None;
    }
    let result = source
        .split(|value: char| value == ',' || value.is_ascii_whitespace())
        .filter(|part| !part.is_empty())
        .take(4097)
        .map(|part| coordinates(&formula::to_a1(part, 0, 0).replace('$', "")))
        .collect::<Option<Vec<_>>>()?;
    (1..=4096).contains(&result.len()).then_some(result)
}

fn comparison(name: &str) -> Option<&'static str> {
    Some(match name {
        "Equal" | "Equals" => "equal",
        "NotEqual" | "DoesNotEqual" => "notEqual",
        "Greater" | "GreaterThan" => "greaterThan",
        "Less" | "LessThan" => "lessThan",
        "GreaterOrEqual" | "GreaterThanOrEqual" => "greaterThanOrEqual",
        "LessOrEqual" | "LessThanOrEqual" => "lessThanOrEqual",
        "Between" => "between",
        "NotBetween" => "notBetween",
        _ => return None,
    })
}

fn expression(raw: &str, anchor: &DataValidationFormulaAnchorPayload) -> Option<String> {
    if raw.is_empty() || raw.len() > 8192 {
        return None;
    }
    Some(formula::to_a1(raw, anchor.row, anchor.col))
}

fn validation(node: &Element, ordinal: usize) -> Option<DataValidationPayload> {
    let ranges = ranges(node)?;
    let anchor = DataValidationFormulaAnchorPayload {
        row: ranges[0].start_row,
        col: ranges[0].start_col,
    };
    let kind = match option(node, "Type").unwrap_or("AnyValue") {
        "AnyValue" => "any",
        "Whole" => "whole",
        "Decimal" => "decimal",
        "TextLength" => "textLength",
        "Date" => "date",
        "Time" => "time",
        "List" => "list",
        "Custom" => "custom",
        _ => return None,
    };
    let mut operator = "between";
    let mut formula2 = None;
    let list = kind == "list";
    let formula1 = match kind {
        "any" => String::new(),
        "custom" => format!(
            "={}",
            expression(
                option(node, "Formula")
                    .or_else(|| option(node, "Value"))?
                    .trim_start_matches('='),
                &anchor
            )?
        ),
        "list" => match option(node, "CellRangeList") {
            Some(reference) => format!(
                "={}",
                expression(reference.trim_start_matches('='), &anchor)?
            ),
            None => {
                let value = option(node, "Value")?;
                if value.starts_with('"') && value.ends_with('"') && value.len() > 1 {
                    value.to_owned()
                } else {
                    format!("={}", expression(value.trim_start_matches('='), &anchor)?)
                }
            }
        },
        _ => {
            operator = comparison(option(node, "Qualifier").unwrap_or("Between"))?;
            if matches!(operator, "between" | "notBetween") {
                formula2 = Some(expression(option(node, "Max")?, &anchor)?);
                expression(option(node, "Min")?, &anchor)?
            } else {
                expression(option(node, "Value")?, &anchor)?
            }
        }
    };
    let enabled = |name| option(node, name).is_some_and(flag);
    let message = |name| entries(node, X, name).next().map(|item| item.text.clone());
    let error_style = match option(node, "ErrorStyle").unwrap_or("Stop") {
        "Stop" => "stop",
        "Warn" => "warning",
        "Info" => "information",
        _ => return None,
    };
    let mut extensions = Map::new();
    if let Some(value) = option(node, "IMEMode")
        .and_then(|value| value.parse::<u8>().ok())
        .filter(|&value| value <= 10)
    {
        extensions.insert("metadata".into(), json!({"spreadsheetMlImeMode": value}));
    }
    Some(DataValidationPayload {
        id: format!("spreadsheetml-validation-{}", ordinal + 1),
        validation_type: kind.into(),
        ranges,
        formula_anchor: Some(anchor),
        operator: operator.into(),
        formula1,
        formula2,
        allow_blank: enabled("UseBlank"),
        show_drop_down: list.then(|| !enabled("ComboHide")),
        show_error_message: !enabled("ErrorHide"),
        error_style: Some(error_style.into()),
        error_title: message("ErrorTitle"),
        error: message("ErrorMessage"),
        show_input_message: !enabled("InputHide"),
        prompt_title: message("InputTitle"),
        prompt: message("InputMessage"),
        extensions,
    })
}

fn color(value: &str) -> Option<&str> {
    if style::css_color(value) {
        return Some(value);
    }
    Some(match value {
        "black" => "#000000",
        "silver" => "#C0C0C0",
        "gray" | "grey" => "#808080",
        "white" => "#FFFFFF",
        "maroon" => "#800000",
        "red" => "#FF0000",
        "purple" => "#800080",
        "fuchsia" => "#FF00FF",
        "green" => "#008000",
        "lime" => "#00FF00",
        "olive" => "#808000",
        "yellow" => "#FFFF00",
        "navy" => "#000080",
        "blue" => "#0000FF",
        "teal" => "#008080",
        "aqua" => "#00FFFF",
        _ => return None,
    })
}

fn differential_format(node: &Element) -> Option<Map<String, Value>> {
    let mut result = Map::new();
    for declaration in legacy_attr(node, "Style")?
        .split(';')
        .map(str::trim)
        .filter(|part| !part.is_empty())
    {
        let (name, value) = declaration.split_once(':')?;
        let value = value.trim().to_ascii_lowercase();
        let value = value.as_str();
        let (property, value) = match name.trim().to_ascii_lowercase().as_str() {
            "color" => ("fontColor", json!(color(value)?)),
            "background" | "background-color" => ("fill", json!(color(value)?)),
            "font-weight" => (
                "bold",
                json!(match value {
                    "bold" => true,
                    "normal" => false,
                    _ => value.parse::<u16>().ok()? >= 600,
                }),
            ),
            "font-style" => (
                "italic",
                json!(match value {
                    "italic" | "oblique" => true,
                    "normal" => false,
                    _ => return None,
                }),
            ),
            "text-underline-style" => (
                "underline",
                json!(match value {
                    "single" | "double" => true,
                    "none" => false,
                    _ => return None,
                }),
            ),
            "text-line-through" => (
                "strike",
                json!(match value {
                    "single" => true,
                    "none" => false,
                    _ => return None,
                }),
            ),
            "mso-pattern" if value == "auto none" => continue,
            _ => return None,
        };
        result.insert(property.into(), value);
    }
    (!result.is_empty()).then_some(result)
}

fn conditional_operand(input: &str, anchor: &DataValidationFormulaAnchorPayload) -> Option<String> {
    if let Some(formula) = input
        .strip_prefix('"')
        .and_then(|value| value.strip_suffix('"'))
    {
        // Microsoft XML Spreadsheet encloses formula operands written in A1 mode in quotes.
        return (!formula.is_empty() && formula.len() <= 8192)
            .then(|| format!("={}", formula.trim_start_matches('=')));
    }
    expression(input, anchor)
}

fn conditional_rule(
    condition: &Element,
    ranges: &[DataValidationRangePayload],
    priority: usize,
) -> Option<Value> {
    let operator = comparison(option(condition, "Qualifier")?)?;
    let anchor = DataValidationFormulaAnchorPayload {
        row: ranges[0].start_row,
        col: ranges[0].start_col,
    };
    let first = conditional_operand(option(condition, "Value1")?, &anchor)?;
    let second = if matches!(operator, "between" | "notBetween") {
        Some(conditional_operand(option(condition, "Value2")?, &anchor)?)
    } else {
        None
    };
    let style = differential_format(entries(condition, X, "Format").next()?)?;
    let mut rule = json!({"id":format!("spreadsheetml-condition-{priority}"),"type":"cellIs","operator":operator,
        "formula1":first,"formulaAnchor":anchor,"ranges":ranges,"style":style,"priority":priority,"stopIfTrue":true});
    if let Some(second) = second {
        rule["formula2"] = json!(second);
    }
    Some(rule)
}

fn native(name: &str) -> Element {
    Element::new(
        office_io_common::conditional_format_xml::MAIN_NAMESPACE,
        name,
    )
}

fn custom_filter(operator: &str, value: &str) -> Option<Element> {
    if value.len() > 8192 {
        return None;
    }
    let operator = comparison(operator)?;
    if matches!(operator, "between" | "notBetween") {
        return None;
    }
    let mut node = native("customFilter");
    node.set_attr("operator", operator);
    node.set_attr("val", value);
    Some(node)
}

fn filter_node(source: &Element) -> Option<OfficeFilterNode> {
    let input = legacy_attr(source, "Range")?;
    if input.len() > 256 {
        return None;
    }
    let reference = formula::to_a1(input, 0, 0).replace('$', "");
    let range = coordinates(&reference)?;
    let mut filter = native("autoFilter");
    filter.set_attr("ref", reference);
    let mut previous = 0;
    let mut seen = BTreeSet::new();
    for item in &source.children {
        if !item.is(X, "AutoFilterColumn") {
            return None;
        }
        let index = match legacy_attr(item, "Index") {
            Some(index) => index.parse::<u32>().ok()?,
            None => previous + 1,
        };
        if index == 0 || index > range.end_col - range.start_col + 1 || !seen.insert(index) {
            return None;
        }
        previous = index;
        let mut column = native("filterColumn");
        column.set_attr("colId", (index - 1).to_string());
        let value = legacy_attr(item, "Value");
        let kind = legacy_attr(item, "Type").unwrap_or("Equals");
        let criteria = match kind {
            "Top" | "Bottom" | "TopPercent" | "BottomPercent" if item.children.is_empty() => {
                let mut node = native("top10");
                node.set_attr("top", if kind.starts_with("Top") { "1" } else { "0" });
                node.set_attr("percent", if kind.ends_with("Percent") { "1" } else { "0" });
                let count = value?.parse::<u32>().ok()?;
                node.set_attr("val", count.to_string());
                node
            }
            "Equals" if item.children.is_empty() => {
                let mut node = native("customFilters");
                node.push(custom_filter("Equals", value?)?);
                node
            }
            "Custom" if item.children.len() == 1 => {
                let group = &item.children[0];
                let mut node = native("customFilters");
                let operands = if group.is(X, "AutoFilterAnd") || group.is(X, "AutoFilterOr") {
                    if group.children.len() != 2 {
                        return None;
                    }
                    if group.is(X, "AutoFilterAnd") {
                        node.set_attr("and", "1");
                    }
                    group.children.as_slice()
                } else {
                    item.children.as_slice()
                };
                for predicate in operands {
                    if !predicate.is(X, "AutoFilterCondition") || !predicate.children.is_empty() {
                        return None;
                    }
                    node.push(custom_filter(
                        legacy_attr(predicate, "Operator")?,
                        legacy_attr(predicate, "Value")?,
                    )?);
                }
                node
            }
            _ => return None,
        };
        column.push(criteria);
        filter.push(column);
    }
    Some(OfficeFilterNode::from_element(&filter))
}

/// SpreadsheetML Sort identifies keys by caption or absolute axis name, but
/// has no stored sort range. Keep it as a hint, never sort cells during import.
fn sorting(node: &Element) -> Option<Value> {
    if node.children.len() > 132 {
        return None;
    }
    let mut criteria: Vec<(&str, &str)> = Vec::new();
    for item in &node.children {
        if item.namespace != X || !item.children.is_empty() {
            return None;
        }
        match item.name.as_str() {
            "Sort"
                if !item.text.trim().is_empty()
                    && item.text.len() <= 256
                    && criteria.len() < 64 =>
            {
                criteria.push((item.text.trim(), "ascending"))
            }
            "Descending"
                if flag(&item.text) && criteria.last().is_some_and(|key| key.1 == "ascending") =>
            {
                criteria.last_mut()?.1 = "descending"
            }
            "CaseSensitive" | "LeftToRight" => (),
            _ => return None,
        }
    }
    if criteria.is_empty() {
        return None;
    }
    Some(
        json!({"orientation":if option(node,"LeftToRight").is_some_and(flag) {"leftToRight"} else {"topToBottom"},
        "caseSensitive":option(node,"CaseSensitive").is_some_and(flag),
        "keys":criteria.into_iter().map(|(label,direction)| json!({"label":label,"direction":direction})).collect::<Vec<_>>() }),
    )
}

pub(super) fn project(
    worksheet: &Element,
    sheet: &mut SheetPayload,
    date1904: bool,
    budget: &mut Budget,
    warnings: &mut BTreeSet<&'static str>,
) -> Result<(), String> {
    for (index, node) in entries(worksheet, X, "DataValidation").enumerate() {
        if let Some(rule) = validation(node, index) {
            budget
                .charge(2048 + rule.ranges.len() * 512 + node.render().len().saturating_mul(4))?;
            for range in &rule.ranges {
                sheet.row_count = Some(sheet.row_count.unwrap_or(0).max(range.end_row + 1));
                sheet.column_count = Some(sheet.column_count.unwrap_or(0).max(range.end_col + 1));
            }
            sheet.data_validations.push(rule);
        } else {
            warnings.insert("Unsupported SpreadsheetML validation was retained in source XML");
        }
    }
    let mut priority = 0;
    for node in entries(worksheet, X, "ConditionalFormatting") {
        let Some(ranges) = ranges(node) else {
            warnings.insert(
                "Unsupported SpreadsheetML conditional format ranges were retained in source XML",
            );
            continue;
        };
        for condition in entries(node, X, "Condition") {
            priority += 1;
            budget
                .charge(2048 + ranges.len() * 512 + condition.render().len().saturating_mul(4))?;
            if let Some(rule) = conditional_rule(condition, &ranges, priority) {
                for range in &ranges {
                    sheet.row_count = Some(sheet.row_count.unwrap_or(0).max(range.end_row + 1));
                    sheet.column_count =
                        Some(sheet.column_count.unwrap_or(0).max(range.end_col + 1));
                }
                sheet.conditional_formats.push(rule);
            } else {
                warnings.insert("Unsupported SpreadsheetML conditional style or operator was retained in source XML");
            }
        }
    }
    let mut sorting_nodes = entries(worksheet, X, "Sorting");
    if let Some(node) = sorting_nodes.next() {
        if sorting_nodes.next().is_none()
            && let Some(hint) = sorting(node)
        {
            budget.charge(
                512 + node
                    .children
                    .iter()
                    .map(|child| child.text.len().saturating_mul(6) + 120)
                    .sum::<usize>(),
            )?;
            if !sheet.source_axis_dimensions.is_object() {
                sheet.source_axis_dimensions = json!({});
            }
            sheet.source_axis_dimensions["spreadsheetMlSorting"] = hint;
        } else {
            warnings.insert("Unsupported SpreadsheetML sort settings were retained in source XML");
        }
    }
    let mut filters = entries(worksheet, X, "AutoFilter");
    if let Some(node) = filters.next() {
        budget.charge(node.render().len().saturating_mul(6).saturating_add(2048))?;
        if filters.next().is_none()
            && let Some(source) = filter_node(node)
            && let Ok(filter) = crate::sheet_filter_import::standard_filter_with_colors(
                &source,
                &sheet.cells,
                &[],
                &crate::sheet_filter_color::FilterColors::default(),
                date1904,
            )
        {
            sheet.source_auto_filter = Some(source);
            sheet.auto_filter = Some(filter);
        } else {
            warnings.insert("Unsupported SpreadsheetML AutoFilter was retained in source XML");
        }
    }
    Ok(())
}
