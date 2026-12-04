//! Styles and parent inheritance for the SpreadsheetML 2003 workbook adapter.

use std::collections::{BTreeMap, BTreeSet};

use office_io_common::conditional_format_xml::Element;
use serde_json::{Map, Value, json};

use super::{attr, child, flag};

fn format_code(value: &str) -> &str {
    match value {
        "General Number" => "General",
        "General Date" => "m/d/yy h:mm",
        "Long Date" => "dddd, mmmm d, yyyy",
        "Medium Date" => "d-mmm-yy",
        "Short Date" => "m/d/yy",
        "Long Time" => "h:mm:ss AM/PM",
        "Medium Time" => "h:mm AM/PM",
        "Short Time" => "h:mm",
        "Fixed" => "0.00",
        "Standard" => "#,##0.00",
        "Percent" => "0%",
        "Scientific" => "0.00E+00",
        "Yes/No" => "\"Yes\";\"Yes\";\"No\"",
        "True/False" => "\"True\";\"True\";\"False\"",
        "On/Off" => "\"On\";\"On\";\"Off\"",
        other => other,
    }
}

pub(super) fn css_color(value: &str) -> bool {
    value.len() == 7
        && value.as_bytes()[0] == b'#'
        && value.as_bytes()[1..].iter().all(u8::is_ascii_hexdigit)
}

fn patch(node: &Element) -> Map<String, Value> {
    let mut out = Map::new();
    if let Some(font) = child(node, "Font") {
        let mut values = Map::new();
        if let Some(name) = attr(font, "FontName") {
            values.insert("family".into(), json!(name));
        }
        if let Some(size) = attr(font, "Size")
            .and_then(|value| value.parse::<f64>().ok())
            .filter(|value| *value > 0.0 && value.is_finite())
        {
            values.insert("size".into(), json!(size));
        }
        if let Some(color) = attr(font, "Color").filter(|value| css_color(value)) {
            values.insert("color".into(), json!(color));
        }
        for (key, property) in [
            ("Bold", "bold"),
            ("Italic", "italic"),
            ("StrikeThrough", "strike"),
        ] {
            if let Some(raw) = attr(font, key) {
                values.insert(property.into(), json!(flag(raw)));
            }
        }
        if let Some(underline) = attr(font, "Underline") {
            values.insert(
                "underline".into(),
                json!(matches!(
                    underline,
                    "Double" | "DoubleAccounting" | "SingleAccounting" | "Single"
                )),
            );
        }
        if let Some(align) = attr(font, "VerticalAlign") {
            values.insert(
                "script".into(),
                json!(match align {
                    "Superscript" => "superscript",
                    "Subscript" => "subscript",
                    _ => "baseline",
                }),
            );
        }
        if !values.is_empty() {
            out.insert("font".into(), Value::Object(values));
        }
    }
    if let Some(interior) = child(node, "Interior") {
        if attr(interior, "Pattern") == Some("None") {
            out.insert("fill".into(), Value::Null);
        } else if let Some(color) = attr(interior, "Color").filter(|value| css_color(value)) {
            out.insert("fill".into(), json!(color));
        }
    }
    if let Some(code) = child(node, "NumberFormat").and_then(|format| attr(format, "Format")) {
        out.insert("numberFormat".into(), json!(format_code(code)));
    }
    if let Some(alignment) = child(node, "Alignment") {
        if let Some(value) = attr(alignment, "Horizontal") {
            out.insert(
                "horizontal".into(),
                json!(match value {
                    "Left" => "left",
                    "Center" | "CenterAcrossSelection" => "center",
                    "Right" => "right",
                    "Justify" | "Distributed" | "JustifyDistributed" => "justify",
                    _ => "general",
                }),
            );
        }
        if let Some(value) = attr(alignment, "Vertical") {
            out.insert(
                "vertical".into(),
                json!(match value {
                    "Top" => "top",
                    "Center" => "middle",
                    _ => "bottom",
                }),
            );
        }
        if let Some(value) = attr(alignment, "WrapText") {
            out.insert("wrap".into(), json!(flag(value)));
        }
        if let Some(value) = attr(alignment, "ShrinkToFit") {
            out.insert("shrinkToFit".into(), json!(flag(value)));
        }
        if let Some(rotation) = attr(alignment, "Rotate")
            .and_then(|value| value.parse::<i16>().ok())
            .filter(|n| (-90..=90).contains(n))
        {
            out.insert("rotation".into(), json!(rotation));
        }
        if let Some(value) = attr(alignment, "VerticalText") {
            out.insert("rotationVertical".into(), json!(flag(value)));
        }
        if let Some(indent) = attr(alignment, "Indent").and_then(|value| value.parse::<u8>().ok()) {
            out.insert("indent".into(), json!(indent));
        }
    }
    if let Some(borders) = child(node, "Borders") {
        let mut values = Map::new();
        for border in borders
            .children
            .iter()
            .filter(|item| item.is(super::SS, "Border"))
        {
            let Some(position) = attr(border, "Position")
                .filter(|value| matches!(*value, "Top" | "Left" | "Bottom" | "Right"))
            else {
                continue;
            };
            let weight = attr(border, "Weight")
                .and_then(|value| value.parse::<u8>().ok())
                .unwrap_or(1);
            let line = match attr(border, "LineStyle").unwrap_or("Continuous") {
                "None" => "none",
                "Double" => "double",
                "Dash" => "dashed",
                "Dot" => "dotted",
                "DashDot" => "dashDot",
                "DashDotDot" => "dashDotDot",
                "SlantDashDot" => "slantDashDot",
                _ => match weight {
                    0 => "hair",
                    2 => "medium",
                    3.. => "thick",
                    _ => "thin",
                },
            };
            let key = position.to_ascii_lowercase();
            values.insert(key.clone(), json!(line));
            if let Some(color) = attr(border, "Color").filter(|value| css_color(value)) {
                values.insert(format!("{key}Color"), json!(color));
            }
        }
        if !values.is_empty() {
            out.insert("border".into(), Value::Object(values));
        }
    }
    if let Some(locked) = child(node, "Protection").and_then(|p| attr(p, "Protected")) {
        out.insert("protection".into(), json!({"locked":flag(locked)}));
    }
    out
}

fn merge(target: &mut Map<String, Value>, values: Map<String, Value>) {
    for (key, value) in values {
        if let (Some(Value::Object(child)), Value::Object(other)) = (target.get_mut(&key), &value) {
            merge(child, other.clone());
        } else {
            target.insert(key, value);
        }
    }
}

/// Worst-case escaped JSON / owned string representation for a style clone.
pub(super) fn cost(value: &Value) -> usize {
    match value {
        Value::Object(values) => {
            64 + values
                .iter()
                .map(|(key, value)| 48 + key.len() + cost(value))
                .sum::<usize>()
        }
        Value::String(value) => 32 + value.len().saturating_mul(6),
        _ => 32,
    }
}

pub(super) fn lookup<'a>(
    node: &Element,
    registry: &'a BTreeMap<String, Value>,
) -> Result<Option<&'a Value>, String> {
    let Some(id) = attr(node, "StyleID") else {
        return Ok(None);
    };
    match registry.get(id) {
        Some(value) => Ok(Some(value)),
        None if id == "Default" => Ok(None),
        None => Err("SpreadsheetML references a missing style ID".into()),
    }
}

pub(super) fn read(
    root: &Element,
    budget: &mut super::Budget,
) -> Result<BTreeMap<String, Value>, String> {
    let mut records = BTreeMap::new();
    if let Some(styles) = child(root, "Styles") {
        for style in styles
            .children
            .iter()
            .filter(|item| item.is(super::SS, "Style"))
        {
            let id = attr(style, "ID")
                .filter(|id| !id.is_empty())
                .ok_or("SpreadsheetML style has no ID")?;
            if records.len() >= 65_536 || records.insert(id, style).is_some() {
                return Err("SpreadsheetML style ID or count is invalid".into());
            }
        }
    }
    let mut resolved = BTreeMap::new();
    for id in records.keys() {
        if resolved.contains_key(*id) {
            continue;
        }
        let mut chain = Vec::new();
        let mut seen = BTreeSet::new();
        let mut next = *id;
        let mut values = loop {
            if let Some(Value::Object(known)) = resolved.get(next) {
                break known.clone();
            }
            if !seen.insert(next) || chain.len() >= 64 {
                return Err("SpreadsheetML style parent cycle or depth limit".into());
            }
            let Some(style) = records.get(next) else {
                return Err("Missing SpreadsheetML parent style".into());
            };
            chain.push((next, *style));
            let Some(parent) = attr(style, "Parent") else {
                break Map::new();
            };
            next = parent;
        };
        for (name, style) in chain.into_iter().rev() {
            merge(&mut values, patch(style));
            let estimate = values
                .iter()
                .map(|(key, value)| 48 + key.len() + cost(value))
                .sum::<usize>();
            budget.charge(estimate.saturating_add(name.len()).saturating_add(128))?;
            resolved.insert(name.to_owned(), Value::Object(values.clone()));
        }
    }
    Ok(resolved)
}
