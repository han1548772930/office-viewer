//! Project directly authored floating-table positions while retaining the raw tblPr.

use office_io_common::chart_xml::Node;
use serde_json::Value;
use serde_json::json;

use super::word_attribute;
use super::word_child;

fn measure(value: Option<&str>) -> Option<f64> {
    let value = value?.trim();
    let units = [
        ("mm", 96.0 / 25.4),
        ("cm", 96.0 / 2.54),
        ("in", 96.0),
        ("pt", 96.0 / 72.0),
        ("pc", 16.0),
        ("pi", 16.0),
    ];
    let px = if let Some((number, factor)) = units
        .into_iter()
        .find_map(|(unit, factor)| value.strip_suffix(unit).map(|number| (number, factor)))
    {
        number.parse::<f64>().ok()? * factor
    } else {
        f64::from(value.parse::<i32>().ok()?) / 15.0
    };
    (px.is_finite() && px.abs() <= f64::from(i32::MAX) / 15.0).then_some(px)
}

fn anchor<'a>(value: Option<&'a str>, fallback: &'a str) -> &'a str {
    match value {
        Some(value @ ("text" | "margin" | "page")) => value,
        _ => fallback,
    }
}

pub(super) fn read(properties: &Node) -> Option<Value> {
    let positioning = word_child(properties, "tblpPr")?;
    let attribute = |name| word_attribute(positioning, name);
    let x_value = attribute("tblpX");
    let y_value = attribute("tblpY");
    // ONLYOFFICE core 17bd0351, TableProperty.cpp CTblPPr::PrepareAfterRead.
    // Old signed positions used reserved twip values for alignment.
    let horizontal_align = attribute("tblpXSpec")
        .filter(|value| matches!(*value, "left" | "center" | "right" | "inside" | "outside"))
        .or_else(|| match x_value.unwrap_or("0").parse::<i32>().ok()? {
            0 => Some("left"),
            -4 => Some("center"),
            -8 => Some("right"),
            -12 => Some("inside"),
            -16 => Some("outside"),
            _ => None,
        });
    let vertical_align = attribute("tblpYSpec")
        .filter(|value| matches!(*value, "top" | "center" | "bottom" | "inside" | "outside"))
        .or_else(|| match y_value?.parse::<i32>().ok()? {
            -4 => Some("top"),
            -8 => Some("center"),
            -12 => Some("bottom"),
            -16 => Some("inside"),
            -20 => Some("outside"),
            _ => None,
        });
    let horizontal_anchor = anchor(attribute("horzAnchor"), "text");
    // CTblPPr treats zero without a vertical alignment as the text origin.
    let zero_origin = vertical_align.is_none()
        && y_value.is_none_or(|value| value.parse::<i32>().ok() == Some(0));
    let vertical_anchor = anchor(
        attribute("vertAnchor"),
        if zero_origin { "text" } else { "margin" },
    );
    let axis = |anchor, align, offset| match align {
        Some(align) => json!({ "anchor": anchor, "align": align }),
        None => json!({ "anchor": anchor, "offset": measure(offset).unwrap_or(0.0) }),
    };
    let distance = |name| {
        measure(attribute(name))
            .filter(|value| *value >= 0.0)
            .unwrap_or(0.0)
    };
    let allow_overlap = word_child(properties, "tblOverlap")
        .and_then(|node| word_attribute(node, "val"))
        != Some("never");
    Some(json!({
        "horizontal": axis(horizontal_anchor, horizontal_align, x_value),
        "vertical": axis(vertical_anchor, vertical_align, y_value),
        "distances": { "top": distance("topFromText"), "right": distance("rightFromText"),
            "bottom": distance("bottomFromText"), "left": distance("leftFromText") },
        "allowOverlap": allow_overlap,
    }))
}
