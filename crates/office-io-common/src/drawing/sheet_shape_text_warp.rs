//! The DrawingML text-warp envelope used by both Word and spreadsheet shapes.

use std::fmt::Write as _;

use serde_json::{Map, Value, json};

use super::native;
use crate::conditional_format_xml::{self as xml, Element};
use crate::drawingml_shape_paint;

pub(super) fn read(node: &Element) -> Result<Value, String> {
    let preset = node
        .attribute_ns("", "prst")
        .ok_or("Missing text-warp preset")?;
    let mut warp = json!({"preset":preset});
    if let Some(adjustments) = native::child(node, "avLst") {
        if adjustments.children.len() > 1024 {
            return Err("Too many text-warp adjustments".into());
        }
        let mut values = Map::new();
        for guide in &adjustments.children {
            if !native::main(guide, "gd") {
                return Err("Unknown text-warp guide".into());
            }
            let name = guide
                .attribute_ns("", "name")
                .ok_or("Missing text-warp guide name")?;
            let formula = guide
                .attribute_ns("", "fmla")
                .ok_or("Missing text-warp guide formula")?;
            let mut tokens = formula.split_ascii_whitespace();
            let (Some("val"), Some(value), None) = (tokens.next(), tokens.next(), tokens.next())
            else {
                return Err("Unsupported text-warp guide formula".into());
            };
            let value = value
                .parse::<i32>()
                .map_err(|_| "Invalid text-warp guide value")?;
            if values.insert(name.to_owned(), json!(value)).is_some() {
                return Err("Duplicate text-warp adjustment".into());
            }
        }
        if !values.is_empty() {
            warp["adjustments"] = Value::Object(values);
        }
    }
    drawingml_shape_paint::validate_text_warp(&warp)?;
    Ok(warp)
}

pub(super) fn write(warp: &Value) -> Result<String, String> {
    drawingml_shape_paint::validate_text_warp(warp)?;
    let preset = warp["preset"].as_str().ok_or("Missing text-warp preset")?;
    let mut output = format!("<a:prstTxWarp prst=\"{}\"><a:avLst>", xml::escape(preset));
    if let Some(values) = warp.get("adjustments").and_then(Value::as_object) {
        for (name, value) in values {
            let value = value.as_f64().ok_or("Invalid text-warp adjustment")?;
            write!(
                output,
                "<a:gd name=\"{}\" fmla=\"val {:.0}\"/>",
                xml::escape(name),
                value.round()
            )
            .map_err(|error| error.to_string())?;
        }
    }
    output.push_str("</a:avLst></a:prstTxWarp>");
    Ok(output)
}
