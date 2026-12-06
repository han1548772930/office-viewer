//! Adapt native watermark paint to the same shape/glyph controls as the
//! editable Canvas renderer. Media stays owned by the importing OPC part.
use super::*;
use office_io_common::drawingml_shape_paint as adapter;

pub(super) fn shape(properties: &Node, palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>) -> Result<Option<Value>, String> {
    let mut result = json!({});
    if let Some(source) = adapter::geometry(properties)? {
        let plain_rect = source["kind"] == "preset" && source["preset"] == "rect"
            && source["adjustments"].as_object().is_none_or(|values| values.is_empty());
        if !plain_rect { result["source"] = source; }
    }
    if let Some(fill) = adapter::fill(properties, palette, media)? { if fill["kind"] != "none" { result["fill"] = fill; } }
    if let Some(stroke) = adapter::stroke(properties, palette, media)? {
        if stroke["width"].as_f64().is_some_and(|width| width > 0.0) && stroke["fill"]["kind"] != "none" { result["stroke"] = stroke; }
    }
    if let Some(effects) = adapter::effects_with_media(properties, palette, media)? { result["effects"] = effects; }
    adapter::validate(&result, true)?;
    Ok(result.as_object().is_some_and(|value| !value.is_empty()).then_some(result))
}

pub(super) fn text(properties: &Node, fallback: &(String, f64), palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>) -> Result<Option<Value>, String> {
    let mut carrier = properties.clone();
    let fills = properties.children.iter().filter(|node| node.namespace.as_deref() == Some(WORD14) && node.name == "textFill").collect::<Vec<_>>();
    if fills.len() > 1 { return Err(invalid("drawingTextAmbiguousFillOwner")); }
    if let Some(fill) = fills.first() {
        carrier.children.retain(|node| !(node.namespace.as_deref() == Some(WORD14) && node.name == "textFill"));
        carrier.children.extend(fill.children.iter().cloned());
    }
    let fill = adapter::fill(&carrier, palette, media)?;
    let stroke = adapter::stroke(&carrier, palette, media)?.filter(|value|
        value["width"].as_f64().is_some_and(|width| width > 0.0) && value["fill"]["kind"] != "none");
    let effects = adapter::effects_with_media(&carrier, palette, media)?;
    if !fill.as_ref().is_some_and(|value| !matches!(value["kind"].as_str(), Some("none" | "solid"))) && stroke.is_none() && effects.is_none() { return Ok(None); }
    let mut result = json!({"fill":fill.unwrap_or_else(|| json!({"kind":"solid","color":fallback.0,"opacity":fallback.1}))});
    if let Some(stroke) = stroke { result["stroke"] = stroke; }
    if let Some(effects) = effects { result["effects"] = effects; }
    adapter::validate(&result, false)?;
    Ok(Some(result))
}
