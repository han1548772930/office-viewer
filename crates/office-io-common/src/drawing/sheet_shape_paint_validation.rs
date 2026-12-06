//! Strict paint/source controls shared by watermark IO. This validates author
//! records; geometry evaluation remains in the existing shape engine.
use serde_json::{Map, Value};
use std::collections::BTreeSet;

fn fail(key: &str) -> String { format!("DRAWINGML_SHAPE_PAINT_INVALID: {key}") }
fn object<'a>(value: &'a Value, keys: &[&str]) -> Result<&'a Map<String, Value>, String> {
    let map = value.as_object().ok_or_else(|| fail("paint record must be an object"))?;
    if map.keys().any(|key| !keys.contains(&key.as_str())) { return Err(fail("unknown paint field")); }
    Ok(map)
}
fn field<'a>(map: &'a Map<String, Value>, key: &str) -> Result<&'a Value, String> { map.get(key).ok_or_else(|| fail(key)) }
fn number(value: &Value, min: f64, max: f64) -> Result<f64, String> {
    value.as_f64().filter(|value| value.is_finite() && *value >= min && *value <= max).ok_or_else(|| fail("paint number exceeds bounds"))
}
fn text(value: &Value, maximum: usize) -> Result<&str, String> {
    value.as_str().filter(|value| value.encode_utf16().count() <= maximum).ok_or_else(|| fail("paint text exceeds bounds"))
}
fn name(value: &Value) -> Result<&str, String> {
    let value = text(value, 1024)?; if value.trim().is_empty() { return Err(fail("empty paint name")); } Ok(value)
}
fn member(value: &Value, values: &[&str]) -> Result<(), String> {
    if !values.contains(&value.as_str().ok_or_else(|| fail("paint option type"))?) { return Err(fail("unknown paint option")); } Ok(())
}
fn numbers(map: &Map<String, Value>, keys: &[&str], min: f64, max: f64) -> Result<(), String> {
    for key in keys { if let Some(value) = map.get(*key) { number(value, min, max)?; } } Ok(())
}
fn flags(map: &Map<String, Value>, keys: &[&str]) -> Result<(), String> {
    for key in keys { if map.get(*key).is_some_and(|value| !value.is_boolean()) { return Err(fail("paint flag")); } } Ok(())
}
fn rectangle(value: &Value, partial: bool) -> Result<(), String> {
    let map = object(value, &["left", "top", "right", "bottom"])?;
    for key in ["left", "top", "right", "bottom"] { if partial && !map.contains_key(key) { continue; } number(field(map, key)?, -1e6, 1e6)?; } Ok(())
}
pub(super) fn fill(value: &Value) -> Result<(), String> {
    let map = object(value, &["kind", "color", "opacity", "gradient", "pattern", "picture"])?;
    member(field(map, "kind")?, &["none", "solid", "gradient", "pattern", "picture"])?;
    if let Some(value) = map.get("color") { text(value, 256)?; }
    if map["kind"] == "solid" { text(field(map, "color")?, 256)?; }
    numbers(map, &["opacity"], 0.0, 1.0)?;
    if let Some(value) = map.get("gradient") {
        let gradient = object(value, &["kind", "angle", "scaled", "rotateWithShape", "flip", "tileRect", "stops", "path", "focus"])?;
        flags(gradient, &["scaled", "rotateWithShape"])?;if let Some(value)=gradient.get("flip"){member(value,&["none","x","y","xy"])?;}if let Some(value)=gradient.get("tileRect"){rectangle(value,false)?;}
        member(field(gradient, "kind")?, &["linear", "radial", "angular", "diamond"])?;
        numbers(gradient, &["angle"], -1e9, 1e9)?;
        if let Some(value) = gradient.get("path") { member(value, &["circle", "rect", "shape"])?; }
        if let Some(value) = gradient.get("focus") { rectangle(value, true)?; }
        let stops = field(gradient, "stops")?.as_array().filter(|values| (2..=256).contains(&values.len())).ok_or_else(|| fail("gradient stops"))?;
        for stop in stops { let stop = object(stop, &["position", "color", "opacity"])?;
            number(field(stop, "position")?, 0.0, 1.0)?; text(field(stop, "color")?, 256)?; numbers(stop, &["opacity"], 0.0, 1.0)?; }
    } else if map["kind"] == "gradient" { return Err(fail("gradient definition missing")); }
    if let Some(value) = map.get("pattern") {
        let pattern = object(value, &["preset", "foreground", "background"])?;
        text(field(pattern, "preset")?, 128)?; for key in ["foreground", "background"] { text(field(pattern, key)?, 256)?; }
    } else if map["kind"] == "pattern" { return Err(fail("pattern definition missing")); }
    if let Some(value) = map.get("picture") {
        let picture = object(value, &["resource", "mode", "crop", "stretch", "tile", "rotateWithShape", "effects"])?;
        if let Some(value)=picture.get("effects"){super::effect_graph::validate_bitmap(value)?;}
        crate::sheet_watermark::validate_image_resource(field(picture, "resource")?)?;
        member(field(picture, "mode")?, &["stretch", "tile"])?;
        for key in ["crop", "stretch"] { if let Some(value) = picture.get(key) { rectangle(value, false)?; } }
        flags(picture, &["rotateWithShape"])?;
        if let Some(value) = picture.get("tile") {
            let tile = object(value, &["scaleX", "scaleY", "offsetX", "offsetY", "alignment", "flip", "dpi"])?;
            numbers(tile,&["dpi"],1.0,100000.0)?;if let Some(value)=tile.get("flip"){member(value,&["none","x","y","xy"])?;}
            numbers(tile, &["scaleX", "scaleY"], 0.000001, 1e9)?; numbers(tile, &["offsetX", "offsetY"], -1e9, 1e9)?;
            if let Some(value) = tile.get("alignment") { member(value, &["tl", "t", "tr", "l", "ctr", "r", "bl", "b", "br"])?; }
        }
    } else if map["kind"] == "picture" { return Err(fail("picture definition missing")); }
    Ok(())
}
fn arrow(value: &Value) -> Result<(), String> {
    let map = object(value, &["kind", "width", "length"])?;
    member(field(map, "kind")?, &["none", "triangle", "open", "diamond", "stealth", "oval"])?;
    for key in ["width", "length"] { if let Some(value) = map.get(key) { member(value, &["small", "medium", "large"])?; } } Ok(())
}
pub(super) fn stroke(value: &Value) -> Result<(), String> {
    let map = object(value, &["fill", "width", "dash", "join", "cap", "startArrow", "endArrow"])?;
    fill(field(map, "fill")?)?; number(field(map, "width")?, 0.0, 10000.0)?;
    if let Some(value) = map.get("dash") { member(value, &["solid", "roundDot", "squareDot", "dash", "dashDot", "longDash", "longDashDot", "longDashDotDot", "systemDash", "systemDashDot", "systemDashDotDot"])?; }
    if let Some(value) = map.get("join") { member(value, &["miter", "round", "bevel"])?; }
    if let Some(value) = map.get("cap") { member(value, &["flat", "round", "square"])?; }
    for key in ["startArrow", "endArrow"] { if let Some(value) = map.get(key) { arrow(value)?; } } Ok(())
}
fn rotation(value: &Value) -> Result<(), String> {
    let map = object(value, &["latitude", "longitude", "revolution"])?; numbers(map, &["latitude", "longitude", "revolution"], -1e9, 1e9)
}
pub(super) fn effects(value: &Value) -> Result<(), String> {
    let map = object(value, &["shadow", "glow", "softEdge", "reflection", "scene3d", "shape3d", "graph", "list"])?;
    if let Some(value)=map.get("graph"){super::effect_graph::validate_graph(value)?;}
    if let Some(value)=map.get("list") {let nodes=value.as_array().filter(|nodes|nodes.len()<=2).ok_or_else(||fail("effect list budget"))?;if nodes.iter().any(|node|!matches!(node["kind"].as_str(),Some("blur"|"fillOverlay"))){return Err(fail("effect list operation"));}super::effect_graph::validate_graph(&serde_json::json!({"kind":"cont","attributes":{"type":"tree"},"children":nodes}))?;}
    numbers(map, &["softEdge"], 0.0, 10000.0)?;
    if let Some(value) = map.get("shadow") {
        let shadow = object(value, &["kind", "preset", "color", "opacity", "blur", "distance", "angle", "scaleX", "scaleY", "skewX", "skewY", "rotateWithShape", "alignment"])?;
        text(field(shadow, "color")?, 256)?; number(field(shadow, "opacity")?, 0.0, 1.0)?;
        for key in ["blur", "distance"] { number(field(shadow, key)?, 0.0, 1e9)?; }
        number(field(shadow, "angle")?, -1e9, 1e9)?; numbers(shadow, &["scaleX", "scaleY", "skewX", "skewY"], -1e9, 1e9)?; flags(shadow, &["rotateWithShape"])?;
        if let Some(value) = shadow.get("kind") { member(value, &["outer", "inner", "preset"])?; }
        if let Some(value) = shadow.get("preset") { text(value, 256)?; }
        if shadow.get("kind").and_then(Value::as_str) == Some("preset") {
            let preset = field(shadow, "preset")?.as_str().and_then(|value| value.strip_prefix("shdw")).and_then(|value| value.parse::<u32>().ok());
            if !preset.is_some_and(|value| (1..=20).contains(&value)) { return Err(fail("unknown shadow preset")); }
        }
        if let Some(value) = shadow.get("alignment") { member(value, &["tl", "t", "tr", "l", "ctr", "r", "bl", "b", "br"])?; }
    }
    if let Some(value) = map.get("glow") {
        let glow = object(value, &["color", "opacity", "radius"])?; text(field(glow, "color")?, 256)?;
        number(field(glow, "opacity")?, 0.0, 1.0)?; number(field(glow, "radius")?, 0.0, 10000.0)?;
    }
    if let Some(value) = map.get("reflection") {
        let reflection = object(value, &["blur", "startAlpha", "endAlpha", "startPosition", "endPosition", "distance", "direction", "fadeDirection", "scaleX", "scaleY", "skewX", "skewY", "rotateWithShape", "alignment"])?;
        numbers(reflection, &["startAlpha", "endAlpha", "startPosition", "endPosition"], 0.0, 1.0)?;
        numbers(reflection, &["blur", "distance", "direction", "fadeDirection", "scaleX", "scaleY", "skewX", "skewY"], -1e9, 1e9)?; flags(reflection, &["rotateWithShape"])?;
        if let Some(value) = reflection.get("alignment") { member(value, &["tl", "t", "tr", "l", "ctr", "r", "bl", "b", "br"])?; }
    }
    if let Some(value) = map.get("scene3d") {
        let scene = object(value, &["camera", "light", "backdrop"])?;
        let camera = object(field(scene, "camera")?, &["preset", "fieldOfView", "zoom", "rotation"])?; name(field(camera, "preset")?)?;
        numbers(camera, &["fieldOfView", "zoom"], -1e9, 1e9)?; if let Some(value) = camera.get("rotation") { rotation(value)?; }
        let light = object(field(scene, "light")?, &["preset", "direction", "rotation"])?; name(field(light, "preset")?)?; name(field(light, "direction")?)?;
        if let Some(value) = light.get("rotation") { rotation(value)?; }
        if let Some(value) = scene.get("backdrop") {
            let backdrop = object(value, &["anchor", "normal", "up"])?;
            for key in ["anchor", "normal", "up"] { let vector = object(field(backdrop, key)?, &["x", "y", "z"])?; for key in ["x", "y", "z"] { number(field(vector, key)?, -1e9, 1e9)?; } }
        }
    }
    if let Some(value) = map.get("shape3d") {
        let shape = object(value, &["z", "depth", "contourWidth", "material", "extrusionColor", "contourColor", "topBevel", "bottomBevel"])?;
        numbers(shape, &["z", "depth", "contourWidth"], -1e9, 1e9)?;
        for key in ["material", "extrusionColor", "contourColor"] { if let Some(value) = shape.get(key) { text(value, 256)?; } }
        for key in ["topBevel", "bottomBevel"] { if let Some(value) = shape.get(key) {
            let bevel = object(value, &["preset", "width", "height"])?; if let Some(value) = bevel.get("preset") { name(value)?; } numbers(bevel, &["width", "height"], 0.0, 1e9)?;
        } }
    }
    Ok(())
}
fn coordinate(value: &Value) -> Result<(), String> {
    if value.is_number() { number(value, -1e9, 1e9)?; }
    else { let value = text(value, 128)?; if value.is_empty() || !value.bytes().all(|ch| ch.is_ascii_alphanumeric() || b"_.-".contains(&ch)) { return Err(fail("geometry coordinate")); } } Ok(())
}
pub(super) fn text_warp(value: &Value) -> Result<(), String> {
    let map = object(value, &["preset", "adjustments"])?;
    member(field(map, "preset")?, &["textNoShape","textArchDown","textArchDownPour","textArchUp","textArchUpPour","textButton","textButtonPour",
        "textCanDown","textCanUp","textCascadeDown","textCascadeUp","textChevron","textChevronInverted","textCircle","textCirclePour","textCurveDown","textCurveUp",
        "textDeflate","textDeflateBottom","textDeflateInflate","textDeflateInflateDeflate","textDeflateTop","textDoubleWave1","textFadeDown","textFadeLeft","textFadeRight","textFadeUp",
        "textInflate","textInflateBottom","textInflateTop","textPlain","textRingInside","textRingOutside","textSlantDown","textSlantUp","textStop","textTriangle","textTriangleInverted","textWave1","textWave2","textWave4"])?;
    if let Some(value) = map.get("adjustments") {
        let values = value.as_object().filter(|values| values.len() <= 1024).ok_or_else(|| fail("text warp adjustment count"))?;
        for (key, value) in values { name(&Value::String(key.clone()))?; number(value, -2147483647.0, 2147483647.0)?; }
    }
    Ok(())
}
fn geometry(value: &Value) -> Result<(), String> {
    let map = object(value, &["adjustments", "guides", "handles", "connections", "textRect", "paths"])?;
    for key in ["adjustments", "guides"] {
        let values = field(map, key)?.as_array().filter(|values| values.len() <= 10000).ok_or_else(|| fail("geometry guide count"))?;
        let mut names = BTreeSet::new();
        for value in values { let guide = object(value, &["name", "formula"])?; let id = name(field(guide, "name")?)?;
            if !names.insert(id) { return Err(fail("duplicate geometry guide")); }
            let formula = text(field(guide, "formula")?, 4096)?;
            if !["val", "+-", "*/", "+/", "?:", "abs", "min", "max", "sqrt", "mod", "sin", "cos", "tan", "at2", "cat2", "sat2", "pin"].contains(&formula.split_whitespace().next().unwrap_or("")) { return Err(fail("geometry guide operator")); }
        }
    }
    let handles = field(map, "handles")?.as_array().filter(|values| values.len() <= 1024).ok_or_else(|| fail("geometry handles"))?;
    for value in handles { let handle = object(value, &["kind", "x", "y", "xGuide", "yGuide", "radiusGuide", "angleGuide", "minX", "maxX", "minY", "maxY", "minRadius", "maxRadius", "minAngle", "maxAngle"])?;
        member(field(handle, "kind")?, &["xy", "polar"])?; coordinate(field(handle, "x")?)?; coordinate(field(handle, "y")?)?;
        for key in ["xGuide", "yGuide", "radiusGuide", "angleGuide"] { if let Some(value) = handle.get(key) { name(value)?; } }
        for key in ["minX", "maxX", "minY", "maxY", "minRadius", "maxRadius", "minAngle", "maxAngle"] { if let Some(value) = handle.get(key) { coordinate(value)?; } }
    }
    let connections = field(map, "connections")?.as_array().filter(|values| values.len() <= 1024).ok_or_else(|| fail("geometry connections"))?;
    for value in connections { let connection = object(value, &["x", "y", "angle"])?; for key in ["x", "y", "angle"] { coordinate(field(connection, key)?)?; } }
    let rect = object(field(map, "textRect")?, &["left", "top", "right", "bottom"])?; for key in ["left", "top", "right", "bottom"] { coordinate(field(rect, key)?)?; }
    let paths = field(map, "paths")?.as_array().filter(|values| !values.is_empty() && values.len() <= 1024).ok_or_else(|| fail("geometry path count"))?;
    let mut count = 0usize;
    for value in paths { let path = object(value, &["width", "height", "fill", "stroke", "extrusion", "commands"])?;
        numbers(path, &["width", "height"], 0.000001, 1e9)?; flags(path, &["stroke", "extrusion"])?;
        if let Some(value) = path.get("fill") { member(value, &["none", "norm", "lighten", "lightenLess", "darken", "darkenLess", "evenodd"])?; }
        let commands = field(path, "commands")?.as_array().ok_or_else(|| fail("geometry commands"))?; count = count.saturating_add(commands.len());
        if count > 100000 { return Err(fail("geometry command budget")); }
        for value in commands { let command = object(value, &["kind", "values"])?; let expected = match field(command, "kind")?.as_str() {
            Some("move" | "line") => 2, Some("quadratic" | "arc") => 4, Some("cubic") => 6, Some("close") => 0, _ => return Err(fail("geometry command kind")) };
            let values = field(command, "values")?.as_array().filter(|values| values.len() == expected).ok_or_else(|| fail("geometry command arity"))?;
            for value in values { coordinate(value)?; }
        }
    }
    Ok(())
}
fn source(value: &Value) -> Result<(), String> {
    let kind = value.get("kind").and_then(Value::as_str).ok_or_else(|| fail("geometry source kind"))?;
    let map = object(value, match kind { "preset" => &["kind", "preset", "adjustments"], "custom" => &["kind", "geometry", "adjustments"], "path" => &["kind", "path", "viewBox"], _ => return Err(fail("geometry source kind")) })?;
    match kind {
        "preset" => { name(field(map, "preset")?)?; },
        "custom" => geometry(field(map, "geometry")?)?,
        _ => { text(field(map, "path")?, 1000000)?; let rect = object(field(map, "viewBox")?, &["left", "top", "width", "height"])?;
            for key in ["left", "top"] { number(field(rect, key)?, -1e9, 1e9)?; } for key in ["width", "height"] { number(field(rect, key)?, 0.000001, 1e9)?; } }
    }
    if let Some(value) = map.get("adjustments") { let values = value.as_object().filter(|values| values.len() <= 1024).ok_or_else(|| fail("geometry adjustment count"))?;
        for (key, value) in values { name(&Value::String(key.clone()))?; number(value, -2147483647.0, 2147483647.0)?; } }
    Ok(())
}
pub(super) fn validate(value: &Value, allow_source: bool) -> Result<(), String> {
    // Bound the tree before the serializer or schema traversal can recurse.
    let mut pending = vec![(value, 0usize)]; let mut visited = 0usize;
    while let Some((value, depth)) = pending.pop() {
        visited += 1;
        if depth > 32 || visited > 100_000 { return Err(fail("paint structure depth/node budget")); }
        let children = match value { Value::Array(values) => values.len(), Value::Object(values) => values.len(), _ => 0 };
        if visited + pending.len() + children > 100_000 { return Err(fail("paint structure depth/node budget")); }
        match value {
            Value::Array(values) => pending.extend(values.iter().map(|value| (value, depth + 1))),
            Value::Object(values) => pending.extend(values.values().map(|value| (value, depth + 1))), _ => {}
        }
    }
    crate::sheet_watermark::serialized_budget(value, 16 * 1024 * 1024)?;
    let map = object(value, if allow_source { &["source", "fill", "stroke", "effects"] } else { &["fill", "stroke", "effects"] })?;
    if let Some(value) = map.get("source") { source(value)?; }
    if let Some(value) = map.get("fill") { fill(value)?; }
    if let Some(value) = map.get("stroke") { stroke(value)?; }
    if let Some(value) = map.get("effects") { effects(value)?; }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    #[test]
    fn bounds_structure_before_serializing_or_resolving_fields() {
        let mut value = Value::Null;
        for _ in 0..34 { value = json!({"child":value}); }
        assert!(validate(&value, false).unwrap_err().contains("depth/node"));
        assert!(validate(&Value::Array(vec![Value::Null; 100_001]), false).unwrap_err().contains("depth/node"));
    }
    #[test]
    fn preserves_gradient_controls_and_rejects_unknown_and_invalid_stops() {
        let mut value = json!({"fill":{"kind":"gradient","gradient":{"kind":"linear","angle":45,
            "stops":[{"position":0,"color":"#000000"},{"position":1,"color":"#ffffff","opacity":0.5}]}}});
        validate(&value, false).unwrap();
        value["fill"]["gradient"]["stops"][1]["position"] = json!(1.1);
        assert!(validate(&value, false).is_err());
        assert!(validate(&json!({"effects":{"placeholder":true}}), false).is_err());
        assert!(validate(&json!({"source":{"kind":"preset","preset":"ellipse"}}), false).is_err());
        validate(&json!({"source":{"kind":"preset","preset":"ellipse"}}), true).unwrap();
    }
}
