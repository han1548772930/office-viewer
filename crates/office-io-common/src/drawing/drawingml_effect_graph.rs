//! Shared DrawingML effect graph carrier. The v1 JSON schema is also read by
//! TypeScript; units are pixels/degrees/ratios at this boundary.
use super::{Node, Value, json, BTreeMap};
use crate::sheet_shape::Resource;
use std::collections::{BTreeSet, HashSet};
use std::sync::OnceLock;

const SPECIAL: [&str; 4] = ["fill", "line", "fillLine", "children"];
const BITMAP: [&str; 17] = ["alphaBiLevel", "alphaCeiling", "alphaFloor", "alphaInv", "alphaMod", "alphaModFix", "alphaRepl", "biLevel", "blur", "clrChange", "clrRepl", "duotone", "fillOverlay", "grayscl", "hsl", "lum", "tint"];
fn fail(detail: &str) -> String { format!("DRAWINGML_EFFECT_INVALID: {detail}") }
fn schema() -> &'static Value {
    static VALUE: OnceLock<Value> = OnceLock::new();
    VALUE.get_or_init(|| serde_json::from_str(include_str!("../../../../schemas/drawingml-effects-v1.json")).expect("checked-in DrawingML effect schema"))
}
fn spec(kind: &str) -> Result<&'static Value, String> { schema()["operations"].get(kind).ok_or_else(|| fail("unknown effect")) }
fn object<'a>(value: &'a Value, allowed: &[&str]) -> Result<&'a serde_json::Map<String, Value>, String> {
    let map = value.as_object().ok_or_else(|| fail("effect object"))?;
    if map.keys().any(|key| !allowed.contains(&key.as_str())) { return Err(fail("unknown effect field")); } Ok(map)
}
fn named(value: &Value) -> Result<&str, String> { value.as_str().filter(|value| !value.trim().is_empty() && value.encode_utf16().count() <= 1024 && !value.chars().any(|ch| ch.is_control())).ok_or_else(|| fail("invalid effect name")) }
fn validate_node<'a>(value: &'a Value, depth: usize, count: &mut usize, names: &mut BTreeSet<&'a str>) -> Result<(), String> {
    *count += 1; if depth > 24 || *count > 256 { return Err(fail("effect depth/node budget")); }
    let map = object(value, &["kind", "attributes", "colors", "fill", "children"])?;
    let kind = map.get("kind").and_then(Value::as_str).ok_or_else(|| fail("effect kind"))?;
    let spec = spec(kind)?; let fields = spec["fields"].as_object().ok_or_else(|| fail("effect schema fields"))?;
    let attrs = map.get("attributes").and_then(Value::as_object).ok_or_else(|| fail("effect attributes"))?;
    if attrs.keys().any(|key| !fields.contains_key(key)) { return Err(fail("unknown effect attribute")); }
    for (key, rule) in fields {
        let Some(value) = attrs.get(key) else { if rule["required"] == true { return Err(fail("required effect attribute")); } continue; };
        match rule["kind"].as_str() {
            Some("number") => { if !value.as_f64().is_some_and(|number| number.is_finite() && number >= rule["min"].as_f64().unwrap() && number <= rule["max"].as_f64().unwrap()) { return Err(fail("effect number bounds")); } },
            Some("boolean") => { if !value.is_boolean() { return Err(fail("effect boolean")); } },
            Some("enum") => { if !value.is_string() || !rule["values"].as_array().unwrap().contains(value) { return Err(fail("effect enum")); } },
            Some("name") => { named(value)?; }, _ => return Err(fail("effect schema kind")),
        }
    }
    if kind == "cont" { if let Some(value) = attrs.get("name") { let name = named(value)?; if SPECIAL.contains(&name) || !names.insert(name) { return Err(fail("duplicate or reserved effect name")); } } }
    if let Some(bounds) = spec.get("colors").and_then(Value::as_array) {
        let colors = map.get("colors").and_then(Value::as_array);
        if map.contains_key("colors") && colors.is_none() || colors.map_or(0, Vec::len) < bounds[0].as_u64().unwrap() as usize || colors.map_or(0, Vec::len) > bounds[1].as_u64().unwrap() as usize { return Err(fail("effect color count")); }
        for color in colors.into_iter().flatten() { let color = object(color, &["color", "opacity"])?;
            let text = color.get("color").and_then(Value::as_str).filter(|value| value.encode_utf16().count() <= 256).ok_or_else(|| fail("effect color"))?;
            crate::chart_color::rgba(text)?;
            if !color.get("opacity").and_then(Value::as_f64).is_some_and(|value| (0.0..=1.0).contains(&value)) { return Err(fail("effect opacity")); }
        }
    } else if map.contains_key("colors") { return Err(fail("unexpected effect colors")); }
    if spec["fill"] == true { super::validation::fill(map.get("fill").ok_or_else(|| fail("effect fill"))?)?; }
    else if map.contains_key("fill") { return Err(fail("unexpected effect fill")); }
    if let Some(children) = spec["children"].as_str() {
        let children_values = map.get("children").and_then(Value::as_array).ok_or_else(|| fail("effect children"))?;
        if children == "one" && (children_values.len() != 1 || children_values[0]["kind"] != "cont") { return Err(fail("effect needs one container")); }
        for child in children_values { validate_node(child, depth + 1, count, names)?; }
    } else if map.contains_key("children") { return Err(fail("unexpected effect children")); }
    Ok(())
}
/// Compile data dependencies, including the implicit previous effect in tree
/// containers. Forward references cannot bypass cycle validation.
pub(super) fn validate_graph(value: &Value) -> Result<(), String> {
    let mut names = BTreeSet::new(); validate_node(value, 0, &mut 0, &mut names)?;
    if value["kind"] != "cont" { return Err(fail("effect root container")); }
    let mut edges = vec![Vec::<usize>::new()]; let mut names = BTreeMap::<String, usize>::new(); let mut refs = Vec::new();
    fn compile(node: &Value, input: usize, edges: &mut Vec<Vec<usize>>, names: &mut BTreeMap<String, usize>, refs: &mut Vec<(usize, String)>) -> usize {
        let id = edges.len(); edges.push(Vec::new()); let kind = node["kind"].as_str().unwrap();
        if kind == "cont" {
            if let Some(name) = node["attributes"]["name"].as_str() { names.insert(name.into(), id); }
            let tree = node["attributes"]["type"] == "tree"; let mut prior = input; let mut children = Vec::new();
            for child in node["children"].as_array().unwrap() { let child = compile(child, if tree { prior } else { input }, edges, names, refs); prior = child; children.push(child); }
            edges[id] = if children.is_empty() { vec![input] } else if tree { vec![prior] } else { children };
        } else if kind == "effect" {
            let name = node["attributes"]["ref"].as_str().unwrap(); if SPECIAL.contains(&name) { edges[id] = vec![0]; } else { refs.push((id, name.into())); }
        } else {
            edges[id] = vec![input]; for child in node["children"].as_array().into_iter().flatten() { let child = compile(child, input, edges, names, refs); edges[id].push(child); }
        } id
    }
    compile(value, 0, &mut edges, &mut names, &mut refs);
    for (id, name) in refs { edges[id] = vec![*names.get(&name).ok_or_else(|| fail("missing effect reference"))?]; }
    fn visit(id: usize, edges: &[Vec<usize>], pending: &mut HashSet<usize>, done: &mut HashSet<usize>) -> Result<(), String> {
        if pending.contains(&id) { return Err(fail("effect reference/input cycle")); } if done.contains(&id) { return Ok(()); }
        pending.insert(id); for child in &edges[id] { visit(*child, edges, pending, done)?; } pending.remove(&id); done.insert(id); Ok(())
    }
    let mut done = HashSet::new(); for id in 0..edges.len() { visit(id, &edges, &mut HashSet::new(), &mut done)?; } Ok(())
}
pub(super) fn validate_bitmap(value: &Value) -> Result<(), String> {
    validate_graph(value)?;
    if value["attributes"]["type"] != "tree" || value["attributes"].get("name").is_some() || value["children"].as_array().unwrap().iter().any(|node| !BITMAP.contains(&node["kind"].as_str().unwrap())) { return Err(fail("bitmap effect list carrier")); } Ok(())
}
fn coordinate(value: &str) -> Result<f64, String> {
    let factor = [("mm", 96.0 / 25.4), ("cm", 96.0 / 2.54), ("in", 96.0), ("pt", 96.0 / 72.0), ("pc", 16.0), ("pi", 16.0)].into_iter().find_map(|(unit, factor)| value.strip_suffix(unit).map(|text| (text, factor))).unwrap_or((value, 1.0 / 9525.0));
    factor.0.parse::<f64>().ok().map(|value| value * factor.1).filter(|value| value.is_finite()).ok_or_else(|| fail("effect coordinate"))
}
fn read_node(node: &Node, palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>, depth: usize, count: &mut usize) -> Result<Value, String> {
    *count += 1; if depth > 24 || *count > 256 { return Err(fail("effect XML budget")); }
    let kind = if super::is(node, "effectDag") { "cont" } else { node.name.as_str() };
    if !super::is(node, &node.name) { return Err(fail("effect namespace")); }
    let definition = spec(kind)?; let fields = definition["fields"].as_object().unwrap(); let mut attributes = json!({});
    for (namespace, attrs) in &node.expanded_attrs {
        if !namespace.is_empty() && namespace != crate::drawingml_color::WORD14_NS { return Err(fail("foreign effect attribute")); }
        for key in attrs.keys() { if !fields.contains_key(key) { return Err(fail("unknown native effect attribute")); } }
    }
    for (key, rule) in fields { let Some(value) = super::attr(node, key)? else { continue; };
        attributes[key] = match rule["kind"].as_str() {
            Some("boolean") => json!(super::flag(node, key, false)?),
            Some("number") => json!(match rule["unit"].as_str() { Some("emu") => coordinate(value)?, Some("angle") => super::number(node, key, 0.0)? / 60000.0, Some("percent") => super::percent(node, key, 0.0)?, _ => super::number(node, key, 0.0)? }),
            _ => json!(value),
        };
    }
    let mut result = json!({"kind":kind,"attributes":attributes});
    if definition.get("children").is_some() { result["children"] = json!(node.children.iter().map(|child| read_node(child, palette, media, depth + 1, count)).collect::<Result<Vec<_>, _>>()?); }
    else if definition["fill"] == true { result["fill"] = super::fill(node, palette, media)?.ok_or_else(|| fail("native effect fill"))?; }
    else if definition.get("colors").is_some() {
        let containers = definition["colorNames"].as_array(); let mut colors = Vec::new();
        for (index, color) in node.children.iter().enumerate() {
            let resolved = if let Some(containers) = containers {
                if containers.get(index).and_then(Value::as_str).is_none_or(|name| !super::is(color, name)) { return Err(fail("native effect color order")); } super::color(color, palette)?
            } else { crate::drawingml_color::resolve_color(color, |key| palette.get(key).map(String::as_str))? };
            colors.push(json!({"color":resolved.0,"opacity":resolved.1}));
        } if !colors.is_empty() { result["colors"] = json!(colors); }
    } else if !node.children.is_empty() { return Err(fail("unexpected native effect content")); }
    Ok(result)
}
pub(super) fn read_graph(node: &Node, palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>) -> Result<Value, String> {
    let value = read_node(node, palette, media, 0, &mut 0)?; validate_graph(&value)?; Ok(value)
}
pub(super) fn read_effect(node: &Node, palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>) -> Result<Value, String> {
    let value = read_node(node, palette, media, 0, &mut 0)?; validate_graph(&json!({"kind":"cont","attributes":{"type":"tree"},"children":[value.clone()]}))?; Ok(value)
}
pub(super) fn read_bitmap(node: &Node, palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>) -> Result<Option<Value>, String> {
    if node.children.is_empty() { return Ok(None); }
    let mut count = 0; let children = node.children.iter().map(|node| read_node(node, palette, media, 1, &mut count)).collect::<Result<Vec<_>, _>>()?;
    let value = json!({"kind":"cont","attributes":{"type":"tree"},"children":children}); validate_bitmap(&value)?; Ok(Some(value))
}
fn write_node(value: &Value, resources: &mut Vec<Resource>, root: bool) -> Result<String, String> {
    let kind = value["kind"].as_str().ok_or_else(|| fail("effect write kind"))?; let definition = spec(kind)?; let tag = if root { "effectDag" } else { kind };
    let mut output = format!("<a:{tag}");
    for (key, value) in value["attributes"].as_object().ok_or_else(|| fail("effect write attributes"))? {
        let rule = &definition["fields"][key]; let text = match value {
            Value::Bool(value) => u8::from(*value).to_string(), Value::String(value) => crate::conditional_format_xml::escape(value),
            Value::Number(value) => { let number = value.as_f64().ok_or_else(|| fail("effect write number"))?;
                match rule["unit"].as_str() { Some("emu") => crate::sheet_shape::emu(number)?.to_string(), Some("angle") => (number * 60000.0).round().to_string(), Some("percent") => (number * 100000.0).round().to_string(), _ => number.to_string() }
            }, _ => return Err(fail("effect write attribute")),
        }; output.push_str(&format!(" {key}=\"{text}\""));
    }
    output.push('>');
    for (index, color) in value["colors"].as_array().into_iter().flatten().enumerate() {
        let color = crate::sheet_shape::paint::color(color["color"].as_str().ok_or_else(|| fail("effect color"))?, color["opacity"].as_f64().ok_or_else(|| fail("effect opacity"))?)?;
        if let Some(name) = definition["colorNames"].get(index).and_then(Value::as_str) { output.push_str(&format!("<a:{name}>{color}</a:{name}>")); } else { output.push_str(&color); }
    }
    if let Some(fill) = value.get("fill") { output.push_str(&crate::sheet_shape::paint::fill(fill, resources)?); }
    for child in value["children"].as_array().into_iter().flatten() { output.push_str(&write_node(child, resources, false)?); }
    output.push_str(&format!("</a:{tag}>")); Ok(output)
}
pub(super) fn write_graph(value: &Value, resources: &mut Vec<Resource>) -> Result<String, String> { validate_graph(value)?; write_node(value, resources, true) }
pub(super) fn write_bitmap(value: &Value, resources: &mut Vec<Resource>) -> Result<String, String> {
    validate_bitmap(value)?; value["children"].as_array().unwrap().iter().map(|node| write_node(node, resources, false)).collect::<Result<Vec<_>, _>>().map(|nodes| nodes.concat())
}
pub(super) fn write_effect(value: &Value, resources: &mut Vec<Resource>) -> Result<String, String> {
    validate_graph(&json!({"kind":"cont","attributes":{"type":"tree"},"children":[value.clone()]}))?; write_node(value, resources, false)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn rejects_forward_reference_with_cyclic_tree_input() {
        let graph = json!({"kind":"cont","attributes":{"type":"tree"},"children":[
            {"kind":"effect","attributes":{"ref":"later"}},
            {"kind":"cont","attributes":{"name":"later","type":"tree"},"children":[{"kind":"blur","attributes":{"rad":1}}]}
        ]}); assert!(validate_graph(&graph).unwrap_err().contains("cycle"));
    }
    #[test]
    fn accepts_forward_sibling_and_rejects_missing_reserved_and_duplicate_names() {
        let mut graph = json!({"kind":"cont","attributes":{"type":"sib"},"children":[
            {"kind":"effect","attributes":{"ref":"later"}},
            {"kind":"cont","attributes":{"name":"later","type":"tree"},"children":[{"kind":"lum","attributes":{"bright":0.2}}]}
        ]}); validate_graph(&graph).unwrap(); graph["children"][0]["attributes"]["ref"] = json!("missing"); assert!(validate_graph(&graph).is_err());
        graph["children"][1]["attributes"]["name"] = json!("fill"); assert!(validate_graph(&graph).is_err());
    }
    #[test]
    fn writes_normalized_units_and_color_alpha_without_dropping_fill_resources() {
        let graph = json!({"kind":"cont","attributes":{"type":"tree"},"children":[
            {"kind":"glow","attributes":{"rad":2},"colors":[{"color":"#123456","opacity":0.5}]}
        ]}); let output = write_graph(&graph, &mut Vec::new()).unwrap();
        assert!(output.contains("rad=\"19050\"")); assert!(output.contains("val=\"50000\"")); assert!(output.contains("<a:effectDag"));
    }
}
