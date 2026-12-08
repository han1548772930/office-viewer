//! Separate field instructions from mutable caches during projection inversion.
//! Authored fields are emitted from the current package, including their caches.

use std::collections::BTreeMap;

use crate::conditional_format_xml::{Content, Element};

use super::mapping::{WORD, changed};
use super::markup;

const INTERNAL: &str = "urn:office-studio:watermark-inverse-field";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const PICTURE: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";

pub(super) type Retained = BTreeMap<String, Vec<Vec<Element>>>;

fn marker(node: &Element) -> Option<&str> {
    if !node.is(WORD, "r") {
        return None;
    }
    let content = node
        .children
        .iter()
        .filter(|child| !child.is(WORD, "rPr"))
        .collect::<Vec<_>>();
    match content.as_slice() {
        [child] if child.is(WORD, "fldChar") => child.attribute_ns(WORD, "fldCharType"),
        _ => None,
    }
}

fn normalize_drawing(node: &mut Element) {
    if node.is(DRAWING, "docPr") || node.is(PICTURE, "cNvPr") {
        node.remove_attr("id");
        if node
            .attribute_ns("", "name")
            .is_some_and(|name| name.starts_with("Office Studio Author Watermark "))
        {
            node.set_attr("name", "Office Studio Author Watermark");
        }
    }
    for child in &mut node.children {
        normalize_drawing(child);
    }
}

fn instruction(node: &Element) -> Result<String, String> {
    if node.is(INTERNAL, "field") {
        return Ok(format!(
            "[{}]",
            node.attribute_ns("", "code").unwrap_or_default()
        ));
    }
    if node.is(WORD, "r") {
        let mut text = String::new();
        for child in &node.children {
            if child.is(WORD, "instrText") {
                text.push_str(&child.text);
            } else if !child.is(WORD, "rPr") {
                return Err(changed("unsupported field instruction content"));
            }
        }
        return Ok(text);
    }
    Err(changed("unsupported field instruction wrapper"))
}

fn drawings(node: &Element, output: &mut Vec<Element>) {
    if node.is(WORD, "drawing") {
        output.push(node.clone());
        return;
    }
    for child in &node.children {
        drawings(child, output);
    }
}

fn empty_or_picture(node: &Element) -> bool {
    if node.is(WORD, "drawing") {
        return true;
    }
    if node.namespace != WORD || !matches!(node.name.as_str(), "r" | "rPr" | "noProof" | "t") {
        return false;
    }
    node.text.trim().is_empty() && node.children.iter().all(empty_or_picture)
}

fn parse_field(
    nodes: &[Element],
    at: &mut usize,
    retained: &mut Retained,
) -> Result<Element, String> {
    let start = *at;
    let begin = &nodes[*at];
    let properties = begin
        .children
        .iter()
        .find(|node| node.is(WORD, "fldChar"))
        .ok_or_else(|| changed("field begin"))?;
    let mut field = Element::new(INTERNAL, "field");
    let lock = properties.attribute_ns(WORD, "fldLock").unwrap_or("0");
    field.set_attr(
        "lock",
        match lock {
            "0" | "false" | "off" => "0",
            "1" | "true" | "on" => "1",
            _ => return Err(changed("field lock")),
        },
    );
    let mut code = String::new();
    let mut instruction_nodes = Vec::new();
    let mut result = Vec::new();
    let mut separated = false;
    *at += 1;
    loop {
        let node = nodes
            .get(*at)
            .ok_or_else(|| changed("unterminated native field"))?;
        match marker(node) {
            Some("end") => {
                *at += 1;
                break;
            }
            Some("separate") if !separated => {
                separated = true;
                *at += 1;
            }
            Some("begin") => {
                let nested = parse_field(nodes, at, retained)?;
                if separated {
                    result.push(nested);
                } else {
                    code.push_str(&instruction(&nested)?);
                    instruction_nodes.push(nested);
                }
            }
            Some(_) => return Err(changed("malformed native field sequence")),
            None => {
                if separated {
                    result.push(node.clone());
                } else {
                    code.push_str(&instruction(node)?);
                    instruction_nodes.push(node.clone());
                }
                *at += 1;
            }
        }
    }
    field.set_attr("code", &code);
    let generated = code.trim_start().starts_with("IF ")
        && code.contains("PAGEREF _OfficeWatermarkPage_")
        && code.contains("INCLUDEPICTURE \"urn:office-studio:watermark-picture:");
    if code
        .trim_start()
        .starts_with("INCLUDEPICTURE \"urn:office-studio:watermark-picture:")
    {
        if field.attribute_ns("", "lock") != Some("1") {
            return Err(changed("unlocked generated picture field"));
        }
        for node in &result {
            drawings(node, &mut field.children);
        }
        if field.children.len() != 1 {
            return Err(changed("generated picture cache count"));
        }
        field.content = (0..field.children.len()).map(Content::Child).collect();
        normalize_drawing(&mut field.children[0]);
    } else if generated {
        let mut pictures = Vec::new();
        for node in &instruction_nodes {
            drawings(node, &mut pictures);
        }
        if pictures.len() != 1 || !result.iter().all(empty_or_picture) {
            return Err(changed("generated conditional picture cache"));
        }
        let mut caches = Vec::new();
        for node in &result {
            drawings(node, &mut caches);
        }
        // Comparison of every cached picture with its locked native input is
        // completed after relationship IDs and stacking ranks are resolved.
        let mut image = pictures.remove(0);
        normalize_drawing(&mut image);
        field.push(image);
        for mut cache in caches {
            normalize_drawing(&mut cache);
            let mut wrapper = Element::new(INTERNAL, "cache");
            wrapper.push(cache);
            field.push(wrapper);
        }
    }
    let key = format!(
        "{}:{code}",
        field.attribute_ns("", "lock").unwrap_or_default()
    );
    retained
        .entry(key)
        .or_default()
        .push(nodes[start..*at].to_vec());
    Ok(field)
}

pub(super) fn prepare(node: &mut Element, retained: &mut Retained) -> Result<(), String> {
    if node.is(WORD, "fldSimple") {
        if !markup::plain_container(node, &[(WORD, "instr"), (WORD, "dirty"), (WORD, "fldLock")]) {
            return Err(changed("unknown simple field metadata"));
        }
        let code = node
            .attribute_ns(WORD, "instr")
            .ok_or_else(|| changed("simple field instruction"))?;
        let lock = match node.attribute_ns(WORD, "fldLock") {
            None | Some("0" | "false" | "off") => "0",
            Some("1" | "true" | "on") => "1",
            _ => return Err(changed("simple field lock")),
        };
        if code.contains("urn:office-studio:watermark-picture:") {
            return Err(changed(
                "generated simple field has no verified picture proof",
            ));
        }
        let mut field = Element::new(INTERNAL, "field");
        field.set_attr("code", code);
        field.set_attr("lock", lock);
        retained
            .entry(format!("{lock}:{code}"))
            .or_default()
            .push(vec![node.clone()]);
        *node = field;
        return Ok(());
    }
    for child in &mut node.children {
        prepare(child, retained)?;
    }
    if !node
        .children
        .iter()
        .any(|child| marker(child) == Some("begin"))
    {
        return Ok(());
    }
    if node
        .content
        .iter()
        .any(|item| !matches!(item, Content::Child(_) | Content::Text(_)))
        || !node.text.trim().is_empty()
    {
        return Err(changed("mixed native field container"));
    }
    let old = std::mem::take(&mut node.children);
    node.content.clear();
    let mut at = 0;
    while at < old.len() {
        if marker(&old[at]) == Some("begin") {
            node.push(parse_field(&old, &mut at, retained)?);
        } else {
            node.push(old[at].clone());
            at += 1;
        }
    }
    Ok(())
}

pub(super) fn validate_caches(
    node: &mut Element,
    canonical: &impl Fn(&Element) -> Result<String, String>,
) -> Result<(), String> {
    if node.is(INTERNAL, "field") && !node.children.is_empty() {
        let expected = canonical(&node.children[0])?;
        for cache in node.children.iter().skip(1) {
            if !cache.is(INTERNAL, "cache")
                || cache.children.len() != 1
                || canonical(&cache.children[0])? != expected
            {
                return Err(changed("changed generated conditional result"));
            }
        }
        let image = node.children[0].clone();
        node.children.clear();
        node.content.clear();
        node.push(image);
    }
    for child in &mut node.children {
        validate_caches(child, canonical)?;
    }
    Ok(())
}

pub(super) fn emit(node: &mut Element, retained: &mut Retained) -> Result<(), String> {
    let old = std::mem::take(&mut node.children);
    let content = std::mem::take(&mut node.content);
    for item in content {
        match item {
            Content::Child(index) => {
                let mut child = old
                    .get(index)
                    .ok_or_else(|| changed("field output child"))?
                    .clone();
                if child.is(INTERNAL, "field") {
                    let key = format!(
                        "{}:{}",
                        child.attribute_ns("", "lock").unwrap_or_default(),
                        child.attribute_ns("", "code").unwrap_or_default()
                    );
                    let candidates = retained
                        .get_mut(&key)
                        .ok_or_else(|| changed("missing retained current author field"))?;
                    if candidates.is_empty() {
                        return Err(changed("ambiguous current author field occurrence"));
                    }
                    for run in candidates.remove(0) {
                        node.push(run);
                    }
                } else {
                    emit(&mut child, retained)?;
                    node.push(child);
                }
            }
            item => node.content.push(item),
        }
    }
    Ok(())
}
