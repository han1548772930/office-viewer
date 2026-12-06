//! Project legacy VML textbox labels onto editable Office shape runs.

use office_io_common::conditional_format_xml::Element;
use office_io_common::document_shape::WORD_NS;
use serde_json::{Value, json};

use super::{attr, color, enabled, length, style};

const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

fn word(node: &Element, name: &str) -> bool {
    node.is(WORD_NS, name) || node.is(STRICT_WORD, name)
}

fn word_child<'a>(parent: &'a Element, name: &str) -> Option<&'a Element> {
    parent.children.iter().find(|node| word(node, name))
}

fn value(node: &Element) -> Option<&str> {
    node.attribute_ns(&node.namespace, "val")
}

fn run(paragraph_run: &Element) -> Option<Value> {
    let mut text = String::new();
    for part in &paragraph_run.children {
        if word(part, "t") {
            text.push_str(&part.text);
        } else if word(part, "tab") {
            text.push('\t');
        } else if word(part, "br") || word(part, "cr") {
            text.push('\n');
        } else if !word(part, "rPr") {
            return None;
        }
    }
    let mut run = json!({"text":text});
    if let Some(properties) = word_child(paragraph_run, "rPr") {
        for (source, target) in [("b", "bold"), ("i", "italic"), ("strike", "strike")] {
            if let Some(flag) = word_child(properties, source) {
                run[target] = json!(enabled(value(flag)));
            }
        }
        if let Some(underline) = word_child(properties, "u") {
            run["underline"] = json!(value(underline) != Some("none"));
        }
        if let Some(size) = word_child(properties, "sz")
            .and_then(value)
            .and_then(|value| value.parse::<f64>().ok())
        {
            run["fontSize"] = json!((size * 2.0 / 3.0).clamp(1.0, 1000.0));
        }
        if let Some(fonts) = word_child(properties, "rFonts")
            && let Some(font) = fonts
                .attribute_ns(&fonts.namespace, "ascii")
                .or_else(|| fonts.attribute_ns(&fonts.namespace, "hAnsi"))
        {
            run["fontFamily"] = json!(font);
        }
        if let Some(rgb) = word_child(properties, "color")
            .and_then(value)
            .filter(|value| value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit()))
        {
            run["color"] = json!(color(Some(&format!("#{rgb}")), "#000000"));
        }
    }
    Some(run)
}

pub(super) fn project(textbox: &Element) -> Option<Value> {
    let content = word_child(textbox, "txbxContent")?;
    let mut text = String::new();
    let mut runs = Vec::new();
    let mut alignment = None;
    for (index, paragraph) in content.children.iter().enumerate() {
        if !word(paragraph, "p") {
            return None;
        }
        let align = match word_child(paragraph, "pPr")
            .and_then(|node| word_child(node, "jc"))
            .and_then(value)
        {
            Some("center") => "center",
            Some("right" | "end") => "right",
            Some("both") => "justify",
            Some("distribute") => "distributed",
            _ => "left",
        };
        if alignment.is_some_and(|previous| previous != align) {
            return None;
        }
        alignment = Some(align);
        if index != 0 {
            text.push('\n');
            runs.push(json!({"text":"\n"}));
        }
        for element in &paragraph.children {
            if word(element, "pPr") {
                continue;
            }
            if !word(element, "r") || runs.len() >= 10_000 {
                return None;
            }
            let run = run(element)?;
            text.push_str(run["text"].as_str()?);
            if text.len() > 512 * 1024 {
                return None;
            }
            runs.push(run);
        }
    }
    let mut result = json!({"text":text,"runs":runs,"align":alignment.unwrap_or("left")});
    if let Some(insets) = attr(textbox, "inset") {
        let inset = insets.split(',').map(length).collect::<Option<Vec<_>>>()?;
        if let [left, top, right, bottom] = inset.as_slice() {
            result["padding"] = json!({"left":left,"top":top,"right":right,"bottom":bottom});
        }
    }
    Some(result)
}

pub(super) fn project_warp(path: &Element, preset: &str, height: f64) -> Option<Value> {
    let text = if path.text.is_empty() { attr(path,"string")? } else { path.text.as_str() };
    if text.len() > 512 * 1024 { return None; }
    let style = style(path,None);
    let fitted = matches!(attr(path,"fitshape"),Some("1" | "t" | "true"));
    let font_size = style.get("font-size").and_then(|value| length(value))
        .filter(|size| !fitted || *size > 96.0 / 72.0).unwrap_or(height * 0.75).clamp(1.0,1000.0);
    let align = match style.get("v-text-align").copied() {
        Some("left") => "left", Some("right") => "right", Some("justify") => "justify",
        Some("letter-justify" | "stretch-justify") => "distributed", _ => "center",
    };
    let bold = style.get("font-weight").is_some_and(|value| matches!(*value,"bold" | "bolder")
        || value.parse::<u16>().is_ok_and(|weight| weight >= 600));
    let mut result = json!({"text":text,"fontSize":font_size,"bold":bold,"italic":style.get("font-style") == Some(&"italic"),
        "align":align,"verticalAlign":"middle","wrap":false,"autoFit":if fitted {"shrink"} else {"none"},
        "padding":{"left":0,"right":0,"top":0,"bottom":0},"warp":{"preset":preset}});
    if let Some(font) = style.get("font-family") { result["fontFamily"] = json!(font.trim_matches(['\'', '"'])); }
    Some(result)
}
