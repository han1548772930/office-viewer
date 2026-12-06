//! Project legacy VML textbox labels onto editable Office shape runs.

use office_io_common::conditional_format_xml::Element;
use office_io_common::document_shape::WORD_NS;
use serde_json::{Value, json};

use super::{attr, color, enabled, length};

const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

fn word(node: &Element, name: &str) -> bool {
    node.is(WORD_NS, name) || node.is(STRICT_WORD, name)
}

fn word_child<'a>(parent: &'a Element, name: &str) -> Option<&'a Element> {
    parent.children.iter().find(|node| word(node, name))
}

fn value(node: &Element) -> Option<&str> { node.attribute_ns(&node.namespace,"val") }

fn run(paragraph_run: &Element) -> Option<Value> {
    let mut text = String::new();
    for part in &paragraph_run.children {
        if word(part,"t") { text.push_str(&part.text); }
        else if word(part,"tab") { text.push('\t'); }
        else if word(part,"br") || word(part,"cr") { text.push('\n'); }
        else if !word(part,"rPr") { return None; }
    }
    let mut run = json!({"text":text});
    if let Some(properties) = word_child(paragraph_run,"rPr") {
        for (source,target) in [("b","bold"),("i","italic"),("strike","strike")] {
            if let Some(flag) = word_child(properties,source) { run[target] = json!(enabled(value(flag))); }
        }
        if let Some(underline) = word_child(properties,"u") { run["underline"] = json!(value(underline) != Some("none")); }
        if let Some(size) = word_child(properties,"sz").and_then(value).and_then(|value| value.parse::<f64>().ok()) {
            run["fontSize"] = json!((size * 2.0 / 3.0).clamp(1.0, 1000.0));
        }
        if let Some(fonts) = word_child(properties,"rFonts")
            && let Some(font) = fonts.attribute_ns(&fonts.namespace,"ascii").or_else(|| fonts.attribute_ns(&fonts.namespace,"hAnsi")) {
            run["fontFamily"] = json!(font);
        }
        if let Some(rgb) = word_child(properties,"color").and_then(value).filter(|value| value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit())) {
            run["color"] = json!(color(Some(&format!("#{rgb}")),"#000000"));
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
        if !word(paragraph, "p") { return None; }
        let align = match word_child(paragraph,"pPr").and_then(|node| word_child(node,"jc")).and_then(value) {
            Some("center") => "center", Some("right" | "end") => "right", Some("both") => "justify",
            Some("distribute") => "distributed", _ => "left",
        };
        if alignment.is_some_and(|previous| previous != align) { return None; }
        alignment = Some(align);
        if index != 0 { text.push('\n'); runs.push(json!({"text":"\n"})); }
        for element in &paragraph.children {
            if word(element,"pPr") { continue; }
            if !word(element,"r") || runs.len() >= 10_000 { return None; }
            let run = run(element)?;
            text.push_str(run["text"].as_str()?);
            if text.len() > 512 * 1024 { return None; }
            runs.push(run);
        }
    }
    let mut result = json!({"text":text,"runs":runs,"align":alignment.unwrap_or("left")});
    if let Some(insets) = attr(textbox,"inset") {
        let inset = insets.split(',').map(length).collect::<Option<Vec<_>>>()?;
        if let [left, top, right, bottom] = inset.as_slice() {
            result["padding"] = json!({"left":left,"top":top,"right":right,"bottom":bottom});
        }
    }
    Some(result)
}
