//! Prove that a Word paragraph mark and its complete content are one change.

use std::collections::BTreeMap;

use serde_json::Value;
use serde_json::json;

use super::property;
use super::scope;
use crate::document_format_sidecar::Element;

fn is_mark(node: &Element) -> bool {
    matches!(node.qualified_name.as_str(), "w:ins" | "w:del")
}

/// Duke gives the revisions their owner and checked UTF-16 coordinates. Check
/// direct XML coverage too: text equality alone cannot prove the absence of
/// a field, drawing or nested edit that was suppressed from the visible text.
pub(super) fn evidence(
    root: &Element,
    mark: &Element,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
) -> Option<Value> {
    let mut marks = mark.children.iter().filter(|child| is_mark(child));
    let change = marks.next()?;
    if marks.next().is_some() || !change.children.is_empty() {
        return None;
    }
    let tag = change.qualified_name.as_str();
    let mark_id = change.attribute("id")?;
    let body = root
        .children
        .iter()
        .filter(|child| child.qualified_name != "w:pPr")
        .collect::<Vec<_>>();
    if body.len() == 1 && body[0].qualified_name == tag {
        let wrapper = body[0];
        let scope = scope(wrapper, namespaces);
        let mut runs = Vec::new();
        for run in &wrapper.children {
            let text = run_text(run, if tag == "w:del" { "w:delText" } else { "w:t" })?;
            if !text.is_empty() {
                let inline_scope = super::scope(run, &scope);
                runs.push(json!({"text": text, "sourceFormat": property(run.child("rPr"), "rPr", xml, None, &inline_scope)}));
            }
        }
        if runs.is_empty() {
            return None;
        }
        Some(
            json!({"markSourceId": mark_id, "textSourceId": wrapper.attribute("id")?, "runs": runs}),
        )
    } else if body
        .iter()
        .all(|run| run_text(run, "w:t").is_some_and(|text| text.is_empty()))
    {
        Some(json!({"markSourceId": mark_id}))
    } else {
        None
    }
}

fn run_text(run: &Element, text_tag: &str) -> Option<String> {
    if run.qualified_name != "w:r" {
        return None;
    }
    let mut text = String::new();
    for child in &run.children {
        match child.qualified_name.as_str() {
            "w:rPr" => {
                if child.children.iter().any(|prop| {
                    matches!(
                        prop.qualified_name.as_str(),
                        "w:rPrChange" | "w:ins" | "w:del"
                    )
                }) {
                    return None;
                }
            }
            tag if tag == text_tag && child.children.is_empty() => text.push_str(&child.text),
            "w:tab" if child.children.is_empty() => text.push('\t'),
            "w:br" if child.children.is_empty() && child.attributes.is_empty() => text.push('\n'),
            "w:noBreakHyphen" if child.children.is_empty() => text.push('\u{2011}'),
            "w:softHyphen" if child.children.is_empty() => text.push('\u{00ad}'),
            _ => return None,
        }
    }
    Some(text)
}

/// The revision DTO owns the actual marker. It must not survive as a copy in
/// the retained pPr/rPr once the user accepts or rejects the native change.
pub(super) fn strip_marks(
    properties: &Element,
    mark: &Element,
    xml: &str,
    paragraph_format: &mut Value,
    mark_format: &mut Value,
) {
    let markers = mark
        .children
        .iter()
        .filter(|child| is_mark(child))
        .collect::<Vec<_>>();
    if markers.is_empty() {
        return;
    }
    if markers.len() == mark.children.len() && mark.attributes.is_empty() {
        paragraph_format["propertiesXml"] = json!(format!(
            "{}{}",
            &xml[properties.start..mark.start],
            &xml[mark.end..properties.end]
        ));
        mark_format["propertiesXml"] = json!("<w:rPr/>");
    } else {
        let clean = |node: &Element| {
            let mut out = String::new();
            let mut from = node.start;
            for marker in &markers {
                out.push_str(&xml[from..marker.start]);
                from = marker.end;
            }
            out.push_str(&xml[from..node.end]);
            out
        };
        paragraph_format["propertiesXml"] = json!(clean(properties));
        mark_format["propertiesXml"] = json!(clean(mark));
    }
}
