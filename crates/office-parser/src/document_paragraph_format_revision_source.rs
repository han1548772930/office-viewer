//! Retain independently resolved previous pPr and auditable native revision evidence.
//! ONLYOFFICE core 17bd0351, OOXML/DocxFormat/Logic/ParagraphProperty.cpp,
//! CPPrChange stores prior paragraph properties independently of current text.

use std::collections::BTreeMap;
use std::collections::HashMap;

use duke_pages::parse;
use duke_pages::parse::ParseContext;
use duke_pages::parse::ParsedStyleSheet;
use office_io_common::conditional_format_xml;
use serde_json::Value;
use serde_json::json;

use crate::document_format_sidecar;
use crate::document_format_sidecar::Element;
use crate::document_native_xml;

fn properties(node: &Element, xml: &str, namespaces: &BTreeMap<String, String>) -> Result<Vec<Value>, String> {
    fn children(node: &conditional_format_xml::Element) -> Vec<Value> {
        node.children.iter().filter(|child| child.name != "pPrChange").map(|child| {
            let attributes: BTreeMap<_, _> = child.attrs.iter().filter(|(key, _)| !key.starts_with("xmlns")).collect();
            json!({ "name": child.qualified_name, "attributes": attributes, "children": children(child) })
        }).collect()
    }
    let complete = document_native_xml::complete_fragment(xml, node, namespaces)?;
    Ok(children(&conditional_format_xml::parse(&complete)?))
}

fn has_change(node: &Element) -> bool {
    node.name.ends_with("Change") || matches!(node.name.as_str(), "ins" | "del" | "moveFrom" | "moveTo")
        || node.children.iter().any(has_change)
}

pub(super) fn read(root: &Element, xml: &str, namespaces: &BTreeMap<String, String>,
    styles: &ParsedStyleSheet, headings: &super::heading_source::Styles,
    tabs: &super::tab_source::Styles, borders: &super::paragraph_borders::Styles) -> Result<Option<Value>, String> {
    let Some(current) = root.child("pPr") else { return Ok(None) };
    let changes: Vec<_> = current.children.iter().filter(|child| child.name == "pPrChange").collect();
    let [change] = changes.as_slice() else { return Ok(None) };
    let Some(previous) = change.child("pPr") else { return Ok(None) };
    if change.children.len() != 1 || has_change(previous) || current.children.iter().any(|child| child.name != "pPrChange" && has_change(child))
        || previous.child("sectPr").is_some() || current.child("sectPr").is_some()
        || change.attribute("id").is_none() { return Ok(None) }
    let scope = super::scope(change, &super::scope(current, namespaces));
    let previous_xml = document_native_xml::complete_fragment(xml, previous, &scope)?;
    let previous_xml = document_format_sidecar::canonical_resource(&previous_xml, "w:pPr")?;
    let previous_paragraph = format!("<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{previous_xml}</w:p>");
    let prior = document_format_sidecar::parse_xml(&previous_paragraph)?;
    let prior_properties = prior.child("pPr").ok_or("Prior paragraph properties are missing")?;
    let parts = HashMap::new();
    let assets = HashMap::new();
    let context = ParseContext { relationships: HashMap::new(), content_types: Default::default(),
        parts: &parts, binary_assets: &assets, style_sheet: styles, warnings: Default::default() };
    let style = parse::parse_paragraph_style(&previous_paragraph, &context).unwrap_or_default();
    // List/section transitions need the structural revision model, not a pPr snapshot.
    if style.numbering.is_some() { return Ok(None) }
    let style_id = style.style_id.as_deref();
    let mut details = json!({ "kind": "paragraph", "style": style,
        "sourceFormat": super::property(Some(prior_properties), "pPr", &previous_paragraph, style_id, namespaces),
        "officeParagraphSpacingSource": super::paragraph_spacing::inherited(styles, style_id) });
    if let Some(name) = style_id.and_then(|id| headings.name(id)) { details["sourceFormat"]["paragraphStyleName"] = json!(name); }
    if let Some(value) = super::heading_source::read(&prior, &previous_paragraph, namespaces, headings, style_id)? {
        details["headingCollapsed"] = json!(value);
    }
    if let Some(value) = super::paragraph_borders::read(&prior, &previous_paragraph, namespaces, borders, style_id)? {
        details["officeParagraphBorders"] = value;
    }
    if let Some(value) = super::tab_source::read(&prior, &previous_paragraph, namespaces, tabs, style_id, style.tab_stops.as_deref())? {
        if value["directionSpecified"].as_bool() == Some(true) { details["style"]["direction"] = value["direction"].clone(); }
        details["officeParagraphTabs"] = value;
    }
    let clean = format!("{}{}", &xml[current.start..change.start], &xml[change.end..current.end]);
    Ok(Some(json!({ "version": 1, "sourceId": change.attribute("id"), "author": change.attribute("author"),
        "date": change.attribute("date"), "properties": { "before": properties(previous, xml, &scope)?, "after": properties(current, xml, namespaces)? },
        "currentPropertiesXml": &xml[current.start..current.end], "cleanPropertiesXml": clean,
        "previous": { "type": "paragraph", "details": details, "content": "" } })))
}
