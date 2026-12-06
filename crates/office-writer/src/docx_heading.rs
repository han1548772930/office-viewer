//! Overlay the authored collapse flag after all pPr/style provenance has been
//! merged. Local namespace declarations make nested/story fragments independent
//! of their package root; unrelated extension attributes remain authoritative.
use std::collections::BTreeMap;

use serde_json::Value;

use super::source_xml::{self, Attribute, Content, Element, WORD_NAMESPACE, XMLNS_NAMESPACE};
use crate::ExportError;

const HEADING_NAMESPACE: &str = "http://schemas.microsoft.com/office/word/2012/wordml";
const MC_NAMESPACE: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

fn declaration(node: &mut Element, prefix: &str, namespace: &str) {
    let name = format!("xmlns:{prefix}");
    if !node
        .attributes
        .iter()
        .any(|attribute| attribute.name == name)
    {
        node.attributes.push(Attribute {
            name,
            namespace: XMLNS_NAMESPACE.into(),
            local: prefix.into(),
            value: namespace.into(),
        });
    }
}

fn free_prefix(node: &Element, preferred: &str, namespace: &str) -> String {
    let mut prefix = preferred.to_owned();
    while node.attributes.iter().any(|attribute| {
        attribute.name == format!("xmlns:{prefix}") && attribute.value != namespace
    }) {
        prefix.push('_');
    }
    prefix
}

pub(super) fn properties(xml: String, block: &Value) -> Result<String, ExportError> {
    let Some(value) = block
        .get("metadata")
        .and_then(|metadata| metadata.get("headingCollapsed"))
    else {
        return Ok(xml);
    };
    let value = value.as_bool().ok_or_else(|| {
        ExportError::invalid("DOCX_HEADING_COLLAPSE_VALUE: 标题折叠属性必须为布尔值。")
    })?;
    let mut properties = source_xml::parse_xml(&xml, false).map_err(ExportError::invalid)?;
    if !properties.is_word("pPr") {
        return Err(ExportError::invalid(
            "DOCX_HEADING_COLLAPSE_ROOT: 标题折叠属性只能写入段落 pPr。",
        ));
    }
    let index = properties.content.iter().position(|content| matches!(content, Content::Element(node) if node.namespace == HEADING_NAMESPACE && node.local == "collapsed"));
    if properties
        .children()
        .filter(|node| node.namespace == HEADING_NAMESPACE && node.local == "collapsed")
        .count()
        > 1
    {
        return Err(ExportError::invalid(
            "DOCX_HEADING_COLLAPSE_DUPLICATE: 原段落包含重复折叠属性，不能丢弃其扩展后写出。",
        ));
    }
    let prefix = free_prefix(&properties, "w15", HEADING_NAMESPACE);
    declaration(&mut properties, &prefix, HEADING_NAMESPACE);
    let mc_prefix = free_prefix(&properties, "mc", MC_NAMESPACE);
    declaration(&mut properties, &mc_prefix, MC_NAMESPACE);
    if let Some(ignorable) = properties
        .attributes
        .iter_mut()
        .find(|attribute| attribute.namespace == MC_NAMESPACE && attribute.local == "Ignorable")
    {
        if !ignorable
            .value
            .split_whitespace()
            .any(|token| token == prefix)
        {
            if !ignorable.value.is_empty() {
                ignorable.value.push(' ');
            }
            ignorable.value.push_str(&prefix);
        }
    } else {
        properties.attributes.push(Attribute {
            name: format!("{mc_prefix}:Ignorable"),
            namespace: MC_NAMESPACE.into(),
            local: "Ignorable".into(),
            value: prefix.clone(),
        });
    }
    let mut collapsed = index
        .and_then(|index| match &properties.content[index] {
            Content::Element(node) => Some(node.clone()),
            _ => None,
        })
        .unwrap_or_else(|| Element {
            name: format!("{prefix}:collapsed"),
            namespace: HEADING_NAMESPACE.into(),
            local: "collapsed".into(),
            attributes: Vec::new(),
            content: Vec::new(),
            empty: true,
        });
    // Existing prefixes/foreign val attributes and unknown children stay intact.
    // This writes only the actual w:val attribute owned by CT_OnOff.
    collapsed.set_word_attribute("val", if value { "1" } else { "0" });
    if let Some(index) = index {
        properties.content[index] = Content::Element(collapsed);
    } else {
        properties.content.push(Content::Element(collapsed));
    }
    source_xml::validate_namespace_bindings(
        &properties,
        &BTreeMap::from([("w".into(), WORD_NAMESPACE.into())]),
    )
    .map_err(ExportError::invalid)?;
    Ok(properties.render(None))
}

#[cfg(test)]
#[path = "docx_heading_tests.rs"]
mod tests;
