//! Native Word mail-merge settings and their bounded OPC dependency closure.

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element};
use crate::document_drawing_package::{self as dependencies, Package};

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MAX_SETTINGS_BYTES: usize = 256 * 1024;

/// Native connection configuration and referenced data/header/recipient parts.
/// External relationships are retained, never fetched during parsing or writing.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct DocumentMailMergeConnection {
    pub version: u32,
    pub source_xml: String,
    pub package: Package,
}

fn normalize_namespace(namespace: &str) -> &str {
    match namespace {
        STRICT_WORD => WORD,
        dependencies::STRICT_REL_NS => dependencies::REL_NS,
        value => value,
    }
}

fn normalize_node(node: &mut Element) {
    node.namespace = normalize_namespace(&node.namespace).to_owned();
    for namespace in node.attribute_namespaces.values_mut() {
        *namespace = normalize_namespace(namespace).to_owned();
    }
    for (name, value) in &mut node.attrs {
        if name == "xmlns" || name.starts_with("xmlns:") {
            *value = normalize_namespace(value).to_owned();
        }
    }
    for child in &mut node.children {
        normalize_node(child);
    }
}

/// Extract one native mailMerge subtree, including inherited namespace bindings.
/// Unknown child elements and attributes remain in the native source XML.
pub fn from_settings(settings: &str) -> Result<Option<Element>, String> {
    let root = xml::parse(settings)?;
    if !matches!(root.namespace.as_str(), WORD | STRICT_WORD) || root.name != "settings" {
        return Err("DOCX_MAIL_MERGE_INVALID: expected native settings".into());
    }
    let mut matches = root.children.iter().filter(|node| {
        matches!(node.namespace.as_str(), WORD | STRICT_WORD) && node.name == "mailMerge"
    });
    let Some(source) = matches.next() else {
        return Ok(None);
    };
    if matches.next().is_some() || source.rendered_size() > MAX_SETTINGS_BYTES {
        return Err("DOCX_MAIL_MERGE_INVALID: duplicate or oversized connection".into());
    }
    let mut source = root.detached_child(source);
    normalize_node(&mut source);
    Ok(Some(source))
}

impl DocumentMailMergeConnection {
    /// Create a connection from an extracted native node and its actual OPC graph.
    pub fn new(source: &Element, package: Package) -> Result<Self, String> {
        let value = Self {
            version: 1,
            source_xml: source.render(),
            package,
        };
        value.element()?;
        Ok(value)
    }

    /// Validate retained XML, ownership, budgets and every referenced relationship.
    pub fn element(&self) -> Result<Element, String> {
        if self.version != 1 || self.source_xml.len() > MAX_SETTINGS_BYTES {
            return Err("DOCX_MAIL_MERGE_INVALID: connection version or XML budget".into());
        }
        self.package.validate()?;
        let mut node = xml::parse(&self.source_xml)?;
        normalize_node(&mut node);
        if !node.is(WORD, "mailMerge") {
            return Err("DOCX_MAIL_MERGE_INVALID: expected native mailMerge".into());
        }
        for id in dependencies::references(&node) {
            if !self
                .package
                .relationships
                .iter()
                .any(|relation| relation.id == id)
            {
                return Err(format!(
                    "DOCX_MAIL_MERGE_INVALID: missing relationship {id}"
                ));
            }
        }
        Ok(node)
    }
}
