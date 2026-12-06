//! DOCX paragraph default collapse is a persisted property, separate from the
//! workbench flavor that decides whether it affects the visible document.
use std::{collections::{BTreeMap, HashMap, HashSet}, io::Cursor};

use office_io_common::{chart_xml::{self, Node}, document_content_controls::{word, word_attribute}};
use zip::ZipArchive;

use crate::{document_format_sidecar::{Element, part_for_type, read_xml}, document_native_xml::{complete_fragment, scope}};

const HEADING_NAMESPACE: &str = "http://schemas.microsoft.com/office/word/2012/wordml";

fn word_child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> { node.children.iter().find(|node| word(node, name)) }

fn collapsed(properties: &Node) -> Result<Option<bool>, String> {
    let mut values = properties.children.iter().filter(|node| node.name == "collapsed" && node.namespace.as_deref() == Some(HEADING_NAMESPACE));
    let Some(value) = values.next() else { return Ok(None); };
    if values.next().is_some() { return Err("DOCX_HEADING_COLLAPSE_DUPLICATE: paragraph has multiple default-collapse properties".into()); }
    // CT_OnOff belongs to WordprocessingML: w:val, never w15:val.
    match word_attribute(value, "val") {
        None | Some("1" | "true" | "on") => Ok(Some(true)),
        Some("0" | "false" | "off") => Ok(Some(false)),
        Some(_) => Err("DOCX_HEADING_COLLAPSE_VALUE: default collapse is not a CT_OnOff value".into()),
    }
}

#[derive(Default)]
pub(super) struct Styles {
    defaults: Option<bool>,
    default_style: Option<String>,
    styles: HashMap<String, (Option<bool>, Option<String>)>,
    names: HashMap<String, String>,
}

impl Styles {
    pub(super) fn read(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Result<Self, String> {
        let part = part_for_type(archive, ".styles+xml", "word/styles.xml")?;
        let Some(xml) = read_xml(archive, &part)? else { return Ok(Self::default()); };
        Self::from_xml(&xml)
    }

    fn from_xml(xml: &str) -> Result<Self, String> {
        let root = chart_xml::parse(xml)?;
        if !word(&root, "styles") { return Err("DOCX_HEADING_COLLAPSE_STYLES: styles root has the wrong expanded name".into()); }
        let defaults = word_child(&root, "docDefaults").and_then(|node| word_child(node, "pPrDefault")).and_then(|node| word_child(node, "pPr"))
            .map(collapsed).transpose()?.flatten();
        let mut result = Self { defaults, ..Default::default() };
        for style in root.children.iter().filter(|node| word(node, "style") && word_attribute(node, "type") == Some("paragraph")) {
            let Some(id) = word_attribute(style, "styleId") else { continue; };
            if let Some(name) = word_child(style, "name").and_then(|node| word_attribute(node, "val")) { result.names.insert(id.into(), name.into()); }
            if matches!(word_attribute(style, "default"), Some("1" | "true" | "on")) { result.default_style = Some(id.into()); }
            let value = word_child(style, "pPr").map(collapsed).transpose()?.flatten();
            let parent = word_child(style, "basedOn").and_then(|node| word_attribute(node, "val")).map(str::to_owned);
            if result.styles.insert(id.into(), (value, parent)).is_some() { return Err("DOCX_HEADING_COLLAPSE_STYLES: duplicate paragraph style identity".into()); }
        }
        Ok(result)
    }

    fn resolve(&self, id: Option<&str>) -> Result<Option<bool>, String> {
        let mut current = id.or(self.default_style.as_deref()).unwrap_or("Normal");
        let mut seen = HashSet::new();
        while let Some((value, parent)) = self.styles.get(current) {
            if !seen.insert(current) { return Err("DOCX_HEADING_COLLAPSE_STYLES: paragraph style inheritance is cyclic".into()); }
            if value.is_some() { return Ok(*value); }
            let Some(parent) = parent else { break; };
            current = parent;
        }
        Ok(self.defaults)
    }
    pub(super) fn name(&self, id: &str) -> Option<&str> { self.names.get(id).map(String::as_str) }
}

fn word_properties<'a>(paragraph: &'a Element, inherited: &BTreeMap<String, String>) -> Option<(&'a Element, BTreeMap<String, String>)> {
    let inherited = scope(paragraph, inherited);
    paragraph.children.iter().filter(|node| node.name == "pPr").find_map(|node| {
        let namespaces = scope(node, &inherited);
        let prefix = node.qualified_name.split_once(':').map(|(prefix, _)| prefix).unwrap_or("");
        matches!(namespaces.get(prefix).map(String::as_str), Some("http://schemas.openxmlformats.org/wordprocessingml/2006/main" | "http://purl.oclc.org/ooxml/wordprocessingml/main"))
            .then_some((node, namespaces))
    })
}

pub(super) fn read(paragraph: &Element, xml: &str, inherited: &BTreeMap<String, String>, styles: &Styles, fallback_style: Option<&str>) -> Result<Option<bool>, String> {
    if !xml.contains("collapsed") && styles.styles.is_empty() && styles.defaults.is_none() { return Ok(None); }
    if let Some((properties, namespaces)) = word_properties(paragraph, inherited) {
        let xml = complete_fragment(xml, properties, &namespaces)?;
        let properties = chart_xml::parse(&xml)?;
        if let Some(value) = collapsed(&properties)? { return Ok(Some(value)); }
        let style = properties.children.iter().find(|node| word(node, "pStyle")).and_then(|node| word_attribute(node, "val"));
        return styles.resolve(style.or(fallback_style));
    }
    styles.resolve(fallback_style)
}

#[cfg(test)]
#[path = "document_heading_source_tests.rs"]
mod tests;
