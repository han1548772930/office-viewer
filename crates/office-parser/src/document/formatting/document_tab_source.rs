//! Resolve the native properties Duke's tab enum cannot represent, retaining
//! their actual expanded names and paragraph direction instead of guessing.
use crate::document_format_sidecar::{Element, part_for_type, read_xml};
use crate::document_native_xml::{complete_fragment, scope};
use office_io_common::chart_xml::{self, Node};
use office_io_common::document_content_controls::{word, word_attribute};
use serde_json::{Value, json};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::Cursor;
use zip::ZipArchive;

fn child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    node.children.iter().find(|node| word(node, name))
}

#[derive(Clone, Default)]
struct Properties {
    bidi: Option<bool>,
    tabs: Vec<Value>,
}
fn properties(node: Option<&Node>) -> Result<Properties, String> {
    let Some(node) = node else {
        return Ok(Properties::default());
    };
    let mut result = Properties::default();
    let bidi = node
        .children
        .iter()
        .filter(|node| word(node, "bidi"))
        .collect::<Vec<_>>();
    if bidi.len() > 1 {
        return Err("DOCX_PARAGRAPH_TABS_INVALID: duplicate paragraph bidi".into());
    }
    if let Some(bidi) = bidi.first() {
        result.bidi = Some(match word_attribute(bidi, "val") {
            None | Some("1" | "true" | "on") => true,
            Some("0" | "false" | "off") => false,
            _ => return Err("DOCX_PARAGRAPH_TABS_INVALID: invalid bidi value".into()),
        });
    }
    if let Some(tabs) = child(node, "tabs") {
        for tab in tabs.children.iter().filter(|node| word(node, "tab")) {
            if result.tabs.len() >= 16_384 {
                return Err("DOCX_PARAGRAPH_TABS_LIMIT: too many paragraph stops".into());
            }
            let position = word_attribute(tab, "pos")
                .and_then(|value| value.parse::<i64>().ok())
                .ok_or("DOCX_PARAGRAPH_TABS_INVALID: native stop position is missing")?;
            if position < i32::MIN as i64 || position > i32::MAX as i64 {
                return Err(
                    "DOCX_PARAGRAPH_TABS_INVALID: stop position exceeds twip limits".into(),
                );
            }
            result.tabs.push(json!({"alignment":word_attribute(tab,"val").unwrap_or("left"),"leader":word_attribute(tab,"leader").unwrap_or("none"),"positionTwips":position}));
        }
    }
    Ok(result)
}

#[derive(Default)]
pub(super) struct Styles {
    defaults: Properties,
    default_style: Option<String>,
    styles: HashMap<String, (Properties, Option<String>)>,
}

const TAB_NS: &str = "urn:office-studio:paragraph-tabs:1";

fn author_settings(node: &Node) -> Option<Value> {
    if !word(node, "pPr") {
        return None;
    }
    let mut settings = json!({"version":1});
    let step = node
        .attribute_ns(TAB_NS, "defaultTabStop")
        .and_then(|raw| raw.parse::<f64>().ok())
        .filter(|n| n.is_finite() && *n >= 0.0);
    let fixed = node
        .attribute_ns(TAB_NS, "fixedTabStops")
        .filter(|raw| matches!(*raw, "0" | "1"));
    if let Some(step) = step {
        settings["defaultTabStop"] = json!(step);
    }
    if let Some(fixed) = fixed {
        settings["fixedTabStops"] = json!(u8::from(fixed == "1"));
    }
    (step.is_some() || fixed.is_some()).then_some(settings)
}

pub(crate) fn story_settings(
    xml: &str,
    node: &Element,
    inherited: &BTreeMap<String, String>,
) -> Option<Value> {
    let ns = scope(node, inherited);
    if !ns.values().any(|uri| uri == TAB_NS) {
        return None;
    }
    let part = complete_fragment(xml, node, &ns).ok()?;
    author_settings(&chart_xml::parse(&part).ok()?)
}

impl Styles {
    pub(super) fn read(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Result<Self, String> {
        let part = part_for_type(archive, ".styles+xml", "word/styles.xml")?;
        read_xml(archive, &part)?
            .map(|xml| Self::from_xml(&xml))
            .transpose()
            .map(Option::unwrap_or_default)
    }
    pub(super) fn from_xml(xml: &str) -> Result<Self, String> {
        let root = chart_xml::parse(xml)?;
        if !word(&root, "styles") {
            return Err("DOCX_PARAGRAPH_TABS_STYLES: invalid styles root".into());
        }
        let defaults = properties(
            child(&root, "docDefaults")
                .and_then(|node| child(node, "pPrDefault"))
                .and_then(|node| child(node, "pPr")),
        )?;
        let mut result = Self {
            defaults,
            ..Default::default()
        };
        for style in root
            .children
            .iter()
            .filter(|node| word(node, "style") && word_attribute(node, "type") == Some("paragraph"))
        {
            let id = word_attribute(style, "styleId")
                .ok_or("DOCX_PARAGRAPH_TABS_STYLES: a paragraph style has no ID")?;
            if matches!(word_attribute(style, "default"), Some("1" | "true" | "on")) {
                result.default_style = Some(id.into());
            }
            let parent = child(style, "basedOn")
                .and_then(|node| word_attribute(node, "val"))
                .map(str::to_owned);
            if result
                .styles
                .insert(id.into(), (properties(child(style, "pPr"))?, parent))
                .is_some()
            {
                return Err("DOCX_PARAGRAPH_TABS_STYLES: duplicate paragraph style".into());
            }
        }
        Ok(result)
    }
    fn chain(&self, id: Option<&str>) -> Result<Vec<&Properties>, String> {
        let mut current = id.or(self.default_style.as_deref()).unwrap_or("Normal");
        let mut seen = HashSet::new();
        let mut chain = Vec::new();
        while let Some((properties, parent)) = self.styles.get(current) {
            if chain.len() >= 64 || !seen.insert(current) {
                return Err(
                    "DOCX_PARAGRAPH_TABS_STYLES: cyclic or excessive style inheritance".into(),
                );
            }
            chain.push(properties);
            let Some(parent) = parent else {
                break;
            };
            current = parent;
        }
        chain.reverse();
        Ok(chain)
    }
    pub(super) fn direction(&self, id: Option<&str>) -> Result<Option<bool>, String> {
        let mut result = self.defaults.bidi;
        for properties in self.chain(id)? {
            if properties.bidi.is_some() {
                result = properties.bidi;
            }
        }
        Ok(result)
    }
}

pub(super) fn read(
    paragraph: &Element,
    xml: &str,
    inherited: &BTreeMap<String, String>,
    styles: &Styles,
    fallback_style: Option<&str>,
    fallback_tabs: Option<&[duke_pages::ParagraphTabStop]>,
) -> Result<Option<Value>, String> {
    let namespaces = scope(paragraph, inherited);
    let prefix = paragraph
        .qualified_name
        .split_once(':')
        .map(|(prefix, _)| prefix)
        .unwrap_or("");
    if !matches!(
        namespaces.get(prefix).map(String::as_str),
        Some(
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                | "http://purl.oclc.org/ooxml/wordprocessingml/main"
        )
    ) {
        return Ok(None);
    }
    let native = paragraph
        .children
        .iter()
        .filter(|node| node.name == "pPr")
        .find_map(|node| {
            let ns = scope(node, &namespaces);
            let prefix = node
                .qualified_name
                .split_once(':')
                .map(|(prefix, _)| prefix)
                .unwrap_or("");
            matches!(
                ns.get(prefix).map(String::as_str),
                Some(
                    "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                        | "http://purl.oclc.org/ooxml/wordprocessingml/main"
                )
            )
            .then_some((node, ns))
        })
        .map(|(node, ns)| complete_fragment(xml, node, &ns).and_then(|xml| chart_xml::parse(&xml)))
        .transpose()?;
    let ppr = native.as_ref();
    let style = ppr
        .and_then(|node| child(node, "pStyle"))
        .and_then(|node| word_attribute(node, "val"))
        .or(fallback_style);
    let direct = properties(ppr)?;
    let chain = styles.chain(style)?;
    let mut bidi = false;
    let mut direction_specified = false;
    let mut has_tab_source = false;
    let mut tabs = BTreeMap::<i64, Value>::new();
    // Duke contributes already resolved numbering/table-style tabs. Raw native
    // paragraph/style values then restore unsupported enum values at the same positions.
    for tab in fallback_tabs.unwrap_or_default() {
        if let Some(position) = tab.position_twips {
            let value = serde_json::to_value(tab).map_err(|cause| cause.to_string())?;
            has_tab_source = true;
            tabs.insert(position, value);
        }
    }
    for properties in std::iter::once(&styles.defaults)
        .chain(chain)
        .chain(std::iter::once(&direct))
    {
        if let Some(value) = properties.bidi {
            bidi = value;
            direction_specified = true;
        }
        has_tab_source |= !properties.tabs.is_empty();
        for tab in &properties.tabs {
            let position = tab["positionTwips"]
                .as_i64()
                .ok_or("DOCX_PARAGRAPH_TABS_INVALID: resolved position is missing")?;
            if tab["alignment"] == "clear" {
                tabs.remove(&position);
            } else {
                tabs.insert(position, tab.clone());
            }
        }
    }
    // Preserve the resolved empty grid after clear declarations so consumers
    // cannot restore stale Duke stops from the legacy paragraph-style cache.
    let settings = ppr.and_then(author_settings);
    if !has_tab_source && !direction_specified && settings.is_none() {
        return Ok(None);
    }
    let mut result = settings.unwrap_or_else(|| json!({"version":1}));
    result["direction"] = json!(if bidi { "rtl" } else { "ltr" });
    result["directionSpecified"] = json!(direction_specified);
    result["stops"] = Value::Array(tabs.into_values().collect());
    Ok(Some(result))
}

#[cfg(test)]
#[path = "document_tab_source_tests.rs"]
mod tests;
