//! Recover typed native section leaves by their original section owner.
//! Native measurements are kept in their original units, including signed spacing.
use std::collections::{HashMap, HashSet};

use serde_json::Value;

use super::{invalid, source_xml};
use crate::ExportError;

#[derive(Default)]
pub(super) struct RetainedSection {
    pub grid: String,
    pub title_value: Option<&'static str>,
}

// Preserve an explicit standard on/off spelling only for an unambiguous
// current leaf. The live section switch always wins on a subsequent edit.
fn title_value(section: &source_xml::Element) -> Option<&'static str> {
    let mut titles = section.children().filter(|child| child.is_word("titlePg"));
    let title = titles.next()?;
    if titles.next().is_some() || title.children().next().is_some() || !title.text().trim().is_empty() {
        return None;
    }
    let mut values = title.attributes.iter().filter(|attribute| {
        attribute.namespace == source_xml::WORD_NAMESPACE && attribute.local == "val"
    });
    let value = values.next()?.value.as_str();
    if values.next().is_some() {
        return None;
    }
    ["0", "1", "false", "true", "off", "on"].into_iter().find(|item| *item == value)
}

fn current_section(xml: &str) -> Result<RetainedSection, ExportError> {
    // Old parser fragments can inherit canonical declarations from document.xml.
    // The substring filter is only an allocation guard. Expanded names below
    // determine which direct child (if any) belongs to the current section.
    if !xml.contains("docGrid") && !xml.contains("titlePg") {
        return Ok(RetainedSection::default());
    }
    if xml.len() > 1024 * 1024 {
        return Err(invalid("native section property source exceeds its budget"));
    }
    let inherited = super::super::CONTENT_NAMESPACES;
    let wrapped = format!(
        r#"<source {inherited} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">{xml}</source>"#
    );
    let mut root = source_xml::parse_xml(&wrapped, true).map_err(ExportError::invalid)?;
    source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
    let mut children = root.children();
    let section = children
        .next()
        .filter(|child| child.is_word("sectPr"))
        .ok_or_else(|| invalid("expected native section properties root"))?;
    if children.next().is_some() || !root.text().trim().is_empty() {
        return Err(invalid("expected exactly one native section root"));
    }
    let mut retained = RetainedSection {
        title_value: title_value(section),
        ..RetainedSection::default()
    };
    let mut grids = section.children().filter(|node| node.is_word("docGrid"));
    let Some(grid) = grids.next() else {
        return Ok(retained);
    };
    if grids.next().is_some() || grid.children().next().is_some() || !grid.text().trim().is_empty() {
        return Err(invalid("ambiguous or nonempty native document grid"));
    }
    // Only emit the typed leaf. Do not replay relationships, past revisions or
    // other section geometry from the retained source.
    let mut output = source_xml::Element::word("docGrid");
    let mut seen = HashSet::new();
    for attribute in &grid.attributes {
        if attribute.namespace == source_xml::XMLNS_NAMESPACE {
            continue;
        }
        let key = attribute.local.as_str();
        let value = attribute.value.as_str();
        if attribute.namespace != source_xml::WORD_NAMESPACE || !seen.insert(key) {
            return Err(invalid("unmapped or repeated native grid attribute"));
        }
        let valid = match key {
            "type" => matches!(value, "default" | "lines" | "linesAndChars" | "snapToChars"),
            "linePitch" | "charSpace" => value.parse::<i32>().is_ok(),
            _ => false,
        };
        if !valid {
            return Err(invalid("unsupported native grid property or value"));
        }
        output.set_word_attribute(key, value);
    }
    retained.grid = output.opening(None, true);
    Ok(retained)
}

/// Pre-owner snapshots can be recovered only when the retained reader ID
/// identifies a unique live break. Current document order is not provenance.
fn legacy_owners(model: &Value) -> HashMap<&str, Option<&str>> {
    let mut result = HashMap::new();
    for block in model["blocks"].as_array().into_iter().flatten() {
        if block["type"] != "sectionBreak" {
            continue;
        }
        let Some(local) = block["id"].as_str() else { continue };
        let original = block["metadata"]["source"]["id"].as_str().unwrap_or(local);
        result.entry(original).and_modify(|owner| *owner = None).or_insert(Some(local));
    }
    result
}

pub(super) fn retained(model: &Value) -> Result<HashMap<String, RetainedSection>, ExportError> {
    let mut result = HashMap::new();
    let metadata = &model["metadata"];
    let Some(layout) = metadata["source"]["sectionLayout"].as_array() else {
        return Ok(result);
    };
    let owners = &metadata["officeSectionLayoutOwners"];
    let ids = owners["ids"].as_array().filter(|ids| {
        owners["version"].as_u64() == Some(1) && ids.len() == layout.len()
    });
    let legacy = if owners.is_null() && layout.len() > 1 { legacy_owners(model) } else { HashMap::new() };
    let document_id = metadata["source"]["documentId"].as_str().filter(|id| !id.is_empty());
    let mut seen = HashSet::new();
    for (index, source) in layout.iter().enumerate() {
        let owner = match ids {
            Some(ids) => ids[index].as_str(),
            None if owners.is_null() && index == 0 => Some("first"),
            None if owners.is_null() => document_id.zip(source["startNodeIndex"].as_u64())
                .filter(|(_, node)| *node > 0)
                .and_then(|(doc, node)| legacy.get(format!("{doc}-section-break-{node}").as_str()))
                .copied().flatten(),
            None => None,
        };
        if let Some(id) = owner {
            if id.trim().is_empty() || (id == "first") != (index == 0) || !seen.insert(id) {
                return Err(invalid("invalid or duplicate retained section identity"));
            }
        }
        let Some(xml) = source["sectionPropertiesXml"].as_str() else {
            continue;
        };
        // Title spelling is optional. An old parser could omit inherited
        // namespace bindings, even on unrelated sibling nodes. Keep the live
        // boolean usable without weakening the lossless grid requirement.
        let retained = match current_section(xml) {
            Err(_) if !xml.contains("docGrid") => RetainedSection::default(),
            result => result?,
        };
        if !retained.grid.is_empty() && owner.is_none() {
            return Err(invalid("native document grid has no stable owner"));
        }
        if let Some(id) = owner {
            result.insert(id.to_owned(), retained);
        }
    }
    Ok(result)
}
