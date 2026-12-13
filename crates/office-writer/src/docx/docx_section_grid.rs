//! Recover typed native section leaves by their original section owner.
//! Native measurements are kept in their original units, including signed spacing.
use std::collections::{HashMap, HashSet};

use serde_json::Value;

use super::{invalid, source_xml};
use crate::ExportError;

#[derive(Default)]
pub(super) struct RetainedSection {
    grid: Option<source_xml::Element>,
    pub title_value: Option<&'static str>,
}

impl RetainedSection {
    /// Unchanged units preserve source spelling, including signed zero and leading zeros.
    pub(super) fn into_grid_xml(mut self, section: &Value) -> Result<String, ExportError> {
        if let Some(value) = section.get("gridType") {
            let kind = match value.as_u64() {
                Some(0) => "default",
                Some(1) => "lines",
                Some(2) => "linesAndChars",
                Some(3) => "snapToChars",
                _ => return Err(invalid("invalid section grid type")),
            };
            self.grid.get_or_insert_with(|| source_xml::Element::word("docGrid"))
                .set_word_attribute("type", kind);
        }
        // 4096 units per point at 96 dpi, and 15 twips per pixel.
        for (name, scale) in [("charSpace", 3072.0), ("linePitch", 15.0)] {
            let Some(value) = section.get(name) else { continue };
            let units = value.as_f64().ok_or_else(|| invalid("expected numeric document grid size"))? * scale;
            if !units.is_finite() || units < f64::from(i32::MIN) || units > f64::from(i32::MAX) {
                return Err(invalid("document grid measurement out of range"));
            }
            let target = units.round() as i32;
            let grid = self.grid.get_or_insert_with(|| source_xml::Element::word("docGrid"));
            if grid.attribute(name).and_then(|raw| raw.parse::<i32>().ok()) != Some(target) {
                grid.set_word_attribute(name, target.to_string());
            }
        }
        Ok(self.grid.map(|grid| grid.opening(None, true)).unwrap_or_default())
    }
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
    retained.grid = Some(output);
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

// Older snapshots used arbitrary reader IDs. Only the original body sequence
// can bind those IDs to layout records. Never use the live order as a fallback.
fn original_markers(source: &Value, expected: usize) -> Option<Vec<&str>> {
    let mut ids = Vec::new();
    let mut unique = HashSet::new();
    for block in source["blocks"].as_array()? {
        if block["sourceRefs"][0]["story"].as_str().unwrap_or("body") != "body" {
            continue;
        }
        let kind = block["details"]["sectionBreak"]["type"].as_str()
            .or_else(|| block["sectionBreak"]["type"].as_str());
        if kind.is_none_or(str::is_empty) {
            continue;
        }
        let id = block["id"].as_str().filter(|id| !id.trim().is_empty())?;
        if !unique.insert(id) || ids.len() >= expected {
            return None;
        }
        ids.push(id);
    }
    (ids.len() == expected).then_some(ids)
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
    // Explicit deletions from a public section splice leave a tombstone.
    // A null import owner without a tombstone still fails closed for grids.
    let mut removed = HashSet::new();
    if let Some(entries) = owners.get("removed") {
        for value in entries.as_array().ok_or_else(|| invalid("invalid removed section list"))? {
            let index = value.as_u64().and_then(|n| usize::try_from(n).ok())
                .ok_or_else(|| invalid("invalid removed section index"))?;
            if !ids.and_then(|ids| ids.get(index)).is_some_and(Value::is_null) || !removed.insert(index) {
                return Err(invalid("ambiguous removed section identity"));
            }
        }
    }
    let legacy = if owners.is_null() && layout.len() > 1 { legacy_owners(model) } else { HashMap::new() };
    let document_id = metadata["source"]["documentId"].as_str().filter(|id| !id.is_empty());
    let native_ids = document_id.is_some_and(|doc| {
        let prefix = format!("{doc}-section-break-");
        legacy.keys().any(|id| id.strip_prefix(prefix.as_str()).is_some_and(|node| {
            !node.is_empty() && node.bytes().all(|byte| byte.is_ascii_digit())
        }))
    });
    let original = if !legacy.is_empty() && !native_ids {
        original_markers(&metadata["source"], layout.len() - 1)
    } else {
        None
    };
    let mut seen = HashSet::new();
    for (index, source) in layout.iter().enumerate() {
        if removed.contains(&index) {
            continue;
        }
        let owner = match ids {
            Some(ids) => ids[index].as_str(),
            None if owners.is_null() && index == 0 => Some("first"),
            None if owners.is_null() && !native_ids => original.as_ref()
                .and_then(|ids| legacy.get(ids[index - 1])).copied().flatten(),
            None if owners.is_null() => document_id.zip(source["startNodeIndex"].as_u64())
                .filter(|(_, node)| *node > 0)
                .and_then(|(doc, node)| legacy.get(format!("{doc}-section-break-{node}").as_str()))
                .copied().flatten(),
            None => None,
        };
        if let Some(id) = owner {
            if id.trim().is_empty() || !seen.insert(id) {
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
        if retained.grid.is_some() && owner.is_none() {
            return Err(invalid("native document grid has no stable owner"));
        }
        if let Some(id) = owner {
            result.insert(id.to_owned(), retained);
        }
    }
    Ok(result)
}
