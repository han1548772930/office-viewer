//! Word table spacing has three distinct owners. Keep exception XML separate
//! from trPr so row insertions and format revisions cannot absorb it.
use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::Cursor;

use zip::ZipArchive;
use crate::document_format_sidecar::{part_for_type, read_xml};

use office_io_common::chart_xml::Node;
use serde_json::{Value, json};

use super::{Element, property, source_child, word, word_attribute, word_child};

fn measurement(spacing: &Node) -> Option<u32> {
    let value = match word_attribute(spacing, "type").unwrap_or("dxa") {
        "pct" => Some(0),
        "dxa" => word_attribute(spacing, "w").and_then(|width| width.parse::<u32>().ok()),
        _ => None,
    };
    value.filter(|value| *value <= i32::MAX as u32)
}

pub(super) fn read_spacing(target: &mut Value, properties: Option<&Node>) {
    let Some(spacing) = properties.and_then(|node| word_child(node, "tblCellSpacing")) else {
        return;
    };
    // Preserve unsupported measures in their original XML only. Null here
    // also prevents the legacy merged style from treating a percent as dxa.
    target["cellSpacingTwips"] = json!(measurement(spacing));
}

/// Record the sparse physical sides, including explicit zeros. If an edge
/// cannot be projected, keep the existing style reader and intact XML.
pub(super) fn read_margins(target: &mut Value, properties: Option<&Node>) {
    let Some(margin) = properties.and_then(|node| word_child(node, "tcMar")) else {
        return;
    };
    if let Some(sides) = physical_margins(margin) {
        target["directMarginTwips"] = sides;
    }
}

fn physical_margins(margin: &Node) -> Option<Value> {
    let mut result = json!({});
    for node in &margin.children {
        let side = node.name.as_str();
        if !matches!(side, "top" | "right" | "bottom" | "left") || !word(node, side) {
            return None;
        }
        let width = match word_attribute(node, "type").unwrap_or("dxa") {
            "dxa" => measurement(node),
            "nil" => Some(0),
            _ => None,
        };
        result[format!("{side}Twips")] = json!(width?);
    }
    Some(result)
}

pub(super) fn read_row(
    target: &mut Value,
    row: &Element,
    native: &Node,
    xml: &str,
    scope: &BTreeMap<String, String>,
) {
    read_spacing(target, word_child(native, "trPr"));
    let Some(exception) = word_child(native, "tblPrEx") else {
        return;
    };
    let raw = source_child(row, native, "tblPrEx");
    let mut defaults = json!({"nativeProperties":property(raw, "tblPrEx", xml, scope)});
    read_spacing(&mut defaults, Some(exception));
    if let Some(sides) = word_child(exception, "tblCellMar").and_then(physical_margins) {
        defaults["cellMarginTwips"] = sides;
    }
    if let Some(borders) = word_child(exception, "tblBorders") {
        for name in ["top", "right", "bottom", "left", "insideH", "insideV"] {
            let Some(edge) = word_child(borders, name) else {
                continue;
            };
            let size = word_attribute(edge, "sz").and_then(|value| value.parse::<u32>().ok());
            let color = word_attribute(edge, "color").filter(|value| {
                value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit())
            });
            defaults["borders"][name] = json!({
                "type": word_attribute(edge, "val"), "sizeEighthPt": size, "color": color,
            });
        }
    }
    target["tableExceptions"] = defaults;
}

#[derive(Default)]
struct Style {
    parent: Option<String>,
    table: Option<u32>,
    row: Option<u32>,
}

/// Project only the two inherited measurements. The original style definitions
/// remain in the document source and are never flattened into tblPr or trPr.
#[derive(Default)]
pub(super) struct Styles {
    default: Option<String>,
    definitions: HashMap<String, Style>,
}

impl Styles {
    pub(super) fn read(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Result<Self, String> {
        let part = part_for_type(archive, ".styles+xml", "word/styles.xml")?;
        let Some(xml) = read_xml(archive, &part)? else {
            return Ok(Self::default());
        };
        Self::from_xml(&xml)
    }

    fn from_xml(xml: &str) -> Result<Self, String> {
        let root = office_io_common::chart_xml::parse(xml)?;
        let mut styles = Self::default();
        if !word(&root, "styles") {
            return Ok(styles);
        }
        for node in &root.children {
            if !word(node, "style") || word_attribute(node, "type") != Some("table") {
                continue;
            }
            let Some(id) = word_attribute(node, "styleId") else {
                continue;
            };
            if matches!(word_attribute(node, "default"), Some("1" | "true" | "on")) {
                styles.default = Some(id.to_owned());
            }
            let spacing = |name| {
                word_child(node, name)
                    .and_then(|owner| word_child(owner, "tblCellSpacing"))
                    .and_then(measurement)
            };
            let parent = word_child(node, "basedOn")
                .and_then(|base| word_attribute(base, "val"))
                .map(str::to_owned);
            styles.definitions.insert(id.to_owned(), Style {
                parent,
                table: spacing("tblPr"),
                row: spacing("trPr"),
            });
        }
        Ok(styles)
    }

    pub(super) fn apply(&self, properties: &mut Value) {
        let mut id = properties["spacingStyleId"].as_str().or(self.default.as_deref());
        let mut visited = HashSet::new();
        let (mut table, mut row) = (None, None);
        while let Some(key) = id {
            if !visited.insert(key) {
                break;
            }
            let Some(style) = self.definitions.get(key) else { break };
            table = table.or(style.table);
            row = row.or(style.row);
            if table.is_some() && row.is_some() {
                break;
            }
            id = style.parent.as_deref();
        }
        if table.is_some() || row.is_some() {
            properties["styleSpacing"] = json!({"tableTwips":table, "rowTwips":row});
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn table_and_row_defaults_follow_separate_paths_and_stop_at_cycles() {
        let styles = Styles::from_xml(r#"
          <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="table" w:styleId="A" w:default="1">
              <w:basedOn w:val="B"/><w:tblPr><w:tblCellSpacing w:w="60"/></w:tblPr>
            </w:style>
            <w:style w:type="table" w:styleId="B">
              <w:basedOn w:val="A"/><w:trPr><w:tblCellSpacing w:w="0"/></w:trPr>
            </w:style>
            <w:style w:type="table" w:styleId="C"><w:basedOn w:val="C"/></w:style>
          </w:styles>"#).expect("valid style graph");
        let mut table = json!({});
        styles.apply(&mut table);
        assert_eq!(table["styleSpacing"]["tableTwips"], 60, "default table style");
        assert_eq!(table["styleSpacing"]["rowTwips"], 0, "zero inherited row spacing");
        let mut cyclic = json!({"spacingStyleId":"C"});
        styles.apply(&mut cyclic);
        assert!(cyclic["styleSpacing"].is_null(), "no fallback after a cycle");
    }
}
