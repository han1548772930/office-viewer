//! Interpret the prior direct table properties independently of live cells.

use std::collections::{BTreeMap, HashMap};

use duke_pages::parse::{self, ParseContext, ParsedStyleSheet};
use office_io_common::chart_xml::Node;
use serde_json::{Value, json};

use crate::document_format_sidecar::Element;
use crate::document_native_xml;

use super::{property, scope, source_child, table_positioning, word, word_attribute, word_child};

fn properties(node: &Node) -> Vec<Value> {
    node.children
        .iter()
        .filter(|node| !word(node, "tblPrChange"))
        .map(|node| json!({"name": format!("w:{}", node.name), "attributes": node.attrs.iter().map(|(name,value)| (format!("w:{name}"), value)).collect::<BTreeMap<_,_>>(),
            "children": properties(node)}))
        .collect()
}

fn source_only(node: &Node) -> bool {
    node.namespace.as_deref().is_some_and(|namespace| {
        office_io_common::document_content_controls::word(node, &node.name)
            && node.expanded_attrs.keys().all(|key| key == namespace)
    }) && !node.name.ends_with("Change")
        && !matches!(
            node.name.as_str(),
            "ins" | "del" | "moveFrom" | "moveTo" | "cellIns" | "cellDel" | "cellMerge"
        )
        && node.children.iter().all(source_only)
}

pub(super) fn read(
    raw: &Element,
    actual: &Node,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
    styles: &ParsedStyleSheet,
    current: &mut Value,
) -> Result<Option<Value>, String> {
    // ONLYOFFICE x2t 17bd0351, Logic/TableProperty.cpp CTblPrChange, reads a
    // separate complete tblPr together with the native review author.
    let mut changes = actual
        .children
        .iter()
        .filter(|child| word(child, "tblPrChange"));
    let (Some(change), Some(source)) = (changes.next(), source_child(raw, actual, "tblPrChange"))
    else {
        return Ok(None);
    };
    let Some((prior, prior_source)) =
        word_child(change, "tblPr").zip(source_child(source, change, "tblPr"))
    else {
        return Ok(None);
    };
    let source_author = change.attribute_ns("", "oouserid");
    let Some(id) = word_attribute(change, "id").filter(|id| id.parse::<i64>().is_ok()) else {
        return Ok(None);
    };
    if changes.next().is_some()
        || change.children.len() != 1
        || !change.text.trim().is_empty()
        || change.expanded_attrs.iter().any(|(namespace, attrs)| {
            attrs.keys().any(|name| {
                !(namespace.is_empty() && name == "oouserid"
                    || Some(namespace.as_str()) == change.namespace.as_deref()
                        && matches!(name.as_str(), "id" | "date" | "author"))
            })
        })
        || source_author.is_some_and(|id| {
            id.trim().is_empty() || id.len() > 1024 || id.chars().any(char::is_control)
        })
        || !prior
            .children
            .iter()
            .chain(
                actual
                    .children
                    .iter()
                    .filter(|node| !word(node, "tblPrChange")),
            )
            .all(source_only)
    {
        return Ok(None);
    }
    let before = properties(prior);
    let after = properties(actual);
    let independent = |entries: &[Value]| {
        entries
            .iter()
            .filter(|value| {
                !matches!(
                    value["name"].as_str(),
                    Some(
                        "w:jc"
                            | "w:tblInd"
                            | "w:tblLayout"
                            | "w:tblCellMar"
                            | "w:tblBorders"
                            | "w:shd"
                            | "w:tblpPr"
                            | "w:tblOverlap"
                    )
                )
            })
            .cloned()
            .collect::<Vec<_>>()
    };
    if independent(&before) != independent(&after) {
        return Ok(None);
    }
    let properties_scope = scope(raw, namespaces);
    let prior_scope = scope(source, &properties_scope);
    let prior_xml = document_native_xml::complete_fragment(xml, prior_source, &prior_scope)?;
    let table = format!(
        r#"<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{prior_xml}<w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#
    );
    let parts = HashMap::new();
    let binary_assets = HashMap::new();
    let context = ParseContext {
        relationships: HashMap::new(),
        content_types: Default::default(),
        parts: &parts,
        binary_assets: &binary_assets,
        style_sheet: styles,
        warnings: Default::default(),
    };
    let previous = parse::parse_table(&table, &context);
    let clean = format!(
        "{}{}",
        &xml[raw.start..source.start],
        &xml[source.end..raw.end]
    );
    current["propertiesXml"] = json!(clean);
    Ok(Some(json!({
        "version": 1, "sourceId": id, "author": word_attribute(change, "author"),
        "date": word_attribute(change, "date"), "sourceAuthorId": source_author,
        "properties": { "before": before, "after": after },
        "prior": { "nativeProperties": property(Some(prior_source), "tblPr", xml, &prior_scope),
            "style": previous.style, "backgroundColor": word_child(prior, "shd").and_then(|node| word_attribute(node, "fill")),
            "positioning": table_positioning::read(prior) }
    })))
}
