//! Interpret prior native table properties independently of live content.

use std::collections::{BTreeMap, HashMap};

use duke_pages::parse::{self, ParseContext, ParsedStyleSheet};
use office_io_common::chart_xml::Node;
use serde_json::{Value, json};

use crate::document_format_sidecar::Element;
use crate::document_native_xml;

use super::{property, scope, source_child, table_positioning, word, word_attribute, word_child};

fn revision_tag(node: &Node) -> bool {
    node.name.ends_with("Change")
        || matches!(
            node.name.as_str(),
            "ins" | "del" | "moveFrom" | "moveTo" | "cellIns" | "cellDel" | "cellMerge"
        )
}

fn properties(node: &Node) -> Vec<Value> {
    node.children
        .iter()
        .filter(|node| !revision_tag(node))
        .map(|node| {
            let mut value = json!({"name": format!("w:{}", node.name)});
            if !node.attrs.is_empty() {
                value["attributes"] = json!(
                    node.attrs
                        .iter()
                        .map(|(name, value)| (format!("w:{name}"), value))
                        .collect::<BTreeMap<_, _>>()
                );
            }
            let children = properties(node);
            if !children.is_empty() {
                value["children"] = json!(children);
            }
            value
        })
        .collect()
}

fn source_only(node: &Node) -> bool {
    node.namespace.as_deref().is_some_and(|namespace| {
        office_io_common::document_content_controls::word(node, &node.name)
            && node.expanded_attrs.keys().all(|key| key == namespace)
    }) && !revision_tag(node)
        && node.children.iter().all(source_only)
}

// ONLYOFFICE x2t 17bd0351, DocxFormat/Logic/TableProperty.cpp CTrPrChange/
// CTcPrChange/CTblPrChange, keeps the complete prior property element.
pub(super) fn read(
    tag: &str,
    raw: &Element,
    actual: &Node,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
    styles: &ParsedStyleSheet,
    current: &mut Value,
    row_marker: Option<&Element>,
) -> Result<Option<Value>, String> {
    let change_tag = format!("{tag}Change");
    let mut changes = actual
        .children
        .iter()
        .filter(|child| word(child, &change_tag));
    let (Some(change), Some(source)) = (changes.next(), source_child(raw, actual, &change_tag))
    else {
        return Ok(None);
    };
    let Some((prior, prior_source)) =
        word_child(change, tag).zip(source_child(source, change, tag))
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
        || !prior.children.iter().all(source_only)
        || raw
            .children
            .iter()
            .zip(&actual.children)
            .any(|(offset, node)| {
                offset.start != source.start
                    && row_marker.is_none_or(|marker| marker.start != offset.start)
                    && !source_only(node)
            })
    {
        return Ok(None);
    }
    let before = properties(prior);
    let after = properties(actual);
    let managed: &[&str] = match tag {
        "tblPr" => &[
            "w:tblW",
            "w:jc",
            "w:tblInd",
            "w:tblLayout",
            "w:tblCellSpacing",
            "w:tblCellMar",
            "w:tblBorders",
            "w:shd",
            "w:tblpPr",
            "w:tblOverlap",
        ],
        "trPr" => &["w:trHeight", "w:cantSplit", "w:tblCellSpacing"],
        "tcPr" => &["w:tcW", "w:tcBorders", "w:shd", "w:noWrap", "w:tcMar",
            "w:textDirection", "w:textFlow", "w:tcFitText", "w:vAlign", "w:hideMark"],
        "tblGrid" => &["w:gridCol"],
        _ => return Ok(None),
    };
    let independent = |entries: &[Value]| {
        entries
            .iter()
            .filter(|value| {
                value["name"]
                    .as_str()
                    .is_none_or(|name| !managed.contains(&name))
            })
            .cloned()
            .collect::<Vec<_>>()
    };
    if independent(&before) != independent(&after) {
        return Ok(None);
    }
    let properties_scope = scope(raw, namespaces);
    let prior_scope = scope(source, &properties_scope);
    let prior = if tag == "tblGrid" {
        let Some((old, new)) = super::source_grid_twips(prior).zip(super::source_grid_twips(actual)) else {
            return Ok(None);
        };
        if old.is_empty() || old.len() > 512 || old.len() != new.len() {
            return Ok(None);
        }
        json!({"columnWidthsTwips":old})
    } else {
        let prior_xml = document_native_xml::complete_fragment(xml, prior_source, &prior_scope)?;
        previous_properties(
            tag,
            prior,
            prior_source,
            xml,
            &prior_scope,
            &prior_xml,
            styles,
        )
    };
    let mut excluded = vec![source];
    excluded.extend(row_marker);
    excluded.sort_by_key(|offset| offset.start);
    let mut offset = raw.start;
    let mut clean = String::new();
    for element in excluded {
        clean.push_str(&xml[offset..element.start]);
        offset = element.end;
    }
    clean.push_str(&xml[offset..raw.end]);
    current["propertiesXml"] = json!(clean);
    Ok(Some(json!({
        "version": 1, "sourceId": id, "author": word_attribute(change, "author"),
        "date": word_attribute(change, "date"), "sourceAuthorId": source_author,
        "properties": { "before": before, "after": after }, "prior": prior
    })))
}

fn previous_properties(
    tag: &str,
    prior: &Node,
    prior_source: &Element,
    xml: &str,
    prior_scope: &BTreeMap<String, String>,
    prior_xml: &str,
    styles: &ParsedStyleSheet,
) -> Value {
    let props = match tag {
        "tblPr" => format!("{prior_xml}<w:tr><w:tc><w:p/></w:tc></w:tr>"),
        "trPr" => format!("<w:tr>{prior_xml}<w:tc><w:p/></w:tc></w:tr>"),
        _ => format!("<w:tr><w:tc>{prior_xml}<w:p/></w:tc></w:tr>"),
    };
    let table = format!(
        r#"<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{props}</w:tbl>"#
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
    let native = property(Some(prior_source), tag, xml, prior_scope);
    let mut result = match tag {
        "tblPr" => json!({ "nativeProperties": native,
            "style": previous.style, "backgroundColor": word_child(prior, "shd").and_then(|node| word_attribute(node, "fill")),
            "positioning": table_positioning::read(prior) }),
        "trPr" => {
            json!({"nativeProperties":native,"style":previous.rows.first().and_then(|row| row.style.as_ref())})
        }
        _ => {
            json!({"nativeProperties":native,"style":previous.rows.first().and_then(|row| row.cells.first()).and_then(|cell| cell.style.as_ref())})
        }
    };
    if matches!(tag, "tblPr" | "trPr") {
        super::table_spacing::read_spacing(&mut result, Some(prior));
    } else if tag == "tcPr" {
        super::read_cell_text_properties(&mut result, Some(prior));
        super::table_spacing::read_margins(&mut result, Some(prior));
    }
    result
}
