//! Project an independently deleted native row through the ordinary Duke table extractor.

use std::collections::{BTreeMap, HashMap};

use duke_pages::{BlockDetails, BlockType, DocModel, DocModelMetadata, DocNode, DocumentBlock};
use duke_pages::{TableNode, TableNodeType, extract_document_blocks};
use office_io_common::chart_xml::Node;
use serde_json::{Value, json};

use crate::document_format_sidecar::Element;
use crate::document_text_fields;

use super::{property, scope, source_child, word, word_attribute, word_child};

const ARCHIVED_XML_LIMIT: usize = 2_000_000;

pub(super) struct Index<'a> {
    table: Option<(&'a str, &'a TableNode)>,
    rows: HashMap<usize, &'a duke_pages::revisions::ReviewRow>,
    units: usize,
}

impl<'a> Index<'a> {
    pub(super) fn new(table: Option<(&'a str, &'a TableNode)>) -> Self {
        let rows = table
            .and_then(|(_, table)| table.review_rows.as_ref())
            .into_iter()
            .flatten()
            .map(|row| (row.source_index, row))
            .collect();
        Self {
            table,
            rows,
            units: 0,
        }
    }

    pub(super) fn contains(&self, index: usize) -> bool {
        self.rows.contains_key(&index)
    }

    pub(super) fn read(
        &mut self,
        index: usize,
        before_index: usize,
        raw: &Element,
        native: &Node,
        xml: &str,
        namespaces: &BTreeMap<String, String>,
        properties: Value,
        marker: Value,
    ) -> Option<Value> {
        let review = self.rows.get(&index)?;
        let (table_id, table) = self.table?;
        let id = format!("{table_id}/removed-row/{index}");
        let source = &xml[raw.start..raw.end];
        if source != review.source_xml
            || !ordinary_row(native)
            || self.units.checked_add(source.len())? > ARCHIVED_XML_LIMIT
        {
            return None;
        }
        let metadata: DocModelMetadata = serde_json::from_value(json!({
            "sourceParts": 1, "warnings": [], "headerSections": [], "footerSections": [],
            "paragraphStyles": []
        }))
        .ok()?;
        let mut physical_row = review.row.clone();
        for cell in &mut physical_row.cells {
            if let Some(style) = cell.style.as_mut() {
                // The isolated row has no live merge anchor. Its physical
                // continuation evidence remains alongside the projected cells.
                style.v_merge_continuation = None;
                style.row_span = None;
            }
        }
        let archive = DocModel {
            metadata,
            nodes: vec![DocNode::Table(TableNode {
                block_id: Some(id),
                r#type: TableNodeType::Table,
                rows: vec![physical_row],
                style: table.style.clone(),
                review_rows: None,
                source_xml: None,
                source_text_patches: None,
            })],
        };
        let mut projected = extract_document_blocks(&archive).blocks.pop()?;
        if projected.r#type != BlockType::Table {
            return None;
        }
        let cells = if projected.children.first()?.r#type == BlockType::TableHead {
            &mut projected.children.first_mut()?.children
        } else {
            &mut projected.children
        };
        let source_cells = raw
            .children
            .iter()
            .zip(&native.children)
            .filter(|(_, node)| word(node, "tc"));
        if cells.len() != source_cells.clone().count() {
            return None;
        }
        for (cell, (source, actual)) in cells.iter_mut().zip(source_cells) {
            let namespaces = scope(source, namespaces);
            let paragraphs = source
                .children
                .iter()
                .zip(&actual.children)
                .filter(|(_, node)| word(node, "p"));
            if cell.children.len() != paragraphs.clone().count() {
                return None;
            }
            for (block, (raw, native)) in cell.children.iter_mut().zip(paragraphs) {
                paragraph_source(block, raw, native, xml, &namespaces)?;
            }
        }
        let cell_texts = cells
            .iter()
            .map(|cell| {
                cell.children
                    .iter()
                    .map(|block| block.content.as_str())
                    .collect::<Vec<_>>()
            })
            .collect::<Vec<_>>();
        let cell_texts = json!(cell_texts);
        let cell_revisions = cells
            .iter()
            .map(|cell| {
                cell.children
                    .iter()
                    .map(|block| {
                        let details = block.details.to_json_value();
                        details["tableRowTextRevisions"]
                            .as_array()
                            .map(|revisions| {
                                revisions
                                    .iter()
                                    .map(|revision| {
                                        let mut summary = revision.clone();
                                        if let Some(summary) = summary.as_object_mut() {
                                            summary.remove("runs");
                                        }
                                        summary
                                    })
                                    .collect::<Vec<_>>()
                            })
                            .unwrap_or_default()
                    })
                    .collect::<Vec<_>>()
            })
            .collect::<Vec<_>>();
        let mut details = projected.details.to_json_value();
        details["rowCount"] = json!(1);
        details["nativeTableProperties"] = json!({"version": 1, "rows": [properties]});
        projected.details = BlockDetails::Raw(details);
        self.units += source.len();
        Some(json!({
            "sourceIndex": index, "beforeIndex": before_index, "marker": marker,
            "cellTexts": cell_texts, "cellRevisions": cell_revisions, "table": projected
        }))
    }
}

fn paragraph_source(
    block: &mut DocumentBlock,
    raw: &Element,
    native: &Node,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
) -> Option<()> {
    if !matches!(block.details, BlockDetails::Paragraph(_)) {
        return None;
    }
    let namespaces = scope(raw, namespaces);
    let mut details = block.details.to_json_value();
    restore_inline_revisions(block, &mut details, native)?;
    let props = source_child(raw, native, "pPr");
    details["sourceFormat"] = property(props, "pPr", xml, &namespaces);
    if let Some((raw_props, props)) = props.zip(word_child(native, "pPr")) {
        let prop_namespaces = scope(raw_props, &namespaces);
        details["paragraphMarkSourceFormat"] = property(
            source_child(raw_props, props, "rPr"),
            "rPr",
            xml,
            &prop_namespaces,
        );
    }
    document_text_fields::restore_run_formats(
        &mut details,
        &xml[raw.start..raw.end],
        &block.content,
        &namespaces,
    )
    .ok()?;
    block.details = BlockDetails::Raw(details);
    Some(())
}

fn ordinary_run(node: &Node, deleted: bool) -> bool {
    word(node, "r")
        && node.children.iter().all(|child| {
            word(child, "rPr") && ordinary_property(child)
                || ([
                    if deleted { "delText" } else { "t" },
                    "tab",
                    "br",
                    "cr",
                    "noBreakHyphen",
                    "softHyphen",
                ]
                .iter()
                .any(|tag| word(child, tag))
                    && child.children.is_empty()
                    && (!word(child, "br")
                        || word_attribute(child, "type").is_none_or(|kind| kind == "textWrapping")))
        })
}

fn review_wrapper(node: &Node) -> Option<&str> {
    let (kind, deleted) = if word(node, "ins") {
        ("insertion", false)
    } else if word(node, "del") {
        ("deletion", true)
    } else {
        return None;
    };
    let source_id = word_attribute(node, "id")?;
    if source_id.parse::<i64>().is_err()
        || !node.text.trim().is_empty()
        || node.children.is_empty()
        || !node.children.iter().all(|run| ordinary_run(run, deleted))
        || node.expanded_attrs.iter().any(|(namespace, attributes)| {
            attributes.keys().any(|name| {
                !(namespace.is_empty() && name == "oouserid"
                    || Some(namespace.as_str()) == node.namespace.as_deref()
                        && matches!(name.as_str(), "author" | "date" | "id"))
            })
        })
        || node.attribute_ns("", "oouserid").is_some_and(|id| {
            id.trim().is_empty() || id.len() > 1024 || id.chars().any(char::is_control)
        })
    {
        return None;
    }
    Some(kind)
}

fn append_run_text(run: &Node, text: &mut String) {
    for child in &run.children {
        if word(child, "t") || word(child, "delText") {
            text.push_str(&child.text.replace("\r\n", " ").replace(['\r', '\n'], " "));
        } else if word(child, "tab") {
            text.push('\t');
        } else if word(child, "br") || word(child, "cr") {
            text.push('\n');
        } else if word(child, "noBreakHyphen") {
            text.push('\u{2011}');
        } else if word(child, "softHyphen") {
            text.push('\u{ad}');
        }
    }
}

fn restore_inline_revisions(
    block: &mut DocumentBlock,
    details: &mut Value,
    native: &Node,
) -> Option<()> {
    if !native
        .children
        .iter()
        .any(|node| word(node, "ins") || word(node, "del"))
    {
        return Some(());
    }
    let source = details["inlines"].as_array()?;
    let mut inline_start = 0;
    let mut source_text = String::new();
    let mut source_runs = Vec::with_capacity(source.len());
    for run in source {
        let text = run["text"].as_str()?;
        let end = inline_start + text.len();
        source_runs.push((inline_start, end, run, text));
        source_text.push_str(text);
        inline_start = end;
    }
    if source_text != block.content {
        return None;
    }
    let mut current = String::new();
    let mut previous = String::new();
    let (mut offset, mut index) = (0, 0);
    let mut output = Vec::new();
    let mut revisions = Vec::new();
    for child in &native.children {
        if word(child, "pPr") {
            continue;
        }
        let kind = review_wrapper(child);
        let mut text = String::new();
        if kind.is_some() {
            for run in &child.children {
                append_run_text(run, &mut text);
            }
            if text.is_empty() {
                return None;
            }
        } else {
            append_run_text(child, &mut text);
        }
        let source_start = previous.len();
        previous.push_str(&text);
        let source_end = previous.len();
        let start = offset;
        let mut run_offset = if kind == Some("deletion") { 0 } else { start };
        let mut runs = Vec::new();
        while let Some(&(left, right, run, text)) = source_runs.get(index) {
            if left >= source_end {
                break;
            }
            if right > source_start {
                let from = source_start.max(left) - left;
                let to = source_end.min(right) - left;
                let mut run = run.clone();
                let text = text.get(from..to)?;
                run["text"] = json!(text);
                run["start"] = json!(run_offset);
                run_offset += text.encode_utf16().count();
                run["end"] = json!(run_offset);
                runs.push(run);
            }
            if right > source_end {
                break;
            }
            index += 1;
        }
        if kind != Some("deletion") {
            offset += text.encode_utf16().count();
            current.push_str(&text);
            output.append(&mut runs);
        }
        if let Some(kind) = kind {
            let mut revision = json!({"kind":kind,"sourceId":word_attribute(child, "id")?,
                "author":word_attribute(child, "author"),"date":word_attribute(child, "date"),
                "sourceAuthorId":child.attribute_ns("", "oouserid"),"startOffset":start,"endOffset":offset,"text":text});
            if kind == "deletion" {
                revision["runs"] = json!(runs);
            }
            revisions.push(revision);
        }
    }
    if previous != source_text {
        return None;
    }
    block.content = current;
    details["inlines"] = json!(output);
    details["tableRowTextRevisions"] = json!(revisions);
    Some(())
}

fn ordinary_property(node: &Node) -> bool {
    !node.name.ends_with("Change")
        && ![
            "ins",
            "del",
            "moveTo",
            "moveFrom",
            "cellIns",
            "cellDel",
            "cellMerge",
            "sectPr",
            "numPr",
        ]
        .iter()
        .any(|tag| word(node, tag))
        && !node
            .expanded_attrs
            .keys()
            .any(|namespace| namespace.ends_with("/relationships"))
        && node.children.iter().all(ordinary_property)
}

fn ordinary_row(node: &Node) -> bool {
    node.children.iter().all(|child| {
        if word(child, "trPr") {
            return child.children.iter().all(|prop| {
                word(prop, "del")
                    || ordinary_property(prop)
                        && !["gridBefore", "gridAfter"]
                            .iter()
                            .any(|tag| word(prop, tag))
            });
        }
        word(child, "tc")
            && child.children.iter().all(|item| {
                if word(item, "tcPr") {
                    return item.children.iter().all(|prop| {
                        ordinary_property(prop)
                            && !word(prop, "hMerge")
                            && (!word(prop, "vMerge")
                                || matches!(
                                    word_attribute(prop, "val").unwrap_or("continue"),
                                    "continue" | "restart"
                                ))
                    });
                }
                word(item, "p")
                    && item.children.iter().all(|content| {
                        word(content, "pPr") && ordinary_property(content)
                            || ordinary_run(content, false)
                            || review_wrapper(content).is_some()
                    })
            })
    })
}
