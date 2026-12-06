//! Project an independently deleted native row through the ordinary Duke table extractor.

use std::collections::{BTreeMap, HashMap};

use duke_pages::{BlockDetails, BlockType, DocModel, DocModelMetadata, DocNode, DocumentBlock};
use duke_pages::{TableNode, TableNodeType, extract_document_blocks};
use office_io_common::chart_xml::Node;
use serde_json::{Value, json};

use crate::document_format_sidecar::Element;
use crate::document_text_fields;

use super::{property, scope, source_child, word, word_child};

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
        let archive = DocModel {
            metadata,
            nodes: vec![DocNode::Table(TableNode {
                block_id: Some(id),
                r#type: TableNodeType::Table,
                rows: vec![review.row.clone()],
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
        let mut details = projected.details.to_json_value();
        details["rowCount"] = json!(1);
        details["nativeTableProperties"] = json!({"version": 1, "rows": [properties]});
        projected.details = BlockDetails::Raw(details);
        self.units += source.len();
        Some(json!({
            "sourceIndex": index, "beforeIndex": before_index, "marker": marker,
            "cellTexts": cell_texts, "table": projected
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
                            && !["vMerge", "hMerge"].iter().any(|tag| word(prop, tag))
                    });
                }
                word(item, "p")
                    && item.children.iter().all(|content| {
                        word(content, "pPr") && ordinary_property(content)
                            || word(content, "r")
                                && content.children.iter().all(|run| {
                                    word(run, "rPr") && ordinary_property(run)
                                        || ["t", "tab", "br", "cr", "noBreakHyphen", "softHyphen"]
                                            .iter()
                                            .any(|tag| word(run, tag))
                                            && run.children.is_empty()
                                })
                    })
            })
    })
}
