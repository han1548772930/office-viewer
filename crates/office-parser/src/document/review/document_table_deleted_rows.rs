//! Project an independently deleted native row through the ordinary Duke table extractor.

use std::collections::{BTreeMap, HashMap, HashSet};

use duke_pages::parse::ParsedStyleSheet;
use duke_pages::{BlockDetails, BlockType, DocModel, DocModelMetadata, DocNode, DocumentBlock};
use duke_pages::{TableCellContentNode, TableNode, TableNodeType};
use office_io_common::chart_xml::Node;
use serde_json::{Value, json};

use crate::document_format_sidecar::Element;
use crate::document_paragraph_source::{self, ParagraphFormatSources};
use crate::document_text_fields;

use super::{property, scope, source_child, word, word_attribute, word_child};

const ARCHIVED_XML_LIMIT: usize = 2_000_000;

pub(super) struct Index<'a> {
    table: Option<(&'a str, &'a TableNode)>,
    rows: HashMap<usize, &'a duke_pages::revisions::ReviewRow>,
    units: usize,
    formats: Option<(&'a ParsedStyleSheet, &'a ParagraphFormatSources)>,
    field_ids: &'a HashMap<String, String>,
}

impl<'a> Index<'a> {
    pub(super) fn new(
        table: Option<(&'a str, &'a TableNode)>,
        formats: Option<(&'a ParsedStyleSheet, &'a ParagraphFormatSources)>,
        field_ids: &'a HashMap<String, String>,
    ) -> Self {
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
            formats,
            field_ids,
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
        let field_ids = field_bookmarks(native, self.field_ids)?;
        let formats = self.formats.filter(|(styles, _)| {
            document_paragraph_source::table_has_no_paragraph_cascade(table, styles)
        });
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
        let mut archive = DocModel {
            metadata,
            nodes: vec![DocNode::Table(TableNode {
                block_id: Some(id.clone()),
                r#type: TableNodeType::Table,
                rows: vec![physical_row],
                style: table.style.clone(),
                review_rows: None,
                source_xml: None,
                source_text_patches: None,
            })],
        };
        let empty_styles;
        let styles = if let Some((styles, _)) = self.formats {
            styles
        } else {
            empty_styles = ParsedStyleSheet::empty();
            &empty_styles
        };
        let mut document =
            crate::document_block_extraction::extract_with_resources(&mut archive, None, styles);
        let projected = document.blocks.last_mut()?;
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
        let DocNode::Table(owned) = archive.nodes.first_mut()? else {
            return None;
        };
        let owned = &mut owned.rows.first_mut()?.cells;
        if owned.len() != cells.len() {
            return None;
        }
        for ((cell, authored), (source, actual)) in cells.iter_mut().zip(owned).zip(source_cells) {
            let namespaces = scope(source, namespaces);
            read_cell_content(
                cell,
                &mut authored.nodes,
                source,
                actual,
                xml,
                &namespaces,
                formats,
                self.field_ids,
            )?;
        }
        let has_fields = contains_fields(native);
        if has_fields {
            let restored = document_text_fields::restore_table_archive(
                &mut document,
                &archive,
                &field_ids,
                &id,
            );
            if restored.source.is_some() || !restored.warnings.is_empty() {
                return None;
            }
        }
        let mut projected = document.blocks.pop()?;
        let cells = if projected.children.first()?.r#type == BlockType::TableHead {
            &projected.children.first()?.children
        } else {
            &projected.children
        };
        let mut retained_fields = field_ids.values().map(String::as_str).collect();
        if (has_fields && !cell_scoped_fields(cells, &mut retained_fields))
            || !retained_fields.is_empty()
        {
            return None;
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
        let cell_formats = cells
            .iter()
            .map(|cell| {
                cell.children.iter().map(|block| {
            let details = block.details.to_json_value();
            let proof = &details["officeParagraphFormatRevision"];
            if proof.is_null() { Value::Null } else {
                json!({"sourceId":proof["sourceId"],"author":proof["author"],"date":proof["date"],
                    "sourceAuthorId":proof["sourceAuthorId"],"properties":proof["properties"]})
            }
        }).collect::<Vec<_>>()
            })
            .collect::<Vec<_>>();
        let mut details = projected.details.to_json_value();
        details["rowCount"] = json!(1);
        details["nativeTableProperties"] = json!({"version": 1, "rows": [properties]});
        projected.details = BlockDetails::Raw(details);
        self.units += source.len();
        let has_nested_tables = native
            .descendants("tbl")
            .into_iter()
            .any(|node| word(node, "tbl"));
        let structure_xml = if has_fields || has_nested_tables {
            let complete =
                crate::document_native_xml::complete_fragment(xml, raw, namespaces).ok()?;
            if complete.len() > ARCHIVED_XML_LIMIT {
                return None;
            }
            Some(complete)
        } else {
            None
        };
        Some(json!({
            "sourceIndex": index, "beforeIndex": before_index, "marker": marker,
            "cellTexts": cell_texts, "cellRevisions": cell_revisions, "cellFormats": cell_formats,
            "structureXml": structure_xml,
            "table": projected
        }))
    }
}

fn read_cell_content(
    cell: &mut DocumentBlock,
    authored: &mut [TableCellContentNode],
    raw: &Element,
    native: &Node,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
    formats: Option<(&ParsedStyleSheet, &ParagraphFormatSources)>,
    field_ids: &HashMap<String, String>,
) -> Option<()> {
    let items = raw
        .children
        .iter()
        .zip(&native.children)
        .filter(|(_, node)| word(node, "p") || word(node, "tbl"));
    if cell.children.len() != items.clone().count() || authored.len() != cell.children.len() {
        return None;
    }
    for ((block, author), (raw, native)) in cell.children.iter_mut().zip(authored).zip(items) {
        match author {
            TableCellContentNode::Paragraph(author) if word(native, "p") => {
                author.source_xml =
                    Some(crate::document_native_xml::complete_fragment(xml, raw, namespaces).ok()?);
                paragraph_source(block, raw, native, xml, namespaces, formats)?;
            }
            TableCellContentNode::Table(author)
                if word(native, "tbl") && block.r#type == BlockType::Table =>
            {
                let fragment =
                    crate::document_native_xml::complete_fragment(xml, raw, namespaces).ok()?;
                let nested_scope = scope(raw, namespaces);
                let mut properties =
                    super::native_properties(&fragment, None, None, None, field_ids).ok()?;
                if properties["rows"].as_array()?.len() != author.rows.len() {
                    return None;
                }
                let nested_formats = formats.filter(|(styles, _)| {
                    document_paragraph_source::table_has_no_paragraph_cascade(author, styles)
                });
                let mut cells = block.children.iter_mut().flat_map(|child| {
                    let content = if child.r#type == BlockType::TableHead {
                        child.children.as_mut_slice()
                    } else {
                        std::slice::from_mut(child)
                    };
                    content.iter_mut()
                });
                let rows = raw
                    .children
                    .iter()
                    .zip(&native.children)
                    .filter(|(_, node)| word(node, "tr"));
                if rows.clone().count() != author.rows.len() {
                    return None;
                }
                for (row, (source, actual)) in author.rows.iter_mut().zip(rows) {
                    let row_scope = scope(source, &nested_scope);
                    let source_cells = source
                        .children
                        .iter()
                        .zip(&actual.children)
                        .filter(|(_, node)| word(node, "tc"));
                    if row.cells.len() != source_cells.clone().count() {
                        return None;
                    }
                    for (cell, (source, actual)) in row.cells.iter_mut().zip(source_cells) {
                        let cell_scope = scope(source, &row_scope);
                        read_cell_content(
                            cells.next()?,
                            &mut cell.nodes,
                            source,
                            actual,
                            xml,
                            &cell_scope,
                            nested_formats,
                            field_ids,
                        )?;
                    }
                }
                if cells.next().is_some() {
                    return None;
                }
                drop(cells);
                crate::document_table_merges::restore(block, &mut properties).ok()?;
                let mut details = block.details.to_json_value();
                details["nativeTableProperties"] = properties;
                block.details = BlockDetails::Raw(details);
            }
            _ => return None,
        }
    }
    Some(())
}

fn paragraph_source(
    block: &mut DocumentBlock,
    raw: &Element,
    native: &Node,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
    formats: Option<(&ParsedStyleSheet, &ParagraphFormatSources)>,
) -> Option<()> {
    if !matches!(block.details, BlockDetails::Paragraph(_)) {
        return None;
    }
    let namespaces = scope(raw, namespaces);
    let mut details = block.details.to_json_value();
    restore_inline_revisions(block, &mut details, native)?;
    // Removed rows have no live SourceAddress. Carry only the parser tokens
    // until the package's drawing owners become available to restore_markers.
    let mut markers = Vec::new();
    for node in native.descendants("t") {
        if !word(node, "t") { continue; }
        if node.attribute_ns(office_io_common::document_shape::SOURCE_NS, "shapeRefs").is_some() {
            return None;
        }
        if let Some(token) = node.attribute_ns(office_io_common::document_shape::SOURCE_NS, "shapeRef") {
            if node.text != "\u{fffc}" { return None; }
            markers.push(token);
        }
    }
    if !markers.is_empty() {
        // Refuse ambiguous literal U+FFFC and nested inline edits. This also
        // prevents a hidden revision from shifting an image to another run.
        if block.content.matches('\u{fffc}').count() != markers.len()
            || details.get("tableRowTextRevisions").is_some()
        {
            return None;
        }
        details["archivedDrawingTokens"] = json!(markers);
    }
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
        if word_child(props, "pPrChange").is_some() {
            let (styles, sources) = formats?;
            details["officeParagraphFormatRevision"] =
                sources.revision(raw, xml, &namespaces, styles).ok()??;
        }
    }
    if !contains_fields(native) {
        document_text_fields::restore_run_formats(
            &mut details,
            &xml[raw.start..raw.end],
            &block.content,
            &namespaces,
        )
        .ok()?;
    }
    block.details = BlockDetails::Raw(details);
    Some(())
}

fn cell_scoped_fields(cells: &[DocumentBlock], retained_fields: &mut HashSet<&str>) -> bool {
    cells.iter().all(|cell| {
        let ids = cell
            .children
            .iter()
            .filter(|block| block.r#type != BlockType::Table)
            .map(|block| block.id.as_str())
            .collect::<HashSet<_>>();
        let inside = |value: &Value| value.as_str().is_some_and(|id| ids.contains(id));
        cell.children.iter().all(|block| {
            if block.r#type == BlockType::Table {
                return block.children.iter().all(|child| {
                    if child.r#type == BlockType::TableHead {
                        cell_scoped_fields(&child.children, retained_fields)
                    } else {
                        cell_scoped_fields(std::slice::from_ref(child), retained_fields)
                    }
                });
            }
            let details = block.details.to_json_value();
            details.get("nativeFieldSource").is_none()
                && details["documentTextFields"]["fields"]
                    .as_array()
                    .into_iter()
                    .flatten()
                    .all(|field| {
                        if let Some(id) = field["id"].as_str() {
                            retained_fields.remove(id);
                        }
                        let packet = &field["metadata"]["source"]["instructionPacket"];
                        field.get("endBlockId").is_none_or(inside)
                            && (packet.is_null()
                                || inside(&packet["begin"]["blockId"])
                                    && packet["parts"]
                                        .as_array()
                                        .into_iter()
                                        .flatten()
                                        .all(|part| inside(&part["blockId"])))
                    })
        })
    })
}

fn ordinary_run(node: &Node, deleted: bool) -> bool {
    word(node, "r")
        && node.children.iter().all(|child| {
            word(child, "rPr") && ordinary_property(child)
                || !deleted && word(child, "ptab") && crate::parser::positioned_tab::declaration(child).is_ok()
                || ([
                    if deleted { "delText" } else { "t" },
                    "tab",
                    "br",
                    "cr",
                    "noBreakHyphen",
                    "softHyphen",
                    "fldChar",
                    "instrText",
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
        || contains_fields(node)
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
        } else if word(child, "tab") || word(child, "ptab") {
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

fn paragraph_properties(node: &Node) -> bool {
    let mut formats = 0;
    node.children.iter().all(|prop| {
        if !word(prop, "pPrChange") {
            return ordinary_property(prop);
        }
        formats += 1;
        formats == 1
            && prop.children.len() == 1
            && word(&prop.children[0], "pPr")
            && ordinary_property(&prop.children[0])
    })
}

fn contains_fields(node: &Node) -> bool {
    node.descendants("fldChar")
        .into_iter()
        .any(|node| word(node, "fldChar"))
        || node
            .descendants("fldSimple")
            .into_iter()
            .any(|node| word(node, "fldSimple"))
}

fn field_bookmarks(node: &Node, ids: &HashMap<String, String>) -> Option<HashMap<String, String>> {
    fn visit(
        node: &Node,
        ids: &HashMap<String, String>,
        open: &mut HashSet<i64>,
        keys: &mut HashMap<String, String>,
    ) -> Option<()> {
        if word(node, "bookmarkStart") {
            let id = word_attribute(node, "id")?.parse().ok()?;
            let name = word_attribute(node, "name")?;
            if !open.insert(id)
                || keys
                    .insert(name.to_owned(), ids.get(name)?.clone())
                    .is_some()
            {
                return None;
            }
        } else if word(node, "bookmarkEnd") {
            let id = word_attribute(node, "id")?.parse::<i64>().ok()?;
            if !open.remove(&id) {
                return None;
            }
        }
        for child in &node.children {
            visit(child, ids, open, keys)?;
        }
        Some(())
    }
    let mut open = HashSet::new();
    let mut keys = HashMap::new();
    visit(node, ids, &mut open, &mut keys)?;
    open.is_empty().then_some(keys)
}

fn ordinary_row(node: &Node) -> bool {
    fn field_content(node: &Node) -> bool {
        word(node, "fldSimple")
            && word_attribute(node, "instr").is_some()
            && node
                .children
                .iter()
                .all(|child| ordinary_run(child, false) || field_content(child))
    }
    fn field_bookmark(node: &Node) -> bool {
        (word(node, "bookmarkStart") || word(node, "bookmarkEnd")) && node.children.is_empty()
    }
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
                if word(item, "tbl") {
                    return item.children.iter().all(|child| {
                        if word(child, "tr") {
                            word_child(child, "trPr")
                                .is_none_or(|props| word_child(props, "del").is_none())
                                && ordinary_row(child)
                        } else {
                            (word(child, "tblPr") || word(child, "tblGrid"))
                                && ordinary_property(child)
                        }
                    });
                }
                let fields = contains_fields(item);
                word(item, "p")
                    && item.children.iter().all(|content| {
                        word(content, "pPr") && paragraph_properties(content)
                            || ordinary_run(content, false)
                            || !fields && review_wrapper(content).is_some()
                            || field_content(content)
                            || field_bookmark(content)
                    })
            })
    })
}
