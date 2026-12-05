//! Verify native wrapper order around zero-width note-body decoration.
use std::collections::BTreeMap;

use duke_pages::{DocModel, DocumentRevision, OoxmlPackage, RevisionKind, RevisionScope};
use office_io_common::chart_xml::{self, Node};
use office_io_common::document_content_controls::{word, word_attribute};
use office_io_common::document_note_source::NOTE_EXTENSION_NAMESPACE;
use serde::Serialize;

use crate::document_format_sidecar::{self, Element};
use crate::document_native_xml;
use crate::document_story_source;

#[derive(Clone, Copy, Default)]
struct Position {
    offset: usize,
    notes: usize,
    markers: usize,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct RevisionBoundary {
    id: String,
    start_offset: usize,
    end_offset: usize,
    start_note_reference_count: usize,
    end_note_reference_count: usize,
    start_body_marker_count: usize,
    end_body_marker_count: usize,
    body_marker_total: usize,
}

struct Wrapper {
    kind: RevisionKind,
    id: Option<String>,
    author: Option<String>,
    date: Option<String>,
    start: Position,
    end: Position,
}

#[derive(Default)]
struct Scan {
    position: Position,
    wrappers: Vec<Wrapper>,
    previous_custom: Option<String>,
    complete: bool,
}

impl Scan {
    fn visit(
        &mut self,
        raw: &Element,
        node: &Node,
        xml: &str,
        inherited: &BTreeMap<String, String>,
        nested: bool,
    ) -> Result<(), String> {
        let namespaces = document_native_xml::scope(raw, inherited);
        if word(node, "pPr") || word(node, "rPr") || word(node, "sdtPr") || word(node, "sdtEndPr") {
            return Ok(());
        }
        if word(node, "r") {
            let custom =
                node.attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarker") == Some("custom");
            let identity = node.attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarkerIdHex");
            if custom {
                let Some(identity) = identity else {
                    self.complete = false;
                    return Ok(());
                };
                if self.previous_custom.as_deref() != Some(identity) {
                    self.position.markers += 1;
                }
                self.previous_custom = Some(identity.to_owned());
            } else {
                self.previous_custom = None;
                self.position.markers += node
                    .children
                    .iter()
                    .filter(|child| word(child, "footnoteRef") || word(child, "endnoteRef"))
                    .count();
            }
            if node
                .children
                .iter()
                .any(|child| word(child, "drawing") || word(child, "pict") || word(child, "object"))
            {
                self.complete = false;
            }
            let fragment = document_native_xml::complete_fragment(xml, raw, &namespaces)?;
            let canonical = document_format_sidecar::canonical_resource(&fragment, "w:r")?;
            for token in duke_pages::parse::parse_run_text_tokens(&canonical) {
                self.position.offset = self
                    .position
                    .offset
                    .checked_add(token.text.encode_utf16().count())
                    .ok_or("DOCX_REVISION_BOUNDARY: text offset overflow")?;
                if token.note_reference.is_some() {
                    self.position.notes += 1;
                }
            }
            return Ok(());
        }
        let kind = if word(node, "ins") {
            Some(RevisionKind::Insertion)
        } else if word(node, "del") {
            Some(RevisionKind::Deletion)
        } else {
            None
        };
        if let Some(kind) = kind {
            if nested {
                self.complete = false;
                return Ok(());
            }
            let start = self.position;
            self.previous_custom = None;
            if kind == RevisionKind::Insertion {
                for (raw, child) in raw.children.iter().zip(&node.children) {
                    self.visit(raw, child, xml, &namespaces, true)?;
                }
            }
            self.wrappers.push(Wrapper {
                kind,
                id: word_attribute(node, "id").map(str::to_owned),
                author: word_attribute(node, "author").map(str::to_owned),
                date: word_attribute(node, "date").map(str::to_owned),
                start,
                end: self.position,
            });
            self.previous_custom = None;
            return Ok(());
        }
        if word(node, "moveFrom") || word(node, "moveTo") || node.name == "AlternateContent" {
            self.complete = false;
            return Ok(());
        }
        if [
            "p",
            "hyperlink",
            "sdt",
            "sdtContent",
            "smartTag",
            "customXml",
            "fldSimple",
            "dir",
            "bdo",
        ]
        .iter()
        .any(|name| word(node, name))
        {
            for (raw, child) in raw.children.iter().zip(&node.children) {
                self.visit(raw, child, xml, &namespaces, nested)?;
            }
        }
        Ok(())
    }
}

pub(super) fn collect(
    revisions: &[DocumentRevision],
    model: &DocModel,
    package: Option<&OoxmlPackage>,
) -> Result<Vec<RevisionBoundary>, String> {
    let mut output = Vec::new();
    for story in document_story_source::stories(model) {
        if story.story != "footnote" && story.story != "endnote" {
            continue;
        }
        let mut namespaces = document_native_xml::standard_word_namespaces();
        if let Some(part) = package.and_then(|package| package.parts.get(story.part)) {
            namespaces.extend(document_native_xml::opening_namespaces(&part.content)?);
        }
        for (address, paragraph) in document_story_source::collect(&story).paragraphs {
            let Some(source) = paragraph.source_xml.as_deref() else {
                continue;
            };
            let candidates = revisions
                .iter()
                .filter(|revision| {
                    revision.scope == RevisionScope::Text
                        && revision.source_refs.len() == 1
                        && revision.source_refs[0].part_name == address.part
                        && revision.source_refs[0].story == address.story
                        && revision.source_refs[0].node_id == address.node_id
                })
                .collect::<Vec<_>>();
            if candidates.is_empty() {
                continue;
            }
            let raw = document_format_sidecar::parse_xml(source)?;
            let xml = document_native_xml::complete_fragment(
                source,
                &raw,
                &document_native_xml::scope(&raw, &namespaces),
            )?;
            let raw = document_format_sidecar::parse_xml(&xml)?;
            let root = chart_xml::parse(&xml)?;
            let mut scan = Scan {
                complete: true,
                ..Scan::default()
            };
            scan.visit(&raw, &root, &xml, &BTreeMap::new(), false)?;
            if !scan.complete || scan.position.markers == 0 {
                continue;
            }
            for revision in candidates {
                let reference = &revision.source_refs[0];
                let matches = scan
                    .wrappers
                    .iter()
                    .filter(|wrapper| {
                        wrapper.kind == revision.kind
                            && wrapper.id == revision.source_id
                            && wrapper.author == revision.author
                            && wrapper.date == revision.date
                            && reference.start == Some(wrapper.start.offset)
                            && reference.end == Some(wrapper.end.offset)
                    })
                    .collect::<Vec<_>>();
                if let [wrapper] = matches.as_slice() {
                    output.push(RevisionBoundary {
                        id: revision.id.clone(),
                        start_offset: wrapper.start.offset,
                        end_offset: wrapper.end.offset,
                        start_note_reference_count: wrapper.start.notes,
                        end_note_reference_count: wrapper.end.notes,
                        start_body_marker_count: wrapper.start.markers,
                        end_body_marker_count: wrapper.end.markers,
                        body_marker_total: scan.position.markers,
                    });
                }
            }
        }
    }
    Ok(output)
}
