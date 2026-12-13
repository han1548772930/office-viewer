//! Verify native wrapper order around zero-width note-body decoration.
use std::collections::{BTreeMap, HashMap};

use duke_pages::{
    BlockDetails, DocModel, DocumentBlock, DocumentRevision, RevisionKind, RevisionScope,
    StructuredDocument,
};
use office_io_common::chart_xml::{self, Node};
use office_io_common::document_content_controls::{word, word_attribute};
use office_io_common::document_note_source::{self, DocumentNoteKind, NOTE_EXTENSION_NAMESPACE};
use serde::Serialize;
use serde_json::Value;

use crate::document_format_sidecar::{self, Element};
use crate::document_native_xml;
use crate::document_notes::NativeNotes;
use crate::document_story_source;

#[path = "document_deleted_body_markers.rs"]
mod deleted_body_markers;

struct CustomMarker {
    id: String,
    offset: usize,
    notes: usize,
    runs: Vec<String>,
}

struct MarkerSource {
    kind: String,
    total: usize,
    custom: Vec<CustomMarker>,
}

/// Reuse the marker restoration proof, including canonical Word custom marks
/// split across runs. The boundary walker must not independently guess which
/// FootnoteReference-styled text was actually consumed as a decoration.
fn marker_sources(
    blocks: &[DocumentBlock],
    note_id: Option<i64>,
    output: &mut HashMap<document_story_source::SourceAddress, MarkerSource>,
) -> Result<(), String> {
    for block in blocks {
        let note_id = block.note_id.or(note_id);
        if let BlockDetails::Raw(details) = &block.details {
            if let Some(markers) = details["noteBodyMarkers"]["markers"].as_array() {
                let mut custom = Vec::new();
                for marker in markers {
                    let Some(runs) = marker["source"]["runs"].as_array() else {
                        continue;
                    };
                    let mut texts = Vec::new();
                    for run in runs {
                        let xml = run["sourceXml"]
                            .as_str()
                            .ok_or("DOCX_REVISION_BOUNDARY: custom marker run source is missing")?;
                        let canonical = document_format_sidecar::canonical_resource(xml, "w:r")?;
                        texts.push(
                            duke_pages::parse::parse_run_text_tokens(&canonical)
                                .into_iter()
                                .map(|token| token.text)
                                .collect::<String>(),
                        );
                    }
                    if texts.is_empty() || Some(texts.concat().as_str()) != marker["text"].as_str()
                    {
                        return Err("DOCX_REVISION_BOUNDARY: custom marker run source differs from its text".into());
                    }
                    let coordinate = |key: &str| {
                        marker[key]
                            .as_u64()
                            .and_then(|value| usize::try_from(value).ok())
                            .ok_or_else(|| {
                                format!("DOCX_REVISION_BOUNDARY: invalid custom marker {key}")
                            })
                    };
                    custom.push(CustomMarker {
                        id: marker["id"]
                            .as_str()
                            .ok_or("DOCX_REVISION_BOUNDARY: missing marker identity")?
                            .to_owned(),
                        offset: coordinate("sourceOffset")?,
                        notes: coordinate("sourceNoteReferenceCount")?,
                        runs: texts,
                    });
                }
                let source = block
                    .source_refs
                    .iter()
                    .find(|source| source.story == "footnote" || source.story == "endnote")
                    .ok_or("DOCX_REVISION_BOUNDARY: marker paragraph has no source owner")?;
                let key = document_story_source::SourceAddress::from_ref(source, note_id);
                if output
                    .insert(
                        key,
                        MarkerSource {
                            kind: details["noteBodyMarkers"]["kind"]
                                .as_str()
                                .ok_or("DOCX_REVISION_BOUNDARY: missing marker kind")?
                                .to_owned(),
                            total: markers.len(),
                            custom,
                        },
                    )
                    .is_some()
                {
                    return Err("DOCX_REVISION_BOUNDARY: duplicated marker source paragraph".into());
                }
            }
        }
        marker_sources(&block.children, note_id, output)?;
    }
    Ok(())
}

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
    #[serde(skip_serializing_if = "Option::is_none")]
    source_author_id: Option<String>,
    start_offset: usize,
    end_offset: usize,
    start_note_reference_count: usize,
    end_note_reference_count: usize,
    start_body_marker_count: usize,
    end_body_marker_count: usize,
    body_marker_total: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    deleted_body_marker: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    deleted_note_reference: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    move_name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    moved_note_reference: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    parent_deletion_source_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    retained_note_reference: Option<Value>,
}

struct Wrapper {
    kind: RevisionKind,
    id: Option<String>,
    author: Option<String>,
    source_author_id: Option<String>,
    date: Option<String>,
    start: Position,
    end: Position,
    deleted_marker: Option<Value>,
    deleted_note: Option<Value>,
    move_name: Option<String>,
    moved_note: Option<Value>,
    parent_deletion_source_id: Option<String>,
    retained_note: Option<Value>,
}

fn source_author_id(node: &Node) -> Option<String> {
    node.attribute_ns("", "oouserid")
        .filter(|id| !id.trim().is_empty() && id.len() <= 1024 && !id.chars().any(char::is_control))
        .map(str::to_owned)
}

#[derive(Default)]
struct Scan<'a> {
    position: Position,
    wrappers: Vec<Wrapper>,
    source: Option<&'a MarkerSource>,
    custom_index: usize,
    custom_run: usize,
    complete: bool,
    note_kind: &'a str,
    expected_custom: Option<&'a str>,
    move_name: Option<String>,
}

/// A pure moved reference occupies the complete named range. Only an exact
/// start/wrapper/end group can promote a run move to a note-entity movement.
fn exact_move_range(parent: &Node, index: usize) -> Option<String> {
    let wrapper = parent.children.get(index)?;
    let side = if word(wrapper, "moveFrom") {
        "moveFrom"
    } else if word(wrapper, "moveTo") {
        "moveTo"
    } else {
        return None;
    };
    let start = parent.children.get(index.checked_sub(1)?)?;
    let end = parent.children.get(index + 1)?;
    if !word(start, &format!("{side}RangeStart"))
        || !word(end, &format!("{side}RangeEnd"))
        || ["colFirst", "colLast", "displacedByCustomXml"]
            .iter()
            .any(|name| word_attribute(start, name).is_some())
        || !start.children.is_empty()
        || !end.children.is_empty()
    {
        return None;
    }
    let id = word_attribute(start, "id")?;
    id.parse::<i64>().ok()?;
    if word_attribute(end, "id") != Some(id) {
        return None;
    }
    let name = word_attribute(start, "name")?;
    (!name.trim().is_empty() && name.len() <= 1024 && !name.chars().any(char::is_control))
        .then(|| name.to_owned())
}

impl Scan<'_> {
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
            let fragment = document_native_xml::complete_fragment(xml, raw, &namespaces)?;
            let canonical = document_format_sidecar::canonical_resource(&fragment, "w:r")?;
            let tokens = duke_pages::parse::parse_run_text_tokens(&canonical);
            let custom =
                node.attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarker") == Some("custom");
            let identity = node
                .attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarkerIdHex")
                .map(document_note_source::decode_public_note_source_id)
                .transpose()?;
            let canonical_style = self.source.is_some_and(|source| {
                node.children
                    .iter()
                    .filter(|child| word(child, "rPr"))
                    .flat_map(|properties| &properties.children)
                    .any(|style| {
                        word(style, "rStyle")
                            && word_attribute(style, "val")
                                == Some(if source.kind == "footnote" {
                                    "FootnoteReference"
                                } else {
                                    "EndnoteReference"
                                })
                    })
            });
            let expected = self
                .source
                .and_then(|source| source.custom.get(self.custom_index));
            let candidate = expected.filter(|marker| {
                self.custom_run > 0
                    || marker.offset == self.position.offset && marker.notes == self.position.notes
            });
            let is_custom = candidate.is_some_and(|marker| {
                (custom || canonical_style)
                    && (!custom || identity.as_deref() == Some(marker.id.as_str()))
                    && node
                        .children
                        .iter()
                        .all(|child| word(child, "rPr") || word(child, "t") || word(child, "sym"))
                    && tokens.iter().all(|token| token.note_reference.is_none())
                    && marker.runs.get(self.custom_run).is_some_and(|text| {
                        tokens
                            .iter()
                            .map(|token| token.text.as_str())
                            .collect::<String>()
                            == *text
                    })
            });
            if is_custom {
                if self.custom_run == 0 {
                    self.position.markers += 1;
                }
                self.custom_run += 1;
                if candidate.is_some_and(|marker| self.custom_run == marker.runs.len()) {
                    self.custom_index += 1;
                    self.custom_run = 0;
                }
            } else if custom || self.custom_run > 0 {
                self.complete = false;
                return Ok(());
            } else {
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
            // Duke emits tokens for regular tabs only. The projection used by
            // block extraction also owns one UTF-16 unit per valid Word ptab.
            for tab in node.children.iter().filter(|child| word(child, "ptab")) {
                if crate::parser::positioned_tab::declaration(tab).is_err() {
                    self.complete = false;
                    continue;
                }
                self.position.offset = self.position.offset.checked_add(1)
                    .ok_or("DOCX_REVISION_BOUNDARY: positioned tab offset overflow")?;
            }
            for token in tokens {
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
        } else if word(node, "moveFrom") {
            Some(RevisionKind::MoveFrom)
        } else if word(node, "moveTo") {
            Some(RevisionKind::MoveTo)
        } else {
            None
        };
        if let Some(kind) = kind {
            if nested || self.custom_run > 0 {
                self.complete = false;
                return Ok(());
            }
            let start = self.position;
            let move_name = self.move_name.take();
            let moved_note = if move_name.is_some()
                && matches!(kind, RevisionKind::MoveFrom | RevisionKind::MoveTo)
            {
                crate::document_notes::deleted_note_reference(raw, node, xml, &namespaces)?
            } else {
                None
            };
            let deleted_marker = if kind == RevisionKind::Deletion
                && matches!(self.note_kind, "footnote" | "endnote")
            {
                deleted_body_markers::read(
                    raw,
                    node,
                    xml,
                    &namespaces,
                    self.note_kind,
                    self.expected_custom,
                )?
            } else {
                None
            };
            let deleted_note = if kind == RevisionKind::Deletion {
                crate::document_notes::deleted_note_reference(raw, node, xml, &namespaces)?
            } else {
                None
            };
            if let Some(reference) = deleted_note.as_ref() {
                if let Some(index) = crate::document_notes::contained_note_reference_revision(node)
                {
                    let child = &node.children[index];
                    let move_name = exact_move_range(node, index);
                    self.wrappers.push(Wrapper {
                        kind: if word(child, "moveTo") {
                            RevisionKind::MoveTo
                        } else {
                            RevisionKind::Insertion
                        },
                        id: word_attribute(child, "id").map(str::to_owned),
                        author: word_attribute(child, "author").map(str::to_owned),
                        source_author_id: source_author_id(child),
                        date: word_attribute(child, "date").map(str::to_owned),
                        start,
                        end: start,
                        deleted_marker: None,
                        deleted_note: None,
                        moved_note: move_name.as_ref().map(|_| reference.clone()),
                        move_name,
                        parent_deletion_source_id: word_attribute(node, "id").map(str::to_owned),
                        retained_note: Some(reference.clone()),
                    });
                }
            }
            if matches!(kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
                for (raw, child) in raw.children.iter().zip(&node.children) {
                    self.visit(raw, child, xml, &namespaces, true)?;
                }
            }
            self.wrappers.push(Wrapper {
                kind,
                id: word_attribute(node, "id").map(str::to_owned),
                author: word_attribute(node, "author").map(str::to_owned),
                source_author_id: source_author_id(node),
                date: word_attribute(node, "date").map(str::to_owned),
                start,
                end: self.position,
                deleted_marker,
                deleted_note,
                move_name,
                moved_note,
                parent_deletion_source_id: None,
                retained_note: None,
            });
            if self.custom_run > 0 {
                self.complete = false;
            }
            return Ok(());
        }
        if node.name == "AlternateContent" {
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
            for (index, (raw, child)) in raw.children.iter().zip(&node.children).enumerate() {
                self.move_name = exact_move_range(node, index);
                self.visit(raw, child, xml, &namespaces, nested)?;
            }
        }
        Ok(())
    }
}

pub(super) fn collect(
    revisions: &[DocumentRevision],
    model: &DocModel,
    restored: &StructuredDocument,
    native_notes: &NativeNotes,
) -> Result<Vec<RevisionBoundary>, String> {
    let mut output = Vec::new();
    let mut by_owner = HashMap::new();
    for revision in revisions {
        if revision.scope == RevisionScope::Text && revision.source_refs.len() == 1 {
            let reference = &revision.source_refs[0];
            by_owner
                .entry((
                    reference.part_name.as_str(),
                    reference.story.as_str(),
                    reference.node_id.as_str(),
                ))
                .or_insert_with(Vec::new)
                .push(revision);
        }
    }
    let mut marker_sources_by_address = HashMap::new();
    marker_sources(&restored.blocks, None, &mut marker_sources_by_address)?;
    for story in document_story_source::stories(model) {
        let note_story = matches!(story.story, "footnote" | "endnote");
        let expected_custom = story.note_id.and_then(|id| {
            let kind = match story.story {
                "footnote" => DocumentNoteKind::Footnote,
                "endnote" => DocumentNoteKind::Endnote,
                _ => return None,
            };
            native_notes
                .definitions
                .get(&(kind, id))?
                .custom_mark
                .as_deref()
        });
        let mut namespaces = document_native_xml::standard_word_namespaces();
        if let Some(inherited) = native_notes.namespaces.get(story.part) {
            namespaces.extend(inherited.clone());
        }
        for (address, paragraph) in document_story_source::collect(&story).paragraphs {
            let Some(source) = paragraph.source_xml.as_deref() else {
                continue;
            };
            if !note_story
                && !source.contains("footnoteReference")
                && !source.contains("endnoteReference")
                && !source.contains("oouserid")
            {
                continue;
            }
            let Some(candidates) = by_owner.get(&(
                address.part.as_str(),
                address.story.as_str(),
                address.node_id.as_str(),
            )) else {
                continue;
            };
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
                source: marker_sources_by_address.get(&address),
                note_kind: story.story,
                expected_custom,
                ..Scan::default()
            };
            scan.visit(&raw, &root, &xml, &BTreeMap::new(), false)?;
            if !scan.complete
                || scan.position.markers == 0
                    && !scan.wrappers.iter().any(|wrapper| {
                        wrapper.deleted_marker.is_some()
                            || wrapper.deleted_note.is_some()
                            || wrapper.moved_note.is_some()
                            || wrapper.source_author_id.is_some()
                    })
                || scan.custom_run > 0
                || !scan.source.map_or(scan.position.markers == 0, |source| {
                    source.total == scan.position.markers
                        && source.custom.len() == scan.custom_index
                })
            {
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
                            && (!matches!(
                                wrapper.kind,
                                RevisionKind::MoveFrom | RevisionKind::MoveTo
                            ) || wrapper.move_name.is_some()
                                && wrapper.move_name == revision.move_name)
                            && reference.start == Some(wrapper.start.offset)
                            && reference.end == Some(wrapper.end.offset)
                    })
                    .collect::<Vec<_>>();
                if let [wrapper] = matches.as_slice() {
                    output.push(RevisionBoundary {
                        id: revision.id.clone(),
                        source_author_id: wrapper.source_author_id.clone(),
                        start_offset: wrapper.start.offset,
                        end_offset: wrapper.end.offset,
                        start_note_reference_count: wrapper.start.notes,
                        end_note_reference_count: wrapper.end.notes,
                        start_body_marker_count: wrapper.start.markers,
                        end_body_marker_count: wrapper.end.markers,
                        body_marker_total: scan.position.markers,
                        deleted_body_marker: wrapper.deleted_marker.clone(),
                        deleted_note_reference: wrapper.deleted_note.clone(),
                        move_name: wrapper.move_name.clone(),
                        moved_note_reference: wrapper.moved_note.clone(),
                        parent_deletion_source_id: wrapper.parent_deletion_source_id.clone(),
                        retained_note_reference: wrapper.retained_note.clone(),
                    });
                }
            }
        }
    }
    Ok(output)
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use office_io_common::chart_xml;

    use super::{CustomMarker, MarkerSource, Scan};
    use crate::document_format_sidecar;

    fn source() -> MarkerSource {
        MarkerSource {
            kind: "footnote".into(),
            total: 1,
            custom: vec![CustomMarker {
                id: "canonical".into(),
                offset: 0,
                notes: 0,
                runs: vec!["*".into(), "*".into()],
            }],
        }
    }

    fn scan<'a>(source: &'a MarkerSource, children: &str) -> Scan<'a> {
        let xml = format!(
            "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{children}</w:p>"
        );
        let raw = document_format_sidecar::parse_xml(&xml).expect("valid fixture XML");
        let root = chart_xml::parse(&xml).expect("valid fixture namespace tree");
        let mut scan = Scan {
            source: Some(source),
            complete: true,
            ..Scan::default()
        };
        scan.visit(&raw, &root, &xml, &BTreeMap::new(), false)
            .expect("native boundary scan");
        scan
    }

    const MARK: &str =
        "<w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:t>*</w:t></w:r>";
    const DELETION: &str =
        "<w:del w:id=\"1\" w:author=\"Mira\"><w:r><w:delText>X</w:delText></w:r></w:del>";

    #[test]
    fn canonical_split_custom_marker_earns_one_position_without_extension_attributes() {
        let source = source();
        let result = scan(&source, &format!("{DELETION}{MARK}{MARK}{DELETION}"));
        assert!(
            result.complete,
            "restored canonical source proves the entire custom marker"
        );
        assert_eq!(
            result.position.markers, 1,
            "two source runs form one independent marker"
        );
        assert_eq!(
            result.custom_index, 1,
            "the restored marker is consumed exactly once"
        );
        assert_eq!(
            result.wrappers[0].start.markers, 0,
            "first deletion is before decoration"
        );
        assert_eq!(
            result.wrappers[1].start.markers, 1,
            "second deletion is after decoration"
        );
        assert_eq!(
            result.wrappers[1].start.offset, 2,
            "source offsets include the custom text until DTO projection"
        );
    }

    #[test]
    fn a_wrapper_splitting_one_custom_marker_cannot_prove_plain_text_revision_affinity() {
        let source = source();
        let result = scan(&source, &format!("{MARK}{DELETION}{MARK}"));
        assert!(
            !result.complete,
            "an internal marker revision needs structural semantics"
        );
    }

    #[test]
    fn unrelated_styled_text_cannot_substitute_for_the_restored_marker_source() {
        let source = source();
        let other = MARK.replace(">*<", ">?<");
        let result = scan(&source, &format!("{other}{other}{DELETION}"));
        assert_eq!(
            result.custom_index, 0,
            "mismatched native content leaves the marker proof unresolved"
        );
        assert_eq!(
            result.position.markers, 0,
            "style alone never establishes a body marker"
        );
    }
}
