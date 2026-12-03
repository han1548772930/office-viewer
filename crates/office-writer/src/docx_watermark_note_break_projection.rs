//! Note page-break runs consume two native lines instead of changing physical
//! pages. The current auxiliary layout publishes their remaining column extent;
//! the complete note subtree stays owned by the existing guarded inverse.
use std::collections::{BTreeMap, BTreeSet};

use office_io_common::conditional_format_xml::{self as native, Element};
use office_io_common::document_note_source::{self as note_source, NOTE_EXTENSION_NAMESPACE};
use office_io_common::document_watermark::WORD_NS;
use office_io_common::document_watermark_page_flow::{self as flow, Replacement};
use serde::Deserialize;
use serde_json::Value;

use super::super::{self as docx, NoteKind, WriteContext, block_hosts, table_writer};
use super::{self as watermark, PhysicalEvent};
use crate::ExportError;

const PRIVATE: &str = "urn:office-studio:note-page-flow-internal:1";

#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct Projection {
    note_kind: String,
    note_id: String,
    block_id: String,
    before_page_index: u32,
    after_page_index: u32,
    before_page_number: u32,
    after_page_number: u32,
    column_width: f64,
    available_height: f64,
    before_top: f64,
    after_top: f64,
    page_width: f64,
    page_height: f64,
}

impl Projection {
    fn validate(&self) -> Result<NoteKind, ExportError> {
        let kind = match self.note_kind.as_str() {
            "footnote" => NoteKind::Footnote,
            "endnote" => NoteKind::Endnote,
            _ => return Err(watermark::invalid("note break source kind")),
        };
        if [&self.note_id, &self.block_id].iter().any(|id| {
            id.trim().is_empty() || id.len() > 4096 || id.chars().any(|ch| ch.is_control())
        }) || self.before_page_index >= 39_999
            || self.after_page_index != self.before_page_index + 1
            || [self.before_page_number, self.after_page_number]
                .iter()
                .any(|number| !(1..=2_147_483_647).contains(number))
            || [
                self.column_width,
                self.available_height,
                self.before_top,
                self.after_top,
                self.page_width,
                self.page_height,
            ]
            .iter()
            .any(|value| !value.is_finite() || !(0.0..=1e6).contains(value))
            || self.column_width < 1.0
            || self.page_width < 1.0
            || self.page_height < 1.0
            || self.column_width > self.page_width + 1e-6
            || self.available_height > self.page_height + 1e-6
            || self.before_top > self.page_height + 1e-6
            || self.after_top > self.page_height + 1e-6
        {
            return Err(watermark::invalid(
                "note break source identity/page/column geometry",
            ));
        }
        Ok(kind)
    }

    fn line_twips(&self) -> i64 {
        // Word retains a line before the break and the paragraph's trailing
        // line. Rounding each half introduces at most one twip of flow error.
        (self.available_height * 15.0 / 2.0).round().max(1.0) as i64
    }
}

struct Source {
    native_id: i64,
    projection: Projection,
}

#[derive(Default)]
pub(super) struct Plan {
    parts: BTreeMap<String, BTreeMap<String, Source>>,
    processed: BTreeSet<String>,
}

impl Plan {
    pub fn register(
        &mut self,
        projections: Vec<Projection>,
        model: &Value,
        context: &WriteContext<'_>,
    ) -> Result<Vec<(String, PhysicalEvent)>, ExportError> {
        if projections.len() > 4096 || !self.parts.is_empty() {
            return Err(watermark::invalid(
                "note break projection budget/duplicate plan",
            ));
        }
        let mut events = Vec::with_capacity(projections.len());
        let mut previous = BTreeMap::<(NoteKind, String), u32>::new();
        for projection in projections {
            let kind = projection.validate()?;
            let collection = if kind == NoteKind::Footnote {
                "footnotes"
            } else {
                "endnotes"
            };
            let part = format!("word/{collection}.xml");
            let notes = docx::get(model, collection);
            let note = notes
                .as_object()
                .and_then(|notes| notes.get(&projection.note_id))
                .or_else(|| {
                    notes.as_array().and_then(|notes| {
                        notes.iter().find(|note| {
                            docx::get(note, "id").as_str() == Some(projection.note_id.as_str())
                        })
                    })
                })
                .ok_or_else(|| watermark::invalid("note break author owner vanished"))?;
            if docx::get(note, "id").as_str() != Some(projection.note_id.as_str()) {
                return Err(watermark::invalid("note break author owner identity"));
            }
            let blocks = block_hosts::content_blocks(docx::get(note, "content"))?
                .ok_or_else(|| watermark::invalid("note break author blocks vanished"))?;
            if count_break(blocks, &projection.block_id, 0)? != 1 {
                return Err(watermark::invalid(
                    "note break source is not a unique current authored break",
                ));
            }
            let native_id = *context
                .note_ids
                .get(&(kind, projection.note_id.clone()))
                .ok_or_else(|| watermark::invalid("note break native note allocation vanished"))?;
            let owner = (kind, projection.note_id.clone());
            if previous
                .get(&owner)
                .is_some_and(|page| projection.before_page_index < *page)
            {
                return Err(watermark::invalid("note break source physical order"));
            }
            previous.insert(owner, projection.after_page_index);
            let key = note_source::encode_public_note_source_id(&projection.block_id);
            let marker = format!(
                "<officeNoteFlow:source xmlns:officeNoteFlow=\"{PRIVATE}\" \
                 noteId=\"{native_id}\" blockIdHex=\"{key}\"/>"
            );
            events.push((
                projection.block_id.clone(),
                PhysicalEvent {
                    owner: part.clone(),
                    offset: 0,
                    xml: marker,
                },
            ));
            if self
                .parts
                .entry(part)
                .or_default()
                .insert(
                    key,
                    Source {
                        native_id,
                        projection,
                    },
                )
                .is_some()
            {
                return Err(watermark::invalid("duplicate note break source identity"));
            }
        }
        Ok(events)
    }

    pub fn parts(&self) -> impl Iterator<Item = &String> {
        self.parts.keys()
    }

    pub fn has_pending(&self) -> bool {
        self.parts.keys().any(|part| !self.processed.contains(part))
    }

    pub fn project(
        &mut self,
        part: &str,
        root: &mut Element,
        original: &Element,
        replacements: &mut Vec<Replacement>,
    ) -> Result<(), ExportError> {
        let Some(sources) = self.parts.get(part) else {
            return Ok(());
        };
        if self.processed.contains(part) {
            return Err(watermark::invalid("note break native part projected twice"));
        }
        let name = if part == "word/footnotes.xml" {
            "footnote"
        } else {
            "endnote"
        };
        let ids = sources
            .values()
            .map(|source| source.native_id)
            .collect::<BTreeSet<_>>();
        let mut consumed = BTreeSet::new();
        for id in ids {
            let index = unique_note(root, name, id)?;
            let original_index = unique_note(original, name, id)?;
            project_note(&mut root.children[index], id, sources, &mut consumed, 0)?;
            // Other page/table/decoration projections in this owner share its
            // complete inverse. Overlapping paragraph patches cannot be replayed.
            replacements.retain(|patch| patch.path.first() != Some(&(index as u32)));
            replacements.push(Replacement {
                path: vec![index as u32],
                projected_count: 1,
                original_xml: Some(
                    flow::fragment(original, &[original_index as u32])
                        .map_err(ExportError::invalid)?,
                ),
            });
        }
        if consumed.len() != sources.len() || has_private(root) {
            return Err(watermark::invalid(
                "note break source did not reach its unique native owner",
            ));
        }
        self.processed.insert(part.into());
        Ok(())
    }
}

fn count_break(blocks: &[Value], id: &str, depth: usize) -> Result<usize, ExportError> {
    if depth > 64 {
        return Err(watermark::invalid("note break source nesting"));
    }
    let mut count = 0;
    for block in blocks {
        if docx::get(block, "id").as_str() == Some(id) {
            if docx::get(block, "type").as_str() != Some("pageBreak") {
                return Err(watermark::invalid("note break author node changed kind"));
            }
            count += 1;
        }
        if docx::get(block, "type").as_str() == Some("table") {
            for group in
                table_writer::content_groups(docx::get(docx::get(block, "metadata"), "table"))?
            {
                count += count_break(group.blocks, id, depth + 1)?;
            }
        }
    }
    Ok(count)
}

fn unique_note(root: &Element, name: &str, id: i64) -> Result<usize, ExportError> {
    let matches = root
        .children
        .iter()
        .enumerate()
        .filter(|(_, note)| {
            note.is(WORD_NS, name)
                && note.attribute_ns(WORD_NS, "type").is_none()
                && note
                    .attribute_ns(WORD_NS, "id")
                    .and_then(|value| value.parse::<i64>().ok())
                    == Some(id)
        })
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    match matches.as_slice() {
        [index] => Ok(*index),
        _ => Err(watermark::invalid("note break native owner identity")),
    }
}

fn has_private(node: &Element) -> bool {
    node.is(PRIVATE, "source") || node.children.iter().any(has_private)
}

pub(super) fn strip_private(node: &mut Element) {
    node.replace_children(|child| child.is(PRIVATE, "source"), Vec::new());
    for child in &mut node.children {
        strip_private(child);
    }
}

fn project_note(
    node: &mut Element,
    id: i64,
    sources: &BTreeMap<String, Source>,
    consumed: &mut BTreeSet<String>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(watermark::invalid("note break native owner nesting"));
    }
    let markers = node
        .children
        .iter()
        .filter(|child| child.is(PRIVATE, "source"))
        .collect::<Vec<_>>();
    if !markers.is_empty() {
        let [marker] = markers.as_slice() else {
            return Err(watermark::invalid(
                "multiple note break source markers in one paragraph",
            ));
        };
        let key = marker
            .attribute_ns("", "blockIdHex")
            .ok_or_else(|| watermark::invalid("note break source marker identity"))?;
        let source = sources
            .get(key)
            .ok_or_else(|| watermark::invalid("unregistered note break source marker"))?;
        if !node.is(WORD_NS, "p")
            || source.native_id != id
            || marker
                .attribute_ns("", "noteId")
                .and_then(|value| value.parse::<i64>().ok())
                != Some(id)
            || !consumed.insert(key.to_owned())
            || !empty_break_paragraph(node)
        {
            return Err(watermark::invalid(
                "note break marker owner/author content changed",
            ));
        }
        let line = source.projection.line_twips();
        strip_private(node);
        project_paragraph(node, line);
    }
    for child in &mut node.children {
        project_note(child, id, sources, consumed, depth + 1)?;
    }
    Ok(())
}

fn empty_break_paragraph(node: &Element) -> bool {
    let mut breaks = 0;
    for child in &node.children {
        if child.is(PRIVATE, "source")
            || ["pPr", "bookmarkStart", "bookmarkEnd"]
                .iter()
                .any(|name| child.is(WORD_NS, name))
        {
            continue;
        }
        if !child.is(WORD_NS, "r") {
            return false;
        }
        if child
            .attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarker")
            .is_some()
        {
            continue;
        }
        for content in &child.children {
            if content.is(WORD_NS, "rPr") {
                continue;
            }
            if content.is(WORD_NS, "br") && content.attribute_ns(WORD_NS, "type") == Some("page") {
                breaks += 1;
            } else {
                return false;
            }
        }
        if !child.text.trim().is_empty() {
            return false;
        }
    }
    breaks == 1 && node.text.trim().is_empty()
}

fn project_paragraph(paragraph: &mut Element, line: i64) {
    let mut properties = paragraph
        .children
        .iter()
        .find(|node| node.is(WORD_NS, "pPr"))
        .cloned()
        .unwrap_or_else(|| super::page_flow::element("pPr"));
    for name in ["keepNext", "keepLines", "widowControl", "snapToGrid"] {
        super::page_flow::replace_property(
            &mut properties,
            name,
            super::page_flow::value(name, "0"),
        );
    }
    let mut spacing = properties
        .children
        .iter()
        .find(|node| node.is(WORD_NS, "spacing"))
        .cloned()
        .unwrap_or_else(|| super::page_flow::element("spacing"));
    for (name, value) in [
        ("before", "0".into()),
        ("after", "0".into()),
        ("line", line.to_string()),
        ("lineRule", "exact".into()),
    ] {
        spacing.set_attr_ns(WORD_NS, &format!("w:{name}"), &value);
    }
    super::page_flow::replace_property(&mut properties, "spacing", spacing);
    paragraph.replace_children(|node| node.is(WORD_NS, "pPr"), Vec::new());
    paragraph.children.insert(0, properties);
    // Element's mixed-content slots must match the inserted CT_PPr child.
    paragraph.content.insert(0, native::Content::Child(0));
    for slot in paragraph.content.iter_mut().skip(1) {
        if let native::Content::Child(index) = slot {
            *index += 1;
        }
    }
}

#[cfg(test)]
#[path = "docx_watermark_note_break_projection_tests.rs"]
mod tests;
