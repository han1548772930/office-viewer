//! Most note page-break runs consume two native lines instead of changing
//! physical pages. A proven empty leading endnote run can instead use native
//! body page boundaries. The same guarded inverse owns the complete note.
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
pub(super) const ENDNOTES_PART: &str = "word/endnotes.xml";
const PAGE_GEOMETRY_EPSILON: f64 = 1.0 / 15.0;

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

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) struct LeadingPages {
    native_id: i64,
    pub count: usize,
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

    /// A full-width destination can host real page boundaries instead of line
    /// padding only when those pages have no real note content to move. Match
    /// the complete native prefix and its current physical layout receipts.
    pub fn leading_pages(&self, root: &Element, page: [f64; 3]) -> Option<LeadingPages> {
        let sources = self.parts.get(ENDNOTES_PART)?;
        let count = sources.len();
        if count < 2 || !root.is(WORD_NS, "endnotes") {
            return None;
        }
        let mut normal = None;
        for note in &root.children {
            if !note.is(WORD_NS, "endnote") {
                return None;
            }
            match note.attribute_ns(WORD_NS, "type") {
                None | Some("normal") if normal.is_none() => normal = Some(note),
                Some("separator" | "continuationSeparator" | "continuationNotice")
                    if is_empty_decoration(note) => {}
                _ => return None,
            }
        }
        let note = normal?;
        let native_id = note.attribute_ns(WORD_NS, "id")?.parse().ok()?;
        let following = note.children.get(count)?;
        if !following.is(WORD_NS, "p")
            || !following
                .descendants("t")
                .iter()
                .any(|run| run.is(WORD_NS, "t") && !run.text.trim().is_empty())
        {
            return None;
        }

        let mut seen = BTreeSet::new();
        let mut previous: Option<&Projection> = None;
        for (index, paragraph) in note.children[..count].iter().enumerate() {
            let key = leading_break_key(paragraph, index == 0, native_id)?;
            let source = sources.get(key)?;
            let projection = &source.projection;
            if source.native_id != native_id
                || !seen.insert(key)
                || projection.before_page_number + 1 != projection.after_page_number
                || [
                    projection.page_width,
                    projection.page_height,
                    projection.column_width,
                ]
                .into_iter()
                .zip(page)
                .any(|(actual, expected)| (actual - expected).abs() > PAGE_GEOMETRY_EPSILON)
            {
                return None;
            }
            if let Some(previous) = previous {
                if previous.after_page_index != projection.before_page_index
                    || previous.after_page_number != projection.before_page_number
                    || (previous.after_top - projection.before_top).abs() > PAGE_GEOMETRY_EPSILON
                {
                    return None;
                }
            } else if projection.before_top <= projection.after_top + PAGE_GEOMETRY_EPSILON {
                // The first break must start below the closing body on the
                // same page, not on a page already advanced by note layout.
                return None;
            }
            previous = Some(projection);
        }
        Some(LeadingPages { native_id, count })
    }

    pub fn project(
        &mut self,
        part: &str,
        root: &mut Element,
        original: &Element,
        replacements: &mut Vec<Replacement>,
        leading: Option<([f64; 3], LeadingPages)>,
    ) -> Result<(), ExportError> {
        let Some(sources) = self.parts.get(part) else {
            return Ok(());
        };
        if self.processed.contains(part) {
            return Err(watermark::invalid("note break native part projected twice"));
        }
        let leading = if part == ENDNOTES_PART {
            if let Some((page, expected)) = leading {
                if self.leading_pages(root, page) != Some(expected) {
                    return Err(watermark::invalid("leading endnote page owners changed"));
                }
                Some(expected)
            } else {
                None
            }
        } else {
            None
        };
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
            let note = &mut root.children[index];
            if let Some(leading) = leading.filter(|leading| leading.native_id == id) {
                consume_leading_pages(note, leading.count)?;
                consumed.extend(sources.keys().cloned());
            } else {
                project_note(note, id, sources, &mut consumed, 0)?;
            }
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

fn is_empty_decoration(note: &Element) -> bool {
    let [paragraph] = note.children.as_slice() else {
        return false;
    };
    paragraph.is(WORD_NS, "p")
        && has_only_namespace_attributes(paragraph)
        && paragraph.content.is_empty()
}

fn has_only_namespace_attributes(node: &Element) -> bool {
    node.attrs
        .keys()
        .all(|name| name == "xmlns" || name.starts_with("xmlns:"))
}

fn is_body_marker(run: &Element) -> bool {
    run.is(WORD_NS, "r")
        && run
            .attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarker")
            .is_some()
}

fn leading_break_key(paragraph: &Element, first: bool, id: i64) -> Option<&str> {
    if !paragraph.is(WORD_NS, "p")
        || !has_only_namespace_attributes(paragraph)
        || !empty_break_paragraph(paragraph)
        || paragraph.content.iter().any(|slot| match slot {
            native::Content::Child(_) => false,
            native::Content::Text(text) => !text.trim().is_empty(),
            _ => true,
        })
    {
        return None;
    }
    let mut marker = None;
    for child in &paragraph.children {
        if child.is(PRIVATE, "source")
            && marker.is_none()
            && child
                .attribute_ns("", "noteId")
                .and_then(|id| id.parse().ok())
                == Some(id)
        {
            marker = Some(child.attribute_ns("", "blockIdHex")?);
        } else if child.is(WORD_NS, "r") {
            if is_body_marker(child) {
                if !first {
                    return None;
                }
            } else if !matches!(child.children.as_slice(), [br] if br.is(WORD_NS, "br")) {
                return None;
            }
        } else {
            return None;
        }
    }
    marker
}

fn consume_leading_pages(note: &mut Element, count: usize) -> Result<(), ExportError> {
    // The label belongs to the first printable note text, not to an empty
    // body carrier. Move existing automatic/custom runs without restyling.
    let marker_runs = note.children[0]
        .children
        .iter()
        .filter(|run| is_body_marker(run))
        .cloned()
        .collect::<Vec<_>>();
    flow::splice(note, 0, count, Vec::new()).map_err(ExportError::invalid)?;
    if !marker_runs.is_empty() {
        let paragraph = &mut note.children[0];
        let after_properties = usize::from(
            paragraph
                .children
                .first()
                .is_some_and(|node| node.is(WORD_NS, "pPr")),
        );
        flow::splice(paragraph, after_properties, 0, marker_runs).map_err(ExportError::invalid)?;
    }
    Ok(())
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
